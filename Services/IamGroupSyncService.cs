using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using SPMigration.Models;

/// <summary>
/// For each group of GroupsList.json: finds its IAM position (mapping file first, then the last segment of its path), creates the group
/// in IAM (a group IAM already has gets the looked-up position instead), then adds the AD members of every group that was created or
/// already existed (IamGroupMembersService). Nothing aborts the run.
/// </summary>
public class IamGroupSyncService
{
    private readonly ApiService _api;
    private readonly IamPositionResolver _positions;
    private readonly IamGroupMembersService _members;
    private readonly IConfiguration _config;
    private readonly ILogger<IamGroupSyncService> _logger;

    public IamGroupSyncService(ApiService api, IamPositionResolver positions, IamGroupMembersService members,
        IConfiguration config, ILogger<IamGroupSyncService> logger)
    {
        _api = api; _positions = positions; _members = members; _config = config; _logger = logger;
    }

    public async Task<IamGroupSyncReport> RunAsync(List<GroupItem> groups, List<UserMapping>? mappings, string? unitId, bool dryRun, CancellationToken ct = default)
    {
        unitId = !string.IsNullOrWhiteSpace(unitId) ? unitId.Trim() : _config["IamGroups:UnitId"]?.Trim();
        var createUrl = _config["IamGroups:CreateGroupUrl"]?.Trim();
        var listUrl = _config["IamGroups:GroupListUrl"]?.Trim();
        var updateUrl = _config["IamGroups:UpdateGroupUrl"]?.Trim();
        if (!dryRun)
        {
            if (string.IsNullOrEmpty(unitId)) throw new InvalidOperationException("IamGroups:UnitId is not configured in appsettings.json (required when dryRun=false).");
            if (string.IsNullOrEmpty(createUrl)) throw new InvalidOperationException("IamGroups:CreateGroupUrl is not configured.");
            if (!_positions.IsConfigured) throw new InvalidOperationException("IamGroups:PositionLookupUrl is not configured.");
            if (string.IsNullOrEmpty(listUrl)) throw new InvalidOperationException("IamGroups:GroupListUrl is not configured.");
            if (string.IsNullOrEmpty(updateUrl)) throw new InvalidOperationException("IamGroups:UpdateGroupUrl is not configured.");
        }

        // old name -> IAM position name. Entries without a currentUserName (the "ambiguous" ones) cannot be used.
        var mapped = new Dictionary<string, string>();
        foreach (var m in mappings ?? new List<UserMapping>())
        {
            var prev = Norm(m.PrevUserName);
            var current = Clean(m.CurrentUserName);
            if (prev.Length > 0 && current.Length > 0) mapped.TryAdd(prev, current);
        }

        var report = new IamGroupSyncReport { DryRun = dryRun, Total = groups.Count };
        var usedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var inputs = new List<IamGroupInput>();
        var byKey = new Dictionary<string, IamGroupSyncResult>(StringComparer.OrdinalIgnoreCase);
        var failedGroups = new List<GroupItem>();

        // The groups IAM already has (key -> group), read once, when the first one is needed.
        Dictionary<string, IamExistingGroup>? existing = null;
        var existingRead = false;
        async Task<Dictionary<string, IamExistingGroup>?> ExistingAsync()
        {
            if (!existingRead) { existingRead = true; existing = await LoadGroupsAsync(listUrl, unitId, report, ct); }
            return existing;
        }

        foreach (var g in groups)
        {
            ct.ThrowIfCancellationRequested();
            var name = Clean(g.Name);
            var leaf = Clean(LastSegment(g.Path));
            var result = new IamGroupSyncResult { Group = name, Path = g.Path ?? string.Empty, Key = IamGroupMigrationService.ToKey(name) };
            report.Results.Add(result);

            void Stop(string status, string category, string reason)
            {
                result.Status = status; result.Category = category; result.Reason = reason;
            }

            if (result.Key.Length == 0) { Stop("Skipped", IamGroupSyncFailures.InvalidName, "The group name gives an empty key."); continue; }
            if (leaf is "" or "." or "..") { Stop("Skipped", IamGroupSyncFailures.InvalidPath, $"The path '{g.Path}' has no usable last segment."); continue; }
            if (!usedKeys.Add(result.Key)) { Stop("Skipped", IamGroupSyncFailures.DuplicateKey, "Another group in the list has the same key."); continue; }

            // 1) Position: mapped name first, then the last segment of the path itself.
            var candidates = new List<(string Name, string Source)>();
            if (mapped.TryGetValue(Norm(leaf), out var mappedName)) candidates.Add((mappedName, "Mapping"));
            if (!candidates.Any(c => c.Name.Equals(leaf, StringComparison.OrdinalIgnoreCase))) candidates.Add((leaf, "PathName"));

            if (!_positions.IsConfigured)
            {
                // Dry run only (a real run needs the lookup): everything else can still be checked.
                result.Warnings.Add("IamGroups:PositionLookupUrl is not configured: the position was not looked up.");
                result.PositionName = candidates[0].Name; result.PositionSource = candidates[0].Source;
            }
            else
            {
                PositionLookupResult? last = null;
                var found = false;
                foreach (var (candidate, source) in candidates)
                {
                    last = await _positions.LookupAsync(candidate);
                    if (last.Trace != null) result.Calls.Add(last.Trace);
                    if (last.Outcome == PositionLookupOutcome.Found)
                    {
                        result.PositionName = candidate; result.PositionSource = source; result.PositionId = last.Id;
                        found = true;
                        break;
                    }
                    if (last.Outcome != PositionLookupOutcome.NotFound) break; // Ambiguous / Error: do not guess with another name
                }

                if (!found)
                {
                    var tried = string.Join(", ", candidates.Select(c => $"'{c.Name}'"));
                    switch (last!.Outcome)
                    {
                        case PositionLookupOutcome.Ambiguous:
                            Stop("Skipped", IamGroupSyncFailures.PositionAmbiguous, $"{last.Detail} Tried {tried}."); break;
                        case PositionLookupOutcome.Error:
                            Stop("Failed", IamGroupSyncFailures.PositionLookupError, last.Detail ?? "Position lookup failed.");
                            result.HttpStatus = last.HttpStatus; failedGroups.Add(g); break;
                        default:
                            Stop("Skipped", IamGroupSyncFailures.PositionNotFound, $"No IAM position found. Tried {tried}."); break;
                    }
                    continue;
                }
                if (result.PositionSource == "PathName" && mapped.ContainsKey(Norm(leaf)))
                    result.Warnings.Add("The mapped position name was not found; the path name was used instead.");
            }

            // 2) Create the group.
            if (dryRun)
            {
                result.Status = "DryRun";
            }
            else
            {
                await CreateAsync(result, g, name, unitId!, createUrl!, failedGroups);
            }

            // 3) A group IAM already had keeps the position it was created with: set it to the one looked up.
            //    A dry run checks every group against the list, so it shows the updates a real run would make.
            if (result.PositionId != null && result.Status is ("Exists" or "DryRun"))
                await SyncPositionAsync(result, g, name, unitId, updateUrl, dryRun, await ExistingAsync(), report.GroupListProblem, ct);

            if (result.Status is "Created" or "Exists" or "DryRun")
            {
                inputs.Add(new IamGroupInput
                {
                    Name = IamGroupMigrationService.ToName(name, g.Description),
                    Key = result.Key,
                    // AD knows the group by its original name (which may hold invisible characters the key and En name drop).
                    AdGroupName = g.Name
                });
                byKey[result.Key] = result;
            }
        }

        // 4) Members for every group that now exists: users first, nested group keys after (all groups were created above).
        if (inputs.Count > 0)
        {
            report.Members = await _members.RunAsync(inputs, dryRun, ct);
            foreach (var mr in report.Members.Results)
            {
                if (mr.Key == null || !byKey.TryGetValue(mr.Key, out var r)) continue;
                r.MemberStatus = mr.Status; r.MembersSent = mr.MembersSent; r.MemberReason = mr.Reason;
                r.Warnings.AddRange(mr.Warnings);
                if (mr.Call != null) r.Calls.Add(mr.Call);
            }
        }

        foreach (var r in report.Results)
        {
            switch (r.Status)
            {
                case "Created": report.Created++; break;
                case "Exists": report.Exists++; break;
                case "Skipped": report.Skipped++; break;
                case "Failed": report.Failed++; break;
                case "DryRun": report.Ready++; break;
            }
            if (r.Category != null) report.ProblemSummary[r.Category] = report.ProblemSummary.GetValueOrDefault(r.Category) + 1;
            if (r.PositionUpdate != null) report.PositionUpdates[r.PositionUpdate] = report.PositionUpdates.GetValueOrDefault(r.PositionUpdate) + 1;
        }

        if (!dryRun) WriteFiles(report, failedGroups);
        return report;
    }

    // IAM's message for a group that is already there: '972b42fd-..., ministry-of-agriculture' is already in use for Unit Id, Key.
    private static readonly System.Text.RegularExpressions.Regex AlreadyInUse =
        new(@"'(?<unit>[^',]*),\s*(?<key>[^']+)'\s+is already in use", System.Text.RegularExpressions.RegexOptions.IgnoreCase);

    private async Task CreateAsync(IamGroupSyncResult result, GroupItem g, string name, string unitId, string createUrl, List<GroupItem> failedGroups)
    {
        try
        {
            // A dictionary so that parentGroupId is sent as an explicit null.
            var body = new Dictionary<string, object?>
            {
                ["name"] = IamGroupMigrationService.ToName(name, g.Description),
                ["key"] = result.Key,
                ["unitId"] = unitId,
                ["positionId"] = result.PositionId,
                ["parentGroupId"] = null
            };
            var bodyJson = ApiService.ToJson(body);
            var (ok, status, text) = await _api.PostJsonAsync(createUrl, body);
            result.HttpStatus = status;
            result.Response = text.Length > 2000 ? text[..2000] : text;
            result.Calls.Add(new IamCallTrace("CreateGroup", "POST", createUrl, bodyJson, status, result.Response));
            _logger.LogInformation("[iam] POST {Url} body={Body} -> {Status}", createUrl, bodyJson, status);

            if (ok) { result.Status = "Created"; return; }

            // "Already exists" is not a failure: the group is there, so it still gets its members. IAM answers 400 with
            // "'<unitId>, <key>' is already in use for Unit Id, Key."; the key in that message is the one the members are added to.
            var inUse = AlreadyInUse.Match(text);
            if (status == 409 || (status is 400 or 422 &&
                    (inUse.Success ||
                     text.Contains("already exist", StringComparison.OrdinalIgnoreCase) ||
                     text.Contains("duplicate", StringComparison.OrdinalIgnoreCase))))
            {
                result.Status = "Exists";
                result.Reason = "IAM already has a group with this key.";
                var keyFromIam = inUse.Success ? inUse.Groups["key"].Value.Trim() : string.Empty;
                if (keyFromIam.Length > 0 && !keyFromIam.Equals(result.Key, StringComparison.OrdinalIgnoreCase))
                {
                    result.Warnings.Add($"IAM reports the key '{keyFromIam}' (sent '{result.Key}'); the members are added to '{keyFromIam}'.");
                    result.Key = keyFromIam;
                }
                return;
            }

            result.Status = "Failed";
            result.Category = status is 401 or 403 ? IamGroupSyncFailures.CreateAuth
                : status >= 500 ? IamGroupSyncFailures.CreateServerError
                : IamGroupSyncFailures.CreateRejected;
            result.Reason = $"IAM answered {status}.";
            failedGroups.Add(g);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            _logger.LogError(ex, "Failed to create IAM group {Group}", name);
            result.Status = "Failed";
            result.Category = IamGroupSyncFailures.CreateRequestError;
            result.Reason = ex.Message;
            result.Calls.Add(new IamCallTrace("CreateGroup", "POST", createUrl, null, null, ex.Message));
            failedGroups.Add(g);
        }
    }

    /// <summary>
    /// Sets the looked-up position on a group IAM already has: PUT IamGroups:UpdateGroupUrl with the group as the list shows it and only
    /// positionId changed. Nothing is sent when the group already has that position. A dry run records the PUT it would send.
    /// </summary>
    private async Task SyncPositionAsync(IamGroupSyncResult result, GroupItem g, string name, string? unitId, string? updateUrl, bool dryRun,
        Dictionary<string, IamExistingGroup>? existing, string? listProblem, CancellationToken ct)
    {
        void Fail(string reason) { result.PositionUpdate = "Failed"; result.PositionUpdateReason = reason; }

        if (existing == null)
        {
            if (!dryRun) Fail(listProblem ?? "The IAM group list could not be read.");
            return;
        }
        if (!existing.TryGetValue(result.Key, out var current))
        {
            // Dry run: IAM does not have it yet, so it is created with the position. Real run: IAM said the key is in use.
            if (!dryRun) Fail($"IAM says the key '{result.Key}' is in use, but the group list has no group with that key." +
                              (listProblem != null ? $" {listProblem}" : string.Empty));
            return;
        }

        result.GroupId = current.Id;
        result.PreviousPositionId = current.PositionId;
        if (string.Equals(current.PositionId, result.PositionId, StringComparison.OrdinalIgnoreCase))
        {
            result.PositionUpdate = "Unchanged";
            return;
        }

        // The PUT takes the whole group: send what IAM has and change only the position. A dictionary so that a null parentGroupId is sent.
        if (!current.HasParentField)
            result.Warnings.Add("The IAM group list does not show the parent group; parentGroupId is sent as null.");
        var body = new Dictionary<string, object?>
        {
            ["name"] = current.Name ?? IamGroupMigrationService.ToName(name, g.Description),
            ["key"] = current.Key,
            ["unitId"] = current.UnitId ?? unitId,
            ["positionId"] = result.PositionId,
            ["parentGroupId"] = current.ParentGroupId
        };
        var bodyJson = ApiService.ToJson(body);
        var url = (updateUrl ?? string.Empty).Replace("{id}", Uri.EscapeDataString(current.Id!));

        if (dryRun)
        {
            result.PositionUpdate = "DryRun";
            result.Calls.Add(new IamCallTrace("UpdateGroup", "PUT", url, bodyJson, null, "Not sent (dry run)."));
            return;
        }

        try
        {
            var (ok, status, text) = await _api.SendJsonAsync(HttpMethod.Put, url, body);
            var shown = text.Length > 2000 ? text[..2000] : text;
            result.Calls.Add(new IamCallTrace("UpdateGroup", "PUT", url, bodyJson, status, shown));
            _logger.LogInformation("[iam] PUT {Url} body={Body} -> {Status} {Response}", url, bodyJson, status, shown);
            if (ok) result.PositionUpdate = "Updated";
            else Fail($"IAM answered {status}.");
        }
        catch (Exception ex) when (!ct.IsCancellationRequested)
        {
            _logger.LogError(ex, "Failed to update the position of IAM group {Group}", result.Group);
            result.Calls.Add(new IamCallTrace("UpdateGroup", "PUT", url, bodyJson, null, ex.Message));
            Fail(ex.Message);
        }
    }

    /// <summary>GET IamGroups:GroupListUrl ({unitId} = the unit): the groups IAM has, by key. Null when the list cannot be read.</summary>
    private async Task<Dictionary<string, IamExistingGroup>?> LoadGroupsAsync(string? listUrl, string? unitId, IamGroupSyncReport report, CancellationToken ct)
    {
        if (string.IsNullOrEmpty(listUrl)) { report.GroupListProblem = "IamGroups:GroupListUrl is not configured."; return null; }
        if (string.IsNullOrEmpty(unitId)) { report.GroupListProblem = "IamGroups:UnitId is not configured."; return null; }

        var url = listUrl.Replace("{unitId}", Uri.EscapeDataString(unitId));
        try
        {
            var (ok, status, text) = await _api.SendJsonAsync(HttpMethod.Get, url, null);
            var shown = text.Length > 2000 ? text[..2000] : text;
            report.GroupListCall = new IamCallTrace("ListGroups", "GET", url, null, status, shown);
            _logger.LogInformation("[iam] GET {Url} -> {Status}", url, status);
            if (!ok) { report.GroupListProblem = $"IAM answered {status} to the group list."; return null; }

            var (groups, total) = ParseIamGroups(text);
            report.GroupsInIam = groups.Count;
            if (total > groups.Count)
                report.GroupListProblem = $"The group list returned {groups.Count} groups but says there are {total}: it is probably paged, so groups past the first page are not found.";

            var byKey = new Dictionary<string, IamExistingGroup>(StringComparer.OrdinalIgnoreCase);
            foreach (var group in groups)
                if (!string.IsNullOrWhiteSpace(group.Key) && !string.IsNullOrWhiteSpace(group.Id)) byKey.TryAdd(group.Key.Trim(), group);
            return byKey;
        }
        catch (Exception ex) when (!ct.IsCancellationRequested)
        {
            _logger.LogError(ex, "Could not read the IAM group list {Url}", url);
            report.GroupListProblem = $"The group list could not be read: {ex.Message}";
            report.GroupListCall ??= new IamCallTrace("ListGroups", "GET", url, null, null, ex.Message);
            return null;
        }
    }

    /// <summary>
    /// The groups in a group list answer: a plain array, or an array under data / items / groups / results / rows (also nested once).
    /// Total = the total the answer states, when it states one (a paged answer).
    /// </summary>
    internal static (List<IamExistingGroup> Groups, int? Total) ParseIamGroups(string body)
    {
        using var doc = JsonDocument.Parse(string.IsNullOrWhiteSpace(body) ? "null" : body);
        var root = doc.RootElement;
        var items = FindArray(root, 2) ?? throw new JsonException("The group list answer holds no array of groups.");

        var groups = new List<IamExistingGroup>();
        foreach (var e in items.EnumerateArray())
        {
            if (e.ValueKind != JsonValueKind.Object) continue;
            TryRef(e, out var positionId, "positionId", "position");
            TryRef(e, out var unit, "unitId", "unit");
            var hasParent = TryRef(e, out var parentId, "parentGroupId", "parentGroup", "parent");
            groups.Add(new IamExistingGroup(Str(e, "id"), Str(e, "key"), ReadName(e), unit, positionId, parentId, hasParent));
        }
        return (groups, FindTotal(root));
    }

    private static readonly string[] ListProperties = { "data", "items", "groups", "results", "rows", "content", "records" };
    private static readonly string[] TotalProperties = { "total", "totalCount", "totalItems", "totalElements", "count" };

    private static JsonElement? FindArray(JsonElement el, int depth)
    {
        if (el.ValueKind == JsonValueKind.Array) return el;
        if (el.ValueKind != JsonValueKind.Object || depth == 0) return null;
        foreach (var name in ListProperties)
            if (el.TryGetProperty(name, out var v) && FindArray(v, depth - 1) is { } found) return found;
        return null;
    }

    private static int? FindTotal(JsonElement root)
    {
        if (root.ValueKind != JsonValueKind.Object) return null;
        foreach (var holder in new[] { root }.Concat(new[] { "meta", "pagination", "data" }
                     .Select(n => root.TryGetProperty(n, out var v) ? v : default).Where(v => v.ValueKind == JsonValueKind.Object)))
            foreach (var name in TotalProperties)
                if (holder.TryGetProperty(name, out var t) && t.ValueKind == JsonValueKind.Number && t.TryGetInt32(out var n)) return n;
        return null;
    }

    // The first of the names present: a string id, null, or an object whose "id" is taken. False when none is present.
    private static bool TryRef(JsonElement obj, out string? id, params string[] names)
    {
        id = null;
        foreach (var name in names)
        {
            if (!obj.TryGetProperty(name, out var v)) continue;
            id = v.ValueKind switch
            {
                JsonValueKind.String => v.GetString(),
                JsonValueKind.Object => Str(v, "id"),
                _ => null
            };
            return true;
        }
        return false;
    }

    private static LocalizedName? ReadName(JsonElement obj)
    {
        if (!obj.TryGetProperty("name", out var n)) return null;
        if (n.ValueKind == JsonValueKind.String) return new LocalizedName { Am = n.GetString() ?? string.Empty, En = n.GetString() ?? string.Empty };
        if (n.ValueKind != JsonValueKind.Object) return null;
        var en = Str(n, "en"); var am = Str(n, "am");
        if (en == null && am == null) return null;
        return new LocalizedName { En = en ?? am!, Am = am ?? en! };
    }

    private static string? Str(JsonElement obj, string name) =>
        obj.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() : null;

    private void WriteFiles(IamGroupSyncReport report, List<GroupItem> failedGroups)
    {
        try
        {
            var dir = _config["IamGroups:ReportPath"];
            if (string.IsNullOrWhiteSpace(dir)) dir = Path.Combine(AppContext.BaseDirectory, "iam-group-reports");
            Directory.CreateDirectory(dir);

            var stamp = DateTime.UtcNow.ToString("yyyyMMdd-HHmmss");
            var options = new JsonSerializerOptions
            {
                WriteIndented = true,
                PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
                Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
            };

            report.ReportFile = Path.Combine(dir, $"iam-groups-sync_{stamp}_report.json");
            File.WriteAllText(report.ReportFile, JsonSerializer.Serialize(report, options));

            if (failedGroups.Count > 0)
            {
                report.RetryFile = Path.Combine(dir, $"iam-groups-sync_{stamp}_retry.json");
                File.WriteAllText(report.RetryFile, JsonSerializer.Serialize(failedGroups, options));
            }
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Could not write the IAM group sync report files");
            report.FileError = ex.Message;
        }
    }

    private static string LastSegment(string? path)
    {
        if (string.IsNullOrWhiteSpace(path)) return string.Empty;
        var idx = path.LastIndexOfAny(new[] { '/', '\\' });
        return idx >= 0 ? path[(idx + 1)..] : path;
    }

    // Drops zero-width characters, turns non-breaking spaces into spaces, collapses runs of spaces and trims.
    private static string Clean(string? value)
    {
        var chars = (value ?? string.Empty).Where(c => c != '​' && c != '‌' && c != '‍' && c != '﻿')
            .Select(c => c == ' ' ? ' ' : c).ToArray();
        return System.Text.RegularExpressions.Regex.Replace(new string(chars), @"\s+", " ").Trim();
    }

    private static string Norm(string? value) => Clean(value).ToLowerInvariant();
}
