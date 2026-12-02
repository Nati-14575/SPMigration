using System.Text.Json;
using System.Text.RegularExpressions;
using SPMigration.Models;

/// <summary>
/// Migrates every user's signature (SharePoint library "Signature": "{DisplayName}.png") and stamp ("teeter", library "Teeter":
/// "{DisplayName} - English.png" and/or "{DisplayName} - Amharic.png"): list the libraries -> take the user name out of each file name
/// and resolve it to a username -> upload the PNG to MinIO under a fixed key -> tell the IAM API (migrate-signatures / migrate-stamps)
/// which object belongs to which user. The IAM API uploads nothing and does not check the object exists, so a file is only
/// reported to it after its upload worked.
/// </summary>
public class UserAssetMigrationService
{
    private static readonly Regex SignatureName = new(@"^(?<name>.+)\.(?<ext>png|jpe?g)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    // The name is everything before the last " - English" / " - Amharic", so names that contain a hyphen still work.
    private static readonly Regex TeeterName = new(@"^(?<name>.+?)\s+-\s+(?<lang>English|Amharic)\.(?<ext>png|jpe?g)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex Honorific = new(@"^(mr|mrs|ms|miss|dr|eng|prof|ato|w/ro|w/rt|wzt)\.?\s+", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private sealed class Pending
    {
        public UserAssetFile File = null!;
        public string Username = string.Empty;
        public UserAssetItemResult Result = null!;
        public string ObjectKey = string.Empty;
        public long Size;
        public string? PositionId;
    }

    private readonly SharePointService _sharePoint;
    private readonly MinIOService _minio;
    private readonly ApiService _api;
    private readonly IamPositionResolver _positions;
    private readonly IConfiguration _config;
    private readonly ILogger<UserAssetMigrationService> _logger;

    public UserAssetMigrationService(SharePointService sharePoint, MinIOService minio, ApiService api, IamPositionResolver positions,
        IConfiguration config, ILogger<UserAssetMigrationService> logger)
    {
        _sharePoint = sharePoint; _minio = minio; _api = api; _positions = positions; _config = config; _logger = logger;
    }

    /// <param name="type">null/empty = both, or "signature" / "teeter" ("stamp" is accepted for "teeter").</param>
    /// <param name="limit">Only the first N resolved files (0 = all). For trying a run out.</param>
    public async Task<UserAssetReport> RunAsync(List<UserAssetUserInput> users, string? type, bool dryRun, int limit,
        CancellationToken ct = default)
    {
        var t = (type ?? string.Empty).Trim();
        var wantSignature = t.Length == 0 || t.Equals(UserAssetTypes.Signature, StringComparison.OrdinalIgnoreCase);
        var wantTeeter = t.Length == 0 || t.Equals(UserAssetTypes.Teeter, StringComparison.OrdinalIgnoreCase)
                         || t.Equals("stamp", StringComparison.OrdinalIgnoreCase);
        if (!wantSignature && !wantTeeter)
            throw new ArgumentException("type must be \"signature\" or \"teeter\" (or empty for both).");

        var signaturesUrl = _config["UserAssets:SignaturesUrl"];
        var stampsUrl = _config["UserAssets:StampsUrl"];
        if (!dryRun && wantSignature && string.IsNullOrWhiteSpace(signaturesUrl))
            throw new InvalidOperationException("UserAssets:SignaturesUrl is not configured.");
        if (!dryRun && wantTeeter && string.IsNullOrWhiteSpace(stampsUrl))
            throw new InvalidOperationException("UserAssets:StampsUrl is not configured.");

        var report = new UserAssetReport { DryRun = dryRun, StartedAt = DateTime.UtcNow };
        var lookup = BuildUserLookup(users);
        var done = LoadCheckpoint();

        // 1) List + parse
        var files = new List<UserAssetFile>();
        if (wantSignature)
            await CollectAsync(_config["UserAssets:SignatureLibrary"] ?? "Signature", UserAssetTypes.Signature, files, report);
        if (wantTeeter)
            await CollectAsync(_config["UserAssets:TeeterLibrary"] ?? "Teeter", UserAssetTypes.Teeter, files, report);
        report.FilesFound = files.Count + report.Unparsed;

        // 2) Resolve the user of each file, drop what is already migrated or duplicated
        var pending = new List<Pending>();
        var seen = new HashSet<string>();
        foreach (var f in files)
        {
            var result = new UserAssetItemResult
            {
                Type = f.Type, File = f.FileName, DisplayName = f.DisplayName, Language = f.Language
            };
            report.Results.Add(result);

            var (username, ambiguous) = Resolve(lookup, f.DisplayName);
            if (username == null)
            {
                result.Status = ambiguous ? UserAssetStatus.Ambiguous : UserAssetStatus.NoUser;
                result.Error = ambiguous ? "The name matches more than one user." : "No user with this display name.";
                if (ambiguous) report.Ambiguous++; else report.NoUser++;
                continue;
            }

            result.Username = username;
            var key = CheckpointKey(f.Type, username, f.Language);

            if (!seen.Add(key))
            {
                result.Status = UserAssetStatus.Skipped;
                result.Error = "Another file of this user has the same type/language.";
                report.Skipped++;
                continue;
            }
            if (done.Contains(key))
            {
                result.Status = UserAssetStatus.Skipped;
                result.Error = "Already migrated (checkpoint).";
                report.Skipped++;
                continue;
            }
            if (limit > 0 && pending.Count >= limit) { report.Results.Remove(result); continue; } // not part of this run

            var objectKey = ObjectKey(f, username);
            result.ObjectKey = objectKey;
            pending.Add(new Pending { File = f, Username = username, Result = result, ObjectKey = objectKey, Size = f.Size });
        }

        var batchSize = Math.Max(1, _config.GetValue("UserAssets:BatchSize", 200));

        // 3) Dry run: the exact requests, nothing uploaded or sent
        if (dryRun)
        {
            report.Requests = new List<object>();
            foreach (var group in pending.GroupBy(p => p.File.Type))
                foreach (var batch in group.Chunk(batchSize))
                    report.Requests.Add(group.Key == UserAssetTypes.Signature
                        ? (object)new { method = "POST", url = signaturesUrl, body = BuildSignatures(batch) }
                        : new { method = "POST", url = stampsUrl, body = BuildStamps(batch) });
            foreach (var p in pending) p.Result.Status = UserAssetStatus.DryRun;
            return Finish(report);
        }

        // 4) Real run: per type and batch, upload to MinIO first, then report the uploaded ones to IAM.
        // The success / error log files are appended as batches finish.
        var logged = new HashSet<Pending>();
        async Task FlushLogsAsync()
        {
            var finished = pending.Where(p => !logged.Contains(p) &&
                p.Result.Status is UserAssetStatus.Uploaded or UserAssetStatus.Skipped or UserAssetStatus.Failed).ToList();
            foreach (var p in finished) logged.Add(p);
            await AppendLogAsync(SuccessLogPath(), finished.Where(p => p.Result.Status != UserAssetStatus.Failed).Select(p => p.Result));
            await AppendLogAsync(ErrorLogPath(), finished.Where(p => p.Result.Status == UserAssetStatus.Failed).Select(p => p.Result));
        }

        foreach (var group in pending.GroupBy(p => p.File.Type))
        {
            var url = group.Key == UserAssetTypes.Signature ? signaturesUrl! : stampsUrl!;
            var batches = group.Chunk(batchSize).ToList();
            var no = 0;
            foreach (var batch in batches)
            {
                ct.ThrowIfCancellationRequested();
                await FlushLogsAsync();
                no++;
                _logger.LogInformation("User assets ({Type}): batch {No}/{Total}, {Count} files", group.Key, no, batches.Count, batch.Length);

                var uploaded = new List<Pending>();
                foreach (var p in batch)
                {
                    ct.ThrowIfCancellationRequested();
                    try
                    {
                        var bytes = await _sharePoint.DownloadFileAsync(p.File.ServerRelativeUrl);
                        await _minio.UploadUserAssetAsync(p.ObjectKey, bytes, p.File.ContentType, ct);
                        p.Size = bytes.Length;
                        uploaded.Add(p);
                    }
                    catch (Exception ex) when (ex is not OperationCanceledException)
                    {
                        _logger.LogError(ex, "Upload failed for {File}", p.File.FileName);
                        Fail(report, p.Result, $"Upload to MinIO failed: {ex.Message}");
                    }
                }
                if (uploaded.Count == 0) continue;

                UserAssetApiResponse answer;
                try
                {
                    var body = group.Key == UserAssetTypes.Signature ? (object)BuildSignatures(uploaded) : BuildStamps(uploaded);
                    answer = await CallApiAsync(url, body);
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    _logger.LogError(ex, "IAM request failed for batch {No} ({Type})", no, group.Key);
                    foreach (var p in uploaded) Fail(report, p.Result, $"IAM request failed (file is in MinIO): {ex.Message}");
                    continue;
                }

                var retry = Apply(uploaded, answer, report);

                // A user with several positions: IAM fails the stamp and lists the names. Use the first one (as IAM lists them):
                // look up its id and send just those rows again with positionId.
                if (retry.Count > 0)
                {
                    var withId = new List<Pending>();
                    foreach (var (p, firstName) in retry)
                    {
                        var found = await _positions.LookupAsync(firstName);
                        if (found.Outcome == PositionLookupOutcome.Found)
                        {
                            p.PositionId = found.Id;
                            withId.Add(p);
                        }
                        else
                        {
                            Fail(report, p.Result, $"Holds several positions; could not get the id of the first one \"{firstName}\" " +
                                                   $"({found.Outcome}: {found.Detail}).");
                        }
                    }

                    if (withId.Count > 0)
                    {
                        try
                        {
                            Apply(withId, await CallApiAsync(url, BuildStamps(withId)), report, allowRetry: false);
                        }
                        catch (Exception ex) when (ex is not OperationCanceledException)
                        {
                            foreach (var p in withId) Fail(report, p.Result, $"IAM request failed (file is in MinIO): {ex.Message}");
                        }
                    }
                }
            }
        }

        await FlushLogsAsync();
        // Files that could not be matched to a user or parsed never reach the upload: they go to the error log too.
        await AppendLogAsync(ErrorLogPath(), report.Results.Where(r =>
            r.Status is UserAssetStatus.NoUser or UserAssetStatus.Ambiguous or UserAssetStatus.Unparsed));
        report = Finish(report);
        await AppendLogAsync(RunLogPath(), new[]
        {
            new UserAssetRunLog
            {
                StartTime = report.StartedAt, EndTime = report.FinishedAt ?? DateTime.UtcNow,
                Type = string.IsNullOrWhiteSpace(type) ? "all" : type.Trim().ToLowerInvariant(),
                FilesFound = report.FilesFound, Uploaded = report.Uploaded, Skipped = report.Skipped, Failed = report.Failed,
                NoUser = report.NoUser, Ambiguous = report.Ambiguous, Unparsed = report.Unparsed
            }
        });
        return report;
    }

    private static readonly Regex SeveralPositions = new(@"holds \d+ positions \((?<names>.+)\)", RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.Compiled);

    /// <summary>
    /// Writes IAM's per-row answers into the report and the checkpoint. Returns the stamp rows that failed only because the user holds
    /// several positions (with the first position name from IAM's reason) so the caller can resend them with a positionId.
    /// </summary>
    private List<(Pending Row, string FirstName)> Apply(List<Pending> rows, UserAssetApiResponse answer, UserAssetReport report, bool allowRetry = true)
    {
        var retry = new List<(Pending, string)>();
        for (var i = 0; i < rows.Count; i++)
        {
            var p = rows[i];
            var row = answer.Results.FirstOrDefault(r => r.Index == i);
            p.Result.EmployeeId = row?.EmployeeId;
            p.Result.EmployeePositionId = row?.EmployeePositionId;

            switch (row?.Status?.ToLowerInvariant())
            {
                case "passed":
                    p.Result.Status = UserAssetStatus.Uploaded;
                    p.Result.Error = row.Reason;
                    report.Uploaded++;
                    AppendCheckpoint(CheckpointKey(p.File.Type, p.Username, p.File.Language));
                    break;
                case "skipped": // IAM already has this file attached
                    p.Result.Status = UserAssetStatus.Skipped;
                    p.Result.Error = row.Reason;
                    report.Skipped++;
                    AppendCheckpoint(CheckpointKey(p.File.Type, p.Username, p.File.Language));
                    break;
                default:
                    var m = SeveralPositions.Match(row?.Reason ?? string.Empty);
                    if (allowRetry && p.File.Type == UserAssetTypes.Teeter && p.PositionId == null && m.Success)
                    {
                        var first = m.Groups["names"].Value.Split(',')[0].Trim();
                        if (first.Length > 0) { retry.Add((p, first)); break; }
                    }
                    Fail(report, p.Result, row?.Reason ?? "The IAM API returned no result for this row.");
                    break;
            }
        }
        return retry;
    }

    // ---------------------------------------------------------------- object keys / IAM payloads

    /// <summary>signatures/{username}.{png|jpg}, stamps/{username}-{en|am}.{png|jpg}: fixed, so a re-run overwrites and IAM answers "skipped".</summary>
    private string ObjectKey(UserAssetFile f, string username)
    {
        var user = _minio.SafeKeyPart(username);
        return f.Type == UserAssetTypes.Signature
            ? $"signatures/{user}.{f.Extension}"
            : $"stamps/{user}-{f.Language}.{f.Extension}";
    }

    private static UserAssetBody BodyOf(Pending p) => new()
    {
        FileInfo = new UserAssetFileInfo
        {
            FileName = p.ObjectKey, ContentType = p.File.ContentType, Originalname = p.File.FileName, Size = p.Size
        },
        CreatedAt = p.File.Created,
        Locale = p.File.Type == UserAssetTypes.Teeter ? p.File.Language : null
    };

    private static SignaturesRequest BuildSignatures(IEnumerable<Pending> rows) => new()
    {
        Signatures = rows.Select(p => new SignatureRow { Username = p.Username, Signature = BodyOf(p) }).ToList()
    };

    private static StampsRequest BuildStamps(IEnumerable<Pending> rows) => new()
    {
        Stamps = rows.Select(p => new StampRow { Username = p.Username, PositionId = p.PositionId, Stamp = BodyOf(p) }).ToList()
    };

    private async Task<UserAssetApiResponse> CallApiAsync(string url, object body)
    {
        var (ok, status, text) = await _api.SendJsonAsync(HttpMethod.Post, url, body);
        if (!ok) throw new HttpRequestException($"IAM returned {status}: {(text.Length > 500 ? text[..500] : text)}");
        return JsonSerializer.Deserialize<UserAssetApiResponse>(text, new JsonSerializerOptions { PropertyNameCaseInsensitive = true })
            ?? throw new InvalidOperationException("The IAM answer is empty.");
    }

    // ---------------------------------------------------------------- listing / parsing

    private async Task CollectAsync(string library, string type, List<UserAssetFile> into, UserAssetReport report)
    {
        var listed = await _sharePoint.ListLibraryFilesAsync(library);
        _logger.LogInformation("User assets: {Count} files in {Library}", listed.Count, library);

        foreach (var (name, url, size, created) in listed)
        {
            var m = (type == UserAssetTypes.Signature ? SignatureName : TeeterName).Match(name);
            var displayName = m.Success ? m.Groups["name"].Value.Trim() : string.Empty;

            if (!m.Success || displayName.Length == 0)
            {
                report.Unparsed++;
                report.Results.Add(new UserAssetItemResult
                {
                    Type = type, File = name, Status = UserAssetStatus.Unparsed,
                    Error = type == UserAssetTypes.Signature
                        ? "Expected \"{DisplayName}.png\" (or .jpg / .jpeg)."
                        : "Expected \"{DisplayName} - English.png\" or \"{DisplayName} - Amharic.png\" (or .jpg / .jpeg)."
                });
                continue;
            }

            into.Add(new UserAssetFile
            {
                Type = type, FileName = name, ServerRelativeUrl = url, Size = size, Created = created, DisplayName = displayName,
                Extension = m.Groups["ext"].Value.StartsWith("png", StringComparison.OrdinalIgnoreCase) ? "png" : "jpg",
                Language = type == UserAssetTypes.Teeter
                    ? (m.Groups["lang"].Value.Equals("English", StringComparison.OrdinalIgnoreCase) ? "en" : "am")
                    : null
            });
        }
    }

    // ---------------------------------------------------------------- user resolution

    /// <summary>Every name a file could carry -> the usernames that have it.</summary>
    private static Dictionary<string, HashSet<string>> BuildUserLookup(List<UserAssetUserInput> users)
    {
        var map = new Dictionary<string, HashSet<string>>();
        void Add(string? name, string sam)
        {
            var key = Norm(name);
            if (key.Length == 0) return;
            if (!map.TryGetValue(key, out var set)) map[key] = set = new(StringComparer.OrdinalIgnoreCase);
            set.Add(sam);
            var bare = StripHonorific(key);
            if (bare.Length > 0 && bare != key)
            {
                if (!map.TryGetValue(bare, out var set2)) map[bare] = set2 = new(StringComparer.OrdinalIgnoreCase);
                set2.Add(sam);
            }
        }

        foreach (var u in users.Where(u => !string.IsNullOrWhiteSpace(u.SamAccountName)))
        {
            var sam = u.SamAccountName!.Trim();
            Add(u.DisplayName, sam);
            Add(u.Name, sam);
            Add(u.Description, sam); // the Amharic name
        }
        return map;
    }

    private static (string? Username, bool Ambiguous) Resolve(Dictionary<string, HashSet<string>> lookup, string displayName)
    {
        var full = Norm(displayName);
        foreach (var key in new[] { full, StripHonorific(full) })
        {
            if (key.Length == 0 || !lookup.TryGetValue(key, out var set)) continue;
            return set.Count == 1 ? (set.First(), false) : (null, true);
        }
        return (null, false);
    }

    // Trim, lower-case, collapse whitespace and drop zero-width / non-breaking spaces so visually equal names compare equal.
    private static string Norm(string? value)
    {
        var s = new string((value ?? string.Empty)
            .Where(c => c != '​' && c != '‌' && c != '‍' && c != '﻿').ToArray())
            .Replace(' ', ' ');
        return Regex.Replace(s, @"\s+", " ").Trim().ToLowerInvariant();
    }

    private static string StripHonorific(string normalized)
    {
        var s = normalized;
        while (Honorific.IsMatch(s)) s = Honorific.Replace(s, string.Empty, 1);
        return s.Trim();
    }

    // ---------------------------------------------------------------- checkpoint / logs
    // Same places and formats as the records migration (MigrationService):
    //  - checkpoint: a plain text file, one line per finished file (UserAssets:CheckpointFile, else SharePoint:OutputPath/userAssetsCheckpoint.log)
    //  - success / error / run logs: JSON lists appended to, in SharePoint:SuccessFilePath / ErrorFilePath / RunLogPath
    // The log names use "-" (not "_success.json" / "_errors.json") so the records migration's "*_success.json" / "*_errors.json" readers never pick them up.

    private static readonly SemaphoreSlim LogLock = new(1, 1);
    private static readonly JsonSerializerOptions LogJson = new()
    {
        WriteIndented = true,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping // keep Amharic names readable
    };

    private string SuccessLogPath() => Path.Combine(_config["SharePoint:SuccessFilePath"] ?? AppContext.BaseDirectory, "user-assets-success.json");
    private string ErrorLogPath() => Path.Combine(_config["SharePoint:ErrorFilePath"] ?? AppContext.BaseDirectory, "user-assets-errors.json");
    private string RunLogPath() => Path.Combine(_config["SharePoint:RunLogPath"] ?? AppContext.BaseDirectory, "user-assets-runs.json");

    private string CheckpointPath()
    {
        var path = _config["UserAssets:CheckpointFile"];
        if (!string.IsNullOrWhiteSpace(path)) return path;
        var root = _config["SharePoint:OutputPath"] ?? Path.Combine(AppContext.BaseDirectory, "output");
        Directory.CreateDirectory(root);
        return Path.Combine(root, "userAssetsCheckpoint.log");
    }

    private async Task AppendLogAsync<T>(string path, IEnumerable<T> items)
    {
        var add = items.ToList();
        if (add.Count == 0) return;

        await LogLock.WaitAsync();
        try
        {
            var dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

            var all = new List<T>();
            if (File.Exists(path))
            {
                var json = await File.ReadAllTextAsync(path);
                if (!string.IsNullOrWhiteSpace(json))
                {
                    try { all = JsonSerializer.Deserialize<List<T>>(json) ?? new List<T>(); }
                    catch (JsonException)
                    {
                        // Keep the unreadable file instead of overwriting it.
                        File.Move(path, path + $".corrupt-{DateTime.Now:yyyyMMddHHmmss}");
                    }
                }
            }
            all.AddRange(add);
            await File.WriteAllTextAsync(path, JsonSerializer.Serialize(all, LogJson));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            _logger.LogWarning(ex, "Could not write {Path}", path);
        }
        finally
        {
            LogLock.Release();
        }
    }

    private static string CheckpointKey(string type, string username, string? language) =>
        $"{type}|{username.ToLowerInvariant()}|{language ?? ""}";

    private HashSet<string> LoadCheckpoint()
    {
        var path = CheckpointPath();
        return File.Exists(path)
            ? new HashSet<string>(File.ReadAllLines(path).Where(l => l.Length > 0))
            : new HashSet<string>();
    }

    private void AppendCheckpoint(string key)
    {
        try { File.AppendAllText(CheckpointPath(), key + Environment.NewLine); }
        catch (Exception ex) { _logger.LogWarning(ex, "Could not write the user-assets checkpoint"); }
    }

    private static void Fail(UserAssetReport report, UserAssetItemResult result, string error)
    {
        result.Status = UserAssetStatus.Failed;
        result.Error = error;
        report.Failed++;
    }

    private static UserAssetReport Finish(UserAssetReport report)
    {
        report.FinishedAt = DateTime.UtcNow;
        return report;
    }
}
