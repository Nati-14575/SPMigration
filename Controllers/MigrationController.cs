using System.Text.Json;
using Microsoft.AspNetCore.Mvc;
using SPMigration.Models;
using System.Text.Json;
namespace SPMigration.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class MigrationController : ControllerBase
    {
        private readonly MigrationService _migrationService;
        private readonly ILogger<MigrationController> _logger;

        public MigrationController(MigrationService migrationService, ApiService apiService, ILogger<MigrationController> logger)
        {
            _migrationService = migrationService;

            _logger = logger;
        }

        /// <summary>
        /// Run the migration process for a specific range of IDs.
        /// Optional recordType (case-insensitive, comma-separate several) migrates only records of that Record_Type and skips the rest.
        /// Example: POST /api/migration/run?startId=0&endId=300&recordType=Internal
        /// </summary>
        [HttpPost("run")]
        public async Task<IActionResult> RunMigration(
        [FromQuery] int startId,
        [FromQuery] int endId,
        IFormFile? file = null,
        [FromQuery] string? recordType = null)
        {
            if (startId < 0 || endId <= startId)
            {
                return BadRequest(new
                {
                    error = "Invalid range. Ensure startId >= 0 and endId > startId."
                });
            }

            try
            {
                _logger.LogInformation(
                    "▶ Triggered migration via API for range {StartId}-{EndId}.",
                    startId,
                    endId
                );

                var (userMappings, mappingError) = await ReadUserMappingsAsync(file);
                if (mappingError != null)
                    return mappingError;

                await _migrationService.RunMigrationAsync(
                    startId,
                    endId,
                    userMappings,
                    recordType
                );

                return Ok(new
                {
                    message = $"Migration request for range {startId}-{endId} finished."
                });
            }
            catch (JsonException ex)
            {
                return BadRequest(new
                {
                    error = $"Invalid JSON format: {ex.Message}"
                });
            }
            catch (Exception ex)
            {
                _logger.LogError(
                    ex,
                    "❌ Migration failed for range {StartId}-{EndId}.",
                    startId,
                    endId
                );

                return StatusCode(500, new
                {
                    error = ex.Message
                });
            }
        }

        /// <summary>
        /// Run the migration process for a specific range of IDs.
        /// Example: GET /api/migration/run?startId=0&endId=300
        /// </summary>
        [HttpGet("FindAndStoreAllUsersInJson")]
        public async Task<IActionResult> FindAndStoreAllUsersInJson([FromQuery] int startId, [FromQuery] int endId)
        {
            if (startId < 0 || endId <= startId)
            {
                return BadRequest(new { error = "Invalid range. Ensure startId >= 0 and endId > startId." });
            }

            try
            {
                _logger.LogInformation("▶ Triggered migration via API for range {StartId}-{EndId}.", startId, endId);

                await _migrationService.FindAndStoreAllUsersInJson(startId, endId);

                return Ok(new { message = $"Migration for range {startId}-{endId} completed successfully." });
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.Message);
                _logger.LogError(ex, "❌ Migration failed for range {StartId}-{EndId}.", startId, endId);
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Run the migration process for a specific range of IDs.
        /// Example: GET /api/migration/run?startId=0&endId=300
        /// </summary>
        [HttpPost("runForIds")]
        public async Task<IActionResult> RunMigrationForIds([FromBody] List<string> recordIds)
        {
            try
            {
                _logger.LogInformation("▶ Triggered migration via API for range {StartId}-{EndId}.");

                await _migrationService.RunMigrationForRecordIdsAsync(recordIds);

                return Ok(new { message = $"Migration for range {recordIds[0]}_{recordIds[recordIds.Count() - 1]} completed successfully." });
            }
            catch (Exception ex)
            {
                Console.WriteLine(ex.Message);
                _logger.LogError(ex, "❌ Migration failed for range {StartId}-{EndId}.");
                return StatusCode(500, new { error = ex.Message });
            }
        }
        /// <summary>Migrates the given Records/Incoming folder IDs with an optional user-mapping JSON file (multipart/form-data). ids is JSON text: { "ids": [9141, 9174] }.</summary>
        [HttpPost("incoming-by-ids")]
        public async Task<IActionResult> MigrateIncomingByIds([FromForm] string ids, IFormFile? file = null)
        {
            var (idList, idsError) = ParseIds(ids);
            if (idsError != null)
                return idsError;

            var (userMappings, mappingError) = await ReadUserMappingsAsync(file);
            if (mappingError != null)
                return mappingError;

            try
            {
                await _migrationService.RunIncomingForFolderIdsAsync(idList!, userMappings);
                return Ok(new { message = $"Incoming migration finished for {idList!.Count} id(s)." });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Incoming migration by ids failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>Migrates the given User_Records IDs with an optional user-mapping JSON file (multipart/form-data). ids is JSON text: { "ids": [9141, 9174] }.</summary>
        [HttpPost("user-records-by-ids")]
        public async Task<IActionResult> MigrateUserRecordsByIds([FromForm] string ids, IFormFile? file = null)
        {
            var (idList, idsError) = ParseIds(ids);
            if (idsError != null)
                return idsError;

            var (userMappings, mappingError) = await ReadUserMappingsAsync(file);
            if (mappingError != null)
                return mappingError;

            try
            {
                await _migrationService.RunMigrationForRecordIdsAsync(
                    idList!.Select(i => i.ToString()).ToList(), userMappings);
                return Ok(new { message = $"User_Records migration finished for {idList!.Count} id(s)." });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ User_Records migration by ids failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Finds the User_Records that have a CC or ForYourRef task on Internal_Records_Associated_Task (task RecordType) and migrates
        /// them again with the optional user-mapping file (multipart/form-data). dryRun=true (default) only lists the ids, with counts.
        /// limit migrates only the first N ids (0 = all), so one record can be tried first. Already migrated records are not skipped.
        /// </summary>
        [HttpPost("user-records-with-cc-fyr")]
        public async Task<IActionResult> MigrateUserRecordsWithCcOrForYourRef(
            [FromQuery] bool dryRun = true,
            [FromQuery] int limit = 0,
            IFormFile? file = null)
        {
            try
            {
                var scan = await _migrationService.FindRecordsWithCcOrForYourRefAsync();
                if (limit > 0) scan.Ids = scan.Ids.Take(limit).ToList();
                if (dryRun || scan.Ids.Count == 0) return Ok(scan);

                var (userMappings, mappingError) = await ReadUserMappingsAsync(file);
                if (mappingError != null)
                    return mappingError;

                await _migrationService.RunMigrationForRecordIdsAsync(
                    scan.Ids.Select(i => i.ToString()).ToList(), userMappings);
                return Ok(new
                {
                    message = $"User_Records migration finished for {scan.Ids.Count} record(s) with CC / ForYourRef tasks.",
                    scan
                });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ CC / ForYourRef migration failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Authenticates a SharePoint user, finds the tasks assigned to them (or to their groups) and migrates the record of each task.
        /// runType Internal: tasks from Internal_Records_Associated_Task filtered by recordType (Record, CC, ForYourRef; comma-separate several),
        /// migrated as User_Records. runType External: tasks from Incoming_Record_Associated_Task (recordType is ignored), migrated as incoming folders.
        /// runType Outgoing: the Outgoing records the user created (User_Records with Author = the user, Record_Type = Outgoing, Status = Sent;
        /// recordType is ignored and no tasks are read), migrated as User_Records.
        /// dryRun=true (default) only lists the ids. limit migrates only the first N ids (0 = all). Optional mapping.json as multipart file.
        /// </summary>
        [HttpPost("migrate-by-user")]
        public async Task<IActionResult> MigrateByUser(
            [FromForm] string username,
            [FromForm] string password,
            [FromForm] string runType,
            [FromForm] string? recordType = null,
            [FromForm] bool dryRun = true,
            [FromForm] int limit = 0,
            IFormFile? file = null)
        {
            if (string.IsNullOrWhiteSpace(username) || string.IsNullOrEmpty(password))
                return BadRequest(new { error = "username and password are required." });

            var external = runType?.Trim().Equals("External", StringComparison.OrdinalIgnoreCase) == true;
            var outgoing = runType?.Trim().Equals("Outgoing", StringComparison.OrdinalIgnoreCase) == true;
            if (!external && !outgoing && runType?.Trim().Equals("Internal", StringComparison.OrdinalIgnoreCase) != true)
                return BadRequest(new { error = "runType must be \"Internal\", \"External\" or \"Outgoing\"." });

            List<string>? types = null;
            if (!external && !outgoing)
            {
                var allowed = new[] { "Record", "CC", "ForYourRef" };
                types = new List<string>();
                foreach (var t in (recordType ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                {
                    var match = allowed.FirstOrDefault(a => a.Equals(t, StringComparison.OrdinalIgnoreCase));
                    if (match == null)
                        return BadRequest(new { error = $"Unknown recordType \"{t}\". Use Record, CC or ForYourRef." });
                    if (!types.Contains(match)) types.Add(match);
                }
                if (types.Count == 0)
                    return BadRequest(new { error = "recordType is required for Internal (Record, CC, ForYourRef)." });
            }

            var (userMappings, mappingError) = await ReadUserMappingsAsync(file);
            if (mappingError != null)
                return mappingError;

            try
            {
                var scan = outgoing
                    ? await _migrationService.FindOutgoingRecordsForUserAsync(username, password, null)
                    : await _migrationService.FindRecordsForUserAsync(username, password, null, external, types);
                var totalFound = scan.Ids.Count;
                if (limit > 0) scan.Ids = scan.Ids.Take(limit).ToList();
                if (dryRun || scan.Ids.Count == 0) return Ok(new { dryRun, totalFound, scan });

                await _migrationService.RunMigrationForUserScanAsync(scan, userMappings);
                return Ok(new
                {
                    message = $"{scan.RunType} migration finished for {scan.Ids.Count} record(s) of {username}.",
                    totalFound,
                    scan
                });
            }
            catch (UnauthorizedAccessException ex)
            {
                return Unauthorized(new { error = ex.Message });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Migration by user failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Run the document-library migration for a specific inclusive range of folder IDs.
        /// Optionally accepts a JSON user-mapping file as multipart/form-data.
        /// </summary>
        [HttpPost("runForIdsDocLibrary")]
        public async Task<IActionResult> RunMigrationForIdsDocLibrary(
            [FromQuery] int startId,
            [FromQuery] int endId,
            IFormFile? file = null)
        {
            if (startId < 0 || endId <= startId)
            {
                return BadRequest(new
                {
                    error = "Invalid range. Ensure startId >= 0 and endId > startId."
                });
            }

            try
            {
                _logger.LogInformation(
                    "▶ Triggered document-library migration via API for range {StartId}-{EndId}.",
                    startId,
                    endId);

                var (userMappings, mappingError) = await ReadUserMappingsAsync(file);
                if (mappingError != null)
                    return mappingError;

                await _migrationService.RunMigrationForRecordIdsDocLibraryAsync(
                    startId,
                    endId,
                    userMappings);

                return Ok(new
                {
                    message = $"Document-library migration for range {startId}-{endId} finished."
                });
            }
            catch (JsonException ex)
            {
                return BadRequest(new { error = $"Invalid JSON format: {ex.Message}" });
            }
            catch (Exception ex)
            {
                _logger.LogError(
                    ex,
                    "❌ Document-library migration failed for range {StartId}-{EndId}.",
                    startId,
                    endId);
                return StatusCode(500, new { error = ex.Message });
            }
        }
        /// <summary>
        /// </summary>
        [HttpGet("runForExternalIncoming")]
        public async Task<IActionResult> RunDocumentLibraryMigrationAsync()
        {

            try
            {

                await _migrationService.RunDocumentLibraryMigrationAsync();

                return Ok(new { message = $"Migration completed successfully." });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Migration failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        
        /// <summary>
        /// </summary>
        [HttpGet("FindAndStoreAllUsersInJsonForDocumentLibary")]
        public async Task<IActionResult> FindAndStoreAllUsersInJsonForDocumentLibary()
        {
            try
            {

                await _migrationService.FindAndStoreAllUsersInJsonForDocumentLibary();

                return Ok(new { message = $"Migration completed successfully." });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Migration failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// User_Records ready for migration. Already-migrated items are counted but omitted unless includeMigrated=true.
        /// limit caps the ids returned (default 100; 0 = no cap); totalReady always has the full number.
        /// Swagger UI freezes on very large bodies, so for the full list use download=true (saves it as a JSON file).
        /// recordType filters on the SharePoint Record_Type (case-insensitive, comma-separate several); availableRecordTypes in the response lists the valid values.
        /// Example: GET /api/migration/ready/user-records?limit=100&amp;recordType=Internal
        /// </summary>
        [HttpGet("ready/user-records")]
        public async Task<IActionResult> GetReadyUserRecords([FromQuery] bool includeMigrated = false, [FromQuery] int limit = 100, [FromQuery] bool download = false, [FromQuery] string? recordType = null)
        {
            try
            {
                return ReadyResponse(await _migrationService.GetReadyUserRecordsAsync(includeMigrated, recordType), limit, download, "ready-user-records.json");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Failed to list User_Records ready for migration");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Records/Incoming folders ready for migration. Same parameters as ready/user-records.
        /// Example: GET /api/migration/ready/incoming?limit=100
        /// </summary>
        [HttpGet("ready/incoming")]
        public async Task<IActionResult> GetReadyIncomingRecords([FromQuery] bool includeMigrated = false, [FromQuery] int limit = 100, [FromQuery] bool download = false)
        {
            try
            {
                return ReadyResponse(await _migrationService.GetReadyIncomingRecordsAsync(includeMigrated), limit, download, "ready-incoming-records.json");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Failed to list Records/Incoming ready for migration");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        // Parses the "ids" form field: JSON such as {"ids":[9141,9174]} (a bare array [9141,9174] also works).
        // The GroupsList.json array. Also accepts what a multipart form can turn it into: Swagger UI sends each item of a pasted array as its
        // own "groupList" part and the endpoint joins the parts with commas ({...},{...}), so text starting with { is wrapped into an array.
        // Other paste variations work too: an invisible BOM or whitespace in front, the array wrapped in an object
        // ({ "groupList": [...] } or { "groups": [...] }), or the array pasted as a quoted JSON string.
        private static List<GroupItem>? ParseGroupList(string text, int depth = 0)
        {
            text = text.Trim().TrimStart('\uFEFF').Trim();
            if (text.StartsWith('{')) text = "[" + text + "]";

            using var doc = JsonDocument.Parse(text, new JsonDocumentOptions { AllowTrailingCommas = true });
            var root = doc.RootElement;

            // A single object that wraps the list.
            if (root.ValueKind == JsonValueKind.Array && root.GetArrayLength() == 1 && root[0].ValueKind == JsonValueKind.Object)
            {
                foreach (var prop in root[0].EnumerateObject())
                {
                    if (prop.Name.Equals("groupList", StringComparison.OrdinalIgnoreCase) || prop.Name.Equals("groups", StringComparison.OrdinalIgnoreCase))
                    {
                        root = prop.Value;
                        break;
                    }
                }
            }

            if (root.ValueKind == JsonValueKind.String && depth < 2)
                return ParseGroupList(root.GetString() ?? string.Empty, depth + 1);

            return root.Deserialize<List<GroupItem>>(new JsonSerializerOptions { PropertyNameCaseInsensitive = true, AllowTrailingCommas = true });
        }

        private static (List<int>? Ids, IActionResult? Error) ParseIds(string? ids)
        {
            const string msg = "ids must be JSON like { \"ids\": [9141, 9174] } with at least one number.";
            if (string.IsNullOrWhiteSpace(ids))
                return (null, new BadRequestObjectResult(new { error = msg }));
            try
            {
                using var doc = JsonDocument.Parse(ids, new JsonDocumentOptions { AllowTrailingCommas = true });
                var root = doc.RootElement;
                if (root.ValueKind == JsonValueKind.Object)
                {
                    var prop = root.EnumerateObject()
                        .FirstOrDefault(p => p.Name.Equals("ids", StringComparison.OrdinalIgnoreCase));
                    if (prop.Value.ValueKind != JsonValueKind.Array)
                        return (null, new BadRequestObjectResult(new { error = msg }));
                    root = prop.Value;
                }
                var list = JsonSerializer.Deserialize<List<int>>(root.GetRawText());
                if (list == null || list.Count == 0)
                    return (null, new BadRequestObjectResult(new { error = msg }));
                return (list, null);
            }
            catch (JsonException ex)
            {
                return (null, new BadRequestObjectResult(new { error = $"{msg} {ex.Message}" }));
            }
        }

        // Reads the optional user-mapping JSON upload. No file → (null, null), i.e. run without mappings.
        private async Task<(List<UserMapping>? Mappings, IActionResult? Error)> ReadUserMappingsAsync(IFormFile? file)
        {
            if (file == null || file.Length == 0)
            {
                _logger.LogInformation("No user mapping file provided. Proceeding without mappings.");
                return (null, null);
            }

            if (!file.FileName.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
                return (null, BadRequest(new { error = "Only JSON files are supported." }));

            using var reader = new StreamReader(file.OpenReadStream());
            var fileContent = await reader.ReadToEndAsync();

            if (string.IsNullOrWhiteSpace(fileContent))
                return (null, BadRequest(new { error = "JSON file is empty." }));

            List<UserMapping>? userMappings;
            try
            {
                userMappings = JsonSerializer.Deserialize<List<UserMapping>>(
                    fileContent,
                    new JsonSerializerOptions { PropertyNameCaseInsensitive = true });
            }
            catch (JsonException ex)
            {
                return (null, BadRequest(new { error = $"Invalid JSON format: {ex.Message}" }));
            }

            if (userMappings == null)
                return (null, BadRequest(new { error = "JSON must contain a valid user mapping array." }));

            _logger.LogInformation("📁 Loaded {Count} user mappings.", userMappings.Count);
            return (userMappings, null);
        }

        // download=true returns the whole list (limit ignored) as a JSON file so Swagger doesn't have to render it.
        private IActionResult ReadyResponse(ReadyRecordsResult result, int limit, bool download, string fileName)
        {
            result.TotalReady = result.Ids.Count;
            if (download)
            {
                var bytes = JsonSerializer.SerializeToUtf8Bytes(result, new JsonSerializerOptions
                {
                    WriteIndented = true,
                    PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                    Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                });
                return File(bytes, "application/json", fileName);
            }

            if (limit > 0)
            {
                result.Ids = result.Ids.Take(limit).ToList();
                result.FailedIds = result.FailedIds.Take(limit).ToList();
                result.FailedDetails = result.FailedDetails.Take(limit).ToList();
                result.FailedByCategory = result.FailedByCategory.ToDictionary(k => k.Key, k => k.Value.Take(limit).ToList());
                result.NotMigratedIds = result.NotMigratedIds.Take(limit).ToList();
            }
            return Ok(result);
        }

        /// <summary>
        /// Retries the records in an errors file. Optionally accepts a JSON user-mapping file as multipart/form-data.
        /// </summary>
        [HttpPost("retry-from-errors")]
        public async Task<IActionResult> RetryFromErrors([FromQuery] string fileName, IFormFile? file = null)
        {
            if (string.IsNullOrWhiteSpace(fileName))
                return BadRequest(new { error = "File name must be provided." });

            var (userMappings, mappingError) = await ReadUserMappingsAsync(file);
            if (mappingError != null)
                return mappingError;

            try
            {

                await _migrationService.RetryErrors(fileName, userMappings);

                return Ok(new { message = $"Migration completed successfully." });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Migration failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Retries the folders in a doc-library errors file. Optionally accepts a JSON user-mapping file as multipart/form-data.
        /// </summary>
        [HttpPost("retry-from-errors-doc-lib")]
        public async Task<IActionResult> RetryFromErrorsDocLib([FromQuery] string fileName, IFormFile? file = null)
        {
            if (string.IsNullOrWhiteSpace(fileName))
                return BadRequest(new { error = "File name must be provided." });

            var (userMappings, mappingError) = await ReadUserMappingsAsync(file);
            if (mappingError != null)
                return mappingError;

            try
            {

                await _migrationService.RetryErrorsDocLib(fileName, userMappings);

                return Ok(new { message = $"Migration completed successfully." });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Migration failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Groups the incoming items by Path and attaches AD members to each group.
        /// </summary>
        [HttpPost("groups-with-members")]
        public async Task<IActionResult> GetGroupsWithMembers(
            [FromBody] List<GroupItem> groups,
            [FromServices] AdExplorerService adService,
            CancellationToken ct)
        {
            if (groups == null || groups.Count == 0)
                return BadRequest(new { error = "Request body must be a non-empty list of groups." });

            try
            {
                return Ok(await adService.GetMembersByPathAsync(groups, ct));
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ Failed to get groups with members");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Creates the groups (with members and subgroups) from the attached JSON file on the IAM side.
        /// unitId is applied to every group. Use dryRun=true to download the generated payloads as iam-groups-payload.json instead of posting.
        /// </summary>
        [HttpPost("iam-groups")]
        public async Task<IActionResult> CreateIamGroups(
            [FromServices] IamGroupMigrationService iamGroups,
            IFormFile file,
            [FromQuery] string? unitId = null,
            [FromQuery] bool dryRun = true,
            CancellationToken ct = default)
        {
            if (file == null || file.Length == 0)
                return BadRequest(new { error = "Attach the groups JSON file." });
            if (!dryRun && string.IsNullOrWhiteSpace(unitId))
                return BadRequest(new { error = "unitId is required when dryRun=false." });

            try
            {
                using var reader = new StreamReader(file.OpenReadStream());
                var json = await reader.ReadToEndAsync(ct);

                var input = JsonSerializer.Deserialize<List<UpdatedPathEntry>>(json,
                    new JsonSerializerOptions { PropertyNameCaseInsensitive = true });
                if (input == null || input.Count == 0)
                    return BadRequest(new { error = "Input contains no groups." });

                var report = await iamGroups.RunAsync(input, unitId, dryRun, ct);

                if (dryRun)
                {
                    // Dry run: return the generated payloads as a downloadable JSON file.
                    var bytes = JsonSerializer.SerializeToUtf8Bytes(report.Payloads, new JsonSerializerOptions
                    {
                        WriteIndented = true,
                        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
                        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                    });
                    return File(bytes, "application/json", "iam-groups-payload.json");
                }

                return Ok(report);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ IAM group creation failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Creates every group in IAM and adds their AD members (multipart/form-data). Fields: dryRun (default true), download,
        /// groupList = the GroupsList.json array as JSON text, mapping = the optional mapping file ([ { "prevUserName", "currentUserName" } ]).
        /// Position per group: the mapping of the last segment of its path is looked up in IAM first, else that segment itself.
        /// Groups IAM already has are not failures and still get their members; their position is set to the one looked up
        /// (PUT IamGroups:UpdateGroupUrl, found through IamGroups:GroupListUrl). The unit is IamGroups:UnitId from appsettings.json.
        /// dryRun=true sends nothing; the report shows positions and members.
        /// </summary>
        [HttpPost("iam-groups-with-members")]
        public async Task<IActionResult> CreateIamGroupsWithMembers(
            [FromServices] IamGroupSyncService sync,
            [FromForm] IamGroupsSyncRequest request,
            CancellationToken ct = default)
        {
            // Swagger UI sends each item of a pasted array as its own "groupList" part, and model binding keeps only the first part of a
            // string property. Read every part and join them with commas: {...},{...} is turned back into an array by ParseGroupList.
            var parts = Request.Form["groupList"].Where(v => !string.IsNullOrWhiteSpace(v)).Select(v => v!).ToList();
            var groupListText = parts.Count > 0 ? string.Join(",", parts) : request?.GroupList;
            if (string.IsNullOrWhiteSpace(groupListText))
                return BadRequest(new { error = "groupList is required (the GroupsList.json array as JSON text)." });

            List<GroupItem>? list;
            try
            {
                list = ParseGroupList(groupListText);
            }
            catch (JsonException ex)
            {
                var start = groupListText.Trim().Replace("\r", " ").Replace("\n", " ");
                if (start.Length > 40) start = start[..40];
                return BadRequest(new { error = $"Invalid groupList JSON: {ex.Message} The text received starts with: {start}  groupList must be the array of groups: [ {{ ... }}, {{ ... }} ]." });
            }
            if (list == null || list.Count == 0)
                return BadRequest(new { error = "groupList is empty." });

            var (userMappings, mappingError) = await ReadUserMappingsAsync(request.Mapping);
            if (mappingError != null)
                return mappingError;

            var dryRun = request.DryRun;
            var download = request.Download;

            try
            {
                var report = await sync.RunAsync(list, userMappings, null, dryRun, ct);

                if (download)
                {
                    var bytes = JsonSerializer.SerializeToUtf8Bytes(report, new JsonSerializerOptions
                    {
                        WriteIndented = true,
                        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
                        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                    });
                    return File(bytes, "application/json", dryRun ? "iam-groups-sync-dryrun.json" : "iam-groups-sync-report.json");
                }
                return Ok(report);
            }
            catch (InvalidOperationException ex)
            {
                return BadRequest(new { error = ex.Message });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ IAM groups with members failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }
        /// <summary>
        /// Migrates every user's signature (library "Signature": "{DisplayName}.png") and stamp ("teeter", library "Teeter":
        /// "{DisplayName} - English.png" / "{DisplayName} - Amharic.png"). The body is the array of AD users (UserDetails.json shape);
        /// a file's user is found by its display name (also without Mr./Dr./... and by Name / Description). Files whose user is not
        /// found, is ambiguous or whose name does not parse are reported and skipped. Each file is uploaded to MinIO
        /// (signatures/{username}.png, stamps/{username}-{en|am}.png) and then reported to IAM (UserAssets:SignaturesUrl / StampsUrl),
        /// which attaches it to the user; only files whose upload worked are reported. Files IAM passed or skipped are written to the
        /// checkpoint (UserAssets:CheckpointFile) and skipped on the next run. Like the records migration, a real run appends to
        /// user-assets-success.json / user-assets-errors.json / user-assets-runs.json in SharePoint:SuccessFilePath / ErrorFilePath / RunLogPath. A stamp of a user with several positions is attached to the first position IAM lists
        /// for them (IAM's failure names them, the id is looked up with IamGroups:PositionLookupUrl and the row is resent with positionId).
        /// dryRun=true (default) uploads and sends nothing and returns the parsing, the user matching and the exact IAM requests.
        /// type = signature | teeter (empty = both). limit = only the first N files (0 = all).
        /// </summary>
        [HttpPost("user-signatures-teeters")]
        public async Task<IActionResult> MigrateUserSignaturesAndTeeters(
            [FromServices] UserAssetMigrationService userAssets,
            [FromBody] List<UserAssetUserInput> users,
            [FromQuery] string? type = null,
            [FromQuery] bool dryRun = true,
            [FromQuery] int limit = 0,
            CancellationToken ct = default)
        {
            if (users == null || users.Count == 0)
                return BadRequest(new { error = "Request body must be a non-empty array of users." });

            try
            {
                return Ok(await userAssets.RunAsync(users, type, dryRun, limit, ct));
            }
            catch (Exception ex) when (ex is InvalidOperationException or ArgumentException)
            {
                return BadRequest(new { error = ex.Message });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ User signatures/teeters migration failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }

        /// <summary>
        /// Takes existing IAM groups (the array the IAM groups API returns), reads each group's members from the AD service
        /// and sends { "unitKey": unitKey, "groupKey": key, "usernames": [usernames + nested group keys] } to IamGroups:GroupMembersUrl,
        /// one request per group. unitKey is MinIO:UnitKey from appsettings. dryRun=true (default) sends nothing and returns the
        /// exact requests under "requests". A real run writes a report and a retry file (failed groups, same input format).
        /// Set download=true to get the whole report as a JSON file instead of rendering it in Swagger.
        /// Optional per group: "adGroupName" when the AD group is not named like name.en.
        /// </summary>
        [HttpPost("iam-group-members")]
        public async Task<IActionResult> UpdateIamGroupMembers(
            [FromServices] IamGroupMembersService groupMembers,
            [FromBody] List<IamGroupInput> groups,
            [FromQuery] bool dryRun = true,
            [FromQuery] bool download = false,
            CancellationToken ct = default)
        {
            if (groups == null || groups.Count == 0)
                return BadRequest(new { error = "Request body must be a non-empty array of IAM groups." });

            try
            {
                var report = await groupMembers.RunAsync(groups, dryRun, ct);

                if (download)
                {
                    var bytes = JsonSerializer.SerializeToUtf8Bytes(report, new JsonSerializerOptions
                    {
                        WriteIndented = true,
                        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
                        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                    });
                    return File(bytes, "application/json", dryRun ? "iam-group-members-dryrun.json" : "iam-group-members-report.json");
                }

                return Ok(report);
            }
            catch (InvalidOperationException ex)
            {
                return BadRequest(new { error = ex.Message });
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "❌ IAM group members update failed");
                return StatusCode(500, new { error = ex.Message });
            }
        }
    }

}

public class RetryRequest
{
    public string RecordsList { get; set; } = string.Empty;
    public string TasksList { get; set; } = string.Empty;
    public List<int> RecordIds { get; set; } = new();
}
