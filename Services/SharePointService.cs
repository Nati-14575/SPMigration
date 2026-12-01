using System.IO;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using SPMigration.Models;

public class SharePointService
{
    private readonly HttpClient _client;
    private readonly string _siteUrl;
    private readonly string _absUrl;
    private readonly string _userFile;
    // Internal name of the task field holding Record / CC / ForYourRef. Selecting a field that does not exist makes SharePoint answer 400.
    private readonly string _taskRecordTypeField;
    // Second CC people/group column on User_Records; its names are merged into ccPosition after CC_To.
    private const string RecordCcEmployeeField = "Employee_CC";
    // "For your reference" people/group column on User_Records; sent as forYourReferencePosition.
    private const string RecordForYouRefsField = "ForYouRefs";
    private readonly bool _rejectUnauthorized;
    private readonly string _defaultDomain;
    private readonly HashSet<string> _uniqueUsers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    public SharePointService(IConfiguration config)
    {
        _siteUrl = config["SharePoint:SiteUrl"];
        _absUrl = config["SharePoint:AbsUrl"];
        _userFile = config["SharePoint:UniqueUsers"];
        _taskRecordTypeField = config["SharePoint:TaskRecordTypeField"]?.Trim() ?? "RecordType";
        var handler = new HttpClientHandler
        {
            Credentials = new NetworkCredential(
                config["SharePoint:Username"],
                config["SharePoint:Password"],
                config["SharePoint:Domain"]
            )
        };

        // Equivalent to Node.js rejectUnauthorized: false. Keep validation enabled
        // unless the setting is explicitly disabled for a trusted migration network.
        var rejectUnauthorized = config.GetValue("SharePoint:RejectUnauthorized", true);
        _rejectUnauthorized = rejectUnauthorized;
        _defaultDomain = config["SharePoint:Domain"];
        if (!rejectUnauthorized)
        {
            handler.ServerCertificateCustomValidationCallback =
                HttpClientHandler.DangerousAcceptAnyServerCertificateValidator;
        }

        _client = new HttpClient(handler)
        {
            Timeout = TimeSpan.FromMinutes(10)
        };
        LoadExistingUsers();
    }

    private void TrackUser(object input)
    {
        if (input == null) return;

        if (input is string userName)
        {
            AddUser(userName);
        }
        else if (input is IEnumerable<string> users)
        {
            foreach (var user in users)
            {
                AddUser(user);
            }
        }
    }

    private void AddUser(string userName)
    {
        if (!string.IsNullOrWhiteSpace(userName) && _uniqueUsers.Add(userName))
        {
            SaveUsers(new MigratedUser
            {
                UserName = userName
            });
        }
    }


    private void SaveUsers(MigratedUser newUser)
    {
        if (string.IsNullOrWhiteSpace(_userFile))
        {
            throw new InvalidOperationException("SharePoint:UniqueUsers must be configured with a file path.");
        }

        var directory = Path.GetDirectoryName(_userFile);
        if (!string.IsNullOrWhiteSpace(directory))
        {
            Directory.CreateDirectory(directory);
        }

        List<MigratedUser> users;
        if (File.Exists(_userFile))
        {
            var json = File.ReadAllText(_userFile);
            users = JsonSerializer.Deserialize<List<MigratedUser>>(json) ?? new List<MigratedUser>();
        }
        else
        {
            users = new List<MigratedUser>();
        }

        users.Add(newUser);
        var updatedJson = JsonSerializer.Serialize(users, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(_userFile, updatedJson);
    }

    private void LoadExistingUsers()
    {
        if (File.Exists(_userFile))
        {
            var json = File.ReadAllText(_userFile);
            var users = JsonSerializer.Deserialize<List<MigratedUser>>(json) ?? new List<MigratedUser>();

            foreach (var user in users)
            {
                if (!string.IsNullOrWhiteSpace(user.UserName))
                    _uniqueUsers.Add(user.UserName);
            }
        }
    }

    // ✅ Get new digest (needed for POSTs)
    private async Task<string> GetRequestDigestAsync()
    {
        var url = $"{_siteUrl}/_api/contextinfo";
        var request = new HttpRequestMessage(HttpMethod.Post, url);
        request.Headers.Add("Accept", "application/json;odata=verbose");

        var response = await _client.SendAsync(request);
        var result = await response.Content.ReadAsStringAsync();

        using var doc = JsonDocument.Parse(result);
        return doc.RootElement
                  .GetProperty("d")
                  .GetProperty("GetContextWebInformation")
                  .GetProperty("FormDigestValue")
                  .GetString();
    }

    // ✅ Generic RLDS call
    private async Task<JsonDocument> InvokeRLDSAsync(string listTitle, string viewXml, string nextHref = null)
    {
        if (!string.IsNullOrEmpty(nextHref))
        {
            // follow paging link
            var resp = await _client.GetAsync(nextHref);
            var json = await resp.Content.ReadAsStringAsync();
            return JsonDocument.Parse(json);
        }

        var digest = await GetRequestDigestAsync();
        var url = $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/RenderListDataAsStream";

        var payload = new
        {
            parameters = new
            {
                RenderOptions = 2,
                ViewXml = viewXml,
                AddRequiredFields = true
            }
        };

        var req = new HttpRequestMessage(HttpMethod.Post, url);
        req.Headers.Add("Accept", "application/json;odata=nometadata");
        req.Headers.Add("X-RequestDigest", digest);
        req.Content = new StringContent(JsonSerializer.Serialize(payload), Encoding.UTF8, "application/json");

        var response = await _client.SendAsync(req);
        var content = await response.Content.ReadAsStringAsync();

        return JsonDocument.Parse(content);
    }

    // ✅ Get records with RLDS
    public async Task<List<int>> GetRecordIdsAsync(string listTitle, int lastProcessedId, int rowLimit, List<UserMapping> userMappings = null)
    {
        var digest = await GetRequestDigestAsync();

        var whereClause = lastProcessedId > 0
     ? $@"
      <And>
        <Lt>
          <FieldRef Name='ID' />
          <Value Type='Counter'>{lastProcessedId}</Value>
        </Lt>
        <Eq>
          <FieldRef Name='Status' />
          <Value Type='Text'>Sent</Value>
        </Eq>
      </And>"
     : @"
        <Eq>
          <FieldRef Name='Status' />
          <Value Type='Text'>Sent</Value>
        </Eq>";

        var viewXml = $@"
<View>
  <Query>
    <Where>
      {whereClause}
    </Where>
    <OrderBy>
      <FieldRef Name='ID' Ascending='False' />
    </OrderBy>
  </Query>
  <ViewFields>
    <FieldRef Name='ID' />
  </ViewFields>
  <RowLimit Paged='TRUE'>{rowLimit}</RowLimit>
</View>";


        var payload = new
        {
            parameters = new { ViewXml = viewXml, RenderOptions = 2 }
        };

        var req = new HttpRequestMessage(HttpMethod.Post,
            $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/RenderListDataAsStream");
        req.Headers.Add("Accept", "application/json;odata=verbose");
        req.Headers.Add("X-RequestDigest", digest);
        req.Content = new StringContent(JsonSerializer.Serialize(payload), Encoding.UTF8, "application/json");

        var res = await _client.SendAsync(req);
        res.EnsureSuccessStatusCode();
        var raw = await res.Content.ReadAsStringAsync();

        using var doc = JsonDocument.Parse(raw);
        var rows = doc.RootElement.GetProperty("Row");

        return rows.EnumerateArray()
                   .Select(r => int.TryParse(r.GetProperty("ID").GetString(), out var id) ? id : 0)
                   .Where(id => id > 0)
                   .ToList();
    }
    /// <summary>True when the list has an item with this id (any status). A 404 means the id was never used or the item was deleted.</summary>
    public async Task<bool> ListItemExistsAsync(string listTitle, int id)
    {
        using var req = new HttpRequestMessage(HttpMethod.Get, $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/items({id})?$select=Id");
        req.Headers.Add("Accept", "application/json;odata=nometadata");
        using var res = await _client.SendAsync(req);
        if (res.StatusCode == HttpStatusCode.NotFound) return false;
        res.EnsureSuccessStatusCode();
        return true;
    }

    public async Task<SharePointRecord?> GetRecordByIdAsync(string listTitle, int id, List<UserMapping> userMappings = null)
    {
        // Build query with expand for user fields
        string BuildUrl(bool withExtraColumns)
        {
            const string cc = RecordCcEmployeeField;
            const string fy = RecordForYouRefsField;
            return $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/items({id})" +
                   "?$select=*," +
                   "Author/Id,Author/Title,Author/Name," +
                   "Editor/Id,Editor/Title,Editor/Name," +
                   "Receiving_Users/Id,Receiving_Users/Title,Receiving_Users/Name," +
                   "Receiving_Department/Id,Receiving_Department/Title,Receiving_Department/Name," +
                   "CC_To/Id,CC_To/Title,CC_To/Name" +
                   (withExtraColumns ? $",{cc}/Id,{cc}/Title,{cc}/Name,{fy}/Id,{fy}/Title,{fy}/Name" : "") +
                   "&$expand=Author,Editor,Receiving_Users,Receiving_Department,CC_To" +
                   (withExtraColumns ? $",{cc},{fy}" : "");
        }

        async Task<HttpResponseMessage> GetItemAsync(string itemUrl)
        {
            var itemReq = new HttpRequestMessage(HttpMethod.Get, itemUrl);
            itemReq.Headers.Add("Accept", "application/json;odata=verbose");
            return await _client.SendAsync(itemReq);
        }

        var res = await GetItemAsync(BuildUrl(true));
        if (!res.IsSuccessStatusCode)
        {
            // A column SharePoint does not know makes the whole item request fail, which would look like a missing record and
            // skip every record silently. If the item reads fine without them, fail with a message that names the columns instead.
            var withoutExtra = await GetItemAsync(BuildUrl(false));
            if (withoutExtra.IsSuccessStatusCode)
                throw new InvalidOperationException(
                    $"Could not read column '{RecordCcEmployeeField}' or '{RecordForYouRefsField}' of {listTitle} item {id}. Check that both columns exist on the list.");
            res = withoutExtra;
        }
        if (!res.IsSuccessStatusCode) return null;

        var raw = await res.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(raw);

        var d = doc.RootElement.GetProperty("d");

        // ✅ Only proceed if Status == "Sent"
        var status = d.TryGetProperty("Status", out var st) ? st.GetString() : null;
        if (!string.Equals(status, "Sent", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        var recordType = d.TryGetProperty("Record_Type", out var rt) ? rt.GetString() : null;
        var newRecord = new SharePointRecord
        {
            ID = d.GetProperty("ID").GetInt32(),
            Title = d.TryGetProperty("Title", out var title) ? title.GetString() : null,
            Subject = d.TryGetProperty("Subject", out var subj) ? subj.GetString() : null,
            Original_Content = d.TryGetProperty("Original_Content", out var oc) ? oc.GetString() : null,
            FileLeafRef = d.TryGetProperty("FileLeafRef", out var fl) ? fl.GetString() : null,
            Reference_Number = d.TryGetProperty("Reference_Number", out var rn) ? rn.GetString() : null,
            Record_Type = recordType,
            Recipient_Organization_Name = recordType == "Internal" ? "" : d.TryGetProperty("Receiver", out var ron) ? ron.GetString() : null,
            CC_Organization_Name = recordType == "Internal" ? "" : d.TryGetProperty("CCReceiver", out var con) ? con.GetString() : null,
            Sending_Organization_Name = d.TryGetProperty("Sending_Organization_Name", out var son) ? son.GetString() : null,
            Status = status,
            GregorianDate = d.TryGetProperty("GregorianDate", out var gd) && gd.ValueKind == JsonValueKind.String
                ? DateTime.Parse(gd.GetString()) : null,
            Created = d.TryGetProperty("Created", out var cr) && cr.ValueKind == JsonValueKind.String
                ? DateTime.Parse(cr.GetString()) : DateTime.MinValue,
            Modified = d.TryGetProperty("Modified", out var md) && md.ValueKind == JsonValueKind.String
                ? DateTime.Parse(md.GetString()) : DateTime.MinValue,

            // ✅ User fields
            Author = d.GetUserFieldSafe("Author", userMappings),
            Editor = d.GetUserFieldSafe("Editor", userMappings),
            Receiving_Users = d.ResolveUsersOrGroups("Receiving_Users", userMappings),
            Receiving_Department = d.ResolveUsersOrGroups("Receiving_Department", userMappings),
            CC_To = d.ResolveUsersOrGroups("CC_To", userMappings),
            Employee_CC = d.ResolveUsersOrGroups(RecordCcEmployeeField, userMappings),
            ForYouRefs = d.ResolveUsersOrGroups(RecordForYouRefsField, userMappings),
            Sending_Department = d.TryGetProperty("Sending_Department", out var sd) ? sd.GetString() : null
        };
        TrackUser(newRecord.Author);
        TrackUser(newRecord.Editor);
        TrackUser(newRecord.Receiving_Department);
        TrackUser(newRecord.Receiving_Users);
        TrackUser(newRecord.CC_To);
        TrackUser(newRecord.Employee_CC);
        TrackUser(newRecord.ForYouRefs);
        return newRecord;
    }

    public async Task<SharePointRecord?> GetRecordOfficerDetailsByIdAsync(int id, List<UserMapping> userMappings = null)
    {
        var url = $"{_siteUrl}/_api/web/lists/getbytitle('Records')/items?$filter=RecordId eq {id}" +
                  "&$select=ID,Reference_Number,Date_Of_Dispatch,Author/Id,Author/Title,Author/Name&$expand=Author";

        var req = new HttpRequestMessage(HttpMethod.Get, url);
        req.Headers.Add("Accept", "application/json;odata=verbose");

        var res = await _client.SendAsync(req);
        if (!res.IsSuccessStatusCode) return null;

        var raw = await res.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(raw);

        var results = doc.RootElement.GetProperty("d").GetProperty("results");
        if (results.GetArrayLength() == 0) return null;

        var d = results[0];
        var newRecord = new SharePointRecord
        {
            ID = d.GetProperty("ID").GetInt32(),
            Reference_Number = d.TryGetProperty("Reference_Number", out var rn) ? rn.GetString() : null,
            DispatchedBy = d.GetUserFieldSafe("Author", userMappings),
            DateOfDispatch = d.TryGetProperty("Date_Of_Dispatch", out var cr) && cr.ValueKind == JsonValueKind.String
                ? DateTime.Parse(cr.GetString()) : DateTime.MinValue

        };

        TrackUser(newRecord.DispatchedBy);
        return newRecord;
    }


    // ✅ Get tasks for record with RLDS
    public async Task<List<SharePointTask>> GetTasksForRecordAsync(string listTitle, int recordId, int rowLimit = 500, List<UserMapping> userMappings = null )
    {
        var url =
            $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/items?" +
            $"$select=Id,Parent_x0020_ID,Created,Modified,Body,TaskStatus,Reassign_x0020_Remark," +
            $"Author/Id,Author/Title,Author/Name," +
            $"AssignedTo/Id,AssignedTo/Title,AssignedTo/Name" +
            $"&$expand=Author,AssignedTo" +
            $"&$filter=Parent_x0020_ID eq {recordId}" +
            $"&$orderby=Id asc" +
            $"&$top={rowLimit}";

        var req = new HttpRequestMessage(HttpMethod.Get, url);
        req.Headers.Add("Accept", "application/json;odata=verbose");

        var res = await _client.SendAsync(req);
        res.EnsureSuccessStatusCode();

        var raw = await res.Content.ReadAsStringAsync();
        var tasks = new List<SharePointTask>();

        using var doc = JsonDocument.Parse(raw);
        if (doc.RootElement.TryGetProperty("d", out var d) &&
            d.TryGetProperty("results", out var results))
        {
            foreach (var row in results.EnumerateArray())
            {
                var newTask = new SharePointTask
                {
                    ID = row.GetProperty("Id").GetInt32(),
                    Parent_x0020_ID = row.GetProperty("Parent_x0020_ID").GetInt32(),
                    Created = row.GetProperty("Created").GetDateTime(),
                    Modified = row.GetProperty("Modified").GetDateTime(),
                    TaskStatus = row.TryGetProperty("TaskStatus", out var status) ? status.GetString() ?? "" : "",
                    Reassign_x0020_Remark = row.TryGetProperty("Reassign_x0020_Remark", out var remark) ? remark.GetString() ?? "" : "",

                    // 🔥 Reuse your existing helpers
                    Author = row.GetUserFieldSafe("Author", userMappings),
                    AssignedTo = row.GetUserFieldSafe("AssignedTo", userMappings)
                };
                tasks.Add(newTask);

                TrackUser(newTask.AssignedTo);
                TrackUser(newTask.Author);
            }
        }

        return tasks;
    }
    public async Task<List<SharePointTask>> GetParentTasksForRecordAsync(string listTitle, int recordId, int rowLimit = 500, List<UserMapping> userMappings = null)
    {
        var url =
            $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/items?" +
            $"$select=Id,RecordId,Created,Modified," +
            $"Author/Id,Author/Title,Author/Name," +
            $"ReceivingDepartment/Id,ReceivingDepartment/Title,ReceivingDepartment/Name,Record_Type" +
            $"&$expand=Author,ReceivingDepartment" +
            $"&$filter=RecordId eq {recordId} and Record_Type eq 'Record'" +
            $"&$orderby=Id asc" +
            $"&$top={rowLimit}";

        var req = new HttpRequestMessage(HttpMethod.Get, url);
        req.Headers.Add("Accept", "application/json;odata=verbose");

        var res = await _client.SendAsync(req);
        res.EnsureSuccessStatusCode();

        var raw = await res.Content.ReadAsStringAsync();
        var tasks = new List<SharePointTask>();

        using var doc = JsonDocument.Parse(raw);
        if (doc.RootElement.TryGetProperty("d", out var d) &&
            d.TryGetProperty("results", out var results))
        {
            foreach (var row in results.EnumerateArray())
            {
                var newTask = new SharePointTask
                {
                    ID = row.GetProperty("Id").GetInt32(),
                    Created = row.GetProperty("Created").GetDateTime(),
                    Modified = row.GetProperty("Modified").GetDateTime(),
                    Author = row.GetUserFieldSafe("Author", userMappings),
                    AssignedTo = row.ResolveUsersOrGroups("ReceivingDepartment", userMappings)[0]
                };
                tasks.Add(newTask);

                TrackUser(newTask.AssignedTo);
                TrackUser(newTask.Author);
            }
        }

        return tasks;
    }
    public async Task<List<SharePointTask>> GetParentTasksForIncomingRecordAsync(string listTitle, int recordId, int rowLimit = 500, List<UserMapping> userMappings = null)
    {
        var url =
            $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/items?" +
            $"$select=Id,RecordId,Created,Modified," +
            $"Author/Id,Author/Title,Author/Name," +
            $"AssignedTo/Id,AssignedTo/Title,AssignedTo/Name" +
            $"&$expand=Author,AssignedTo" +
            $"&$filter=RecordId eq {recordId}" +
            $"&$orderby=Id asc" +
            $"&$top={rowLimit}";

        var req = new HttpRequestMessage(HttpMethod.Get, url);
        req.Headers.Add("Accept", "application/json;odata=verbose");

        var res = await _client.SendAsync(req);
        res.EnsureSuccessStatusCode();

        var raw = await res.Content.ReadAsStringAsync();
        var tasks = new List<SharePointTask>();

        using var doc = JsonDocument.Parse(raw);
        if (doc.RootElement.TryGetProperty("d", out var d) &&
            d.TryGetProperty("results", out var results))
        {
            foreach (var row in results.EnumerateArray())
            {
                var newTask = new SharePointTask
                {
                    ID = row.GetProperty("Id").GetInt32(),
                    Created = row.GetProperty("Created").GetDateTime(),
                    Modified = row.GetProperty("Modified").GetDateTime(),
                    Author = row.GetUserFieldSafe("Author", userMappings),
                    AssignedTo = row.ResolveUsersOrGroups("AssignedTo", userMappings)[0]
                };
                tasks.Add(newTask);
                TrackUser(newTask.AssignedTo);
                TrackUser(newTask.Author);
            }
        }

        return tasks;
    }

    /// <param name="readRecordType">True only for lists that have the Record / CC / ForYourRef column (Internal_Records_Associated_Task).</param>
    public async Task<List<SharePointTask>> GetIncomingTasksForRecordAsync(string listTitle, int recordId, int rowLimit = 500, List<UserMapping> userMappings = null, bool readRecordType = false)
    {
        var typeField = readRecordType ? _taskRecordTypeField : "";
        var url =
            $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/items?" +
            $"$select=Id,ParentId,RecordID,Created,Modified,Body,TaskStatus,Reassign_x0020_Remark,Parent_task_idId,Parent_TaskId," +
            (string.IsNullOrEmpty(typeField) ? "" : $"{typeField},") +
            $"Author/Id,Author/Title,Author/Name," +
            $"AssignedTo/Id,AssignedTo/Title,AssignedTo/Name" +
            $"&$expand=Author,AssignedTo" +
            $"&$filter=RecordID eq {recordId}" +
            $"&$orderby=Id asc" +
            $"&$top={rowLimit}";

        async Task<HttpResponseMessage> GetTasksAsync(string tasksUrl)
        {
            var taskReq = new HttpRequestMessage(HttpMethod.Get, tasksUrl);
            taskReq.Headers.Add("Accept", "application/json;odata=verbose");
            return await _client.SendAsync(taskReq);
        }

        var res = await GetTasksAsync(url);
        if (!res.IsSuccessStatusCode && !string.IsNullOrEmpty(typeField))
        {
            // A column SharePoint does not know makes the whole request fail with a bare 400. If it reads fine without the
            // record-type column, fail with a message that names the column and the setting instead.
            var withoutType = url.Replace($"{typeField},", "");
            if ((await GetTasksAsync(withoutType)).IsSuccessStatusCode)
                throw new InvalidOperationException(
                    $"Could not read column '{typeField}' of list '{listTitle}'. Set SharePoint:TaskRecordTypeField to the internal name " +
                    "of the Record / CC / ForYourRef column on that list (empty = do not read it).");
        }
        res.EnsureSuccessStatusCode();

        var raw = await res.Content.ReadAsStringAsync();
        var tasks = new List<SharePointTask>();

        using var doc = JsonDocument.Parse(raw);
        if (doc.RootElement.TryGetProperty("d", out var d) &&
            d.TryGetProperty("results", out var results))
        {
            foreach (var row in results.EnumerateArray())
            {
                var assignedUsers = row.ResolveUsersOrGroups("AssignedTo", userMappings);

                if (assignedUsers == null || !assignedUsers.Any())
                {
                    // ❌ skip tasks without AssignedTo
                    continue;
                }

                var taskRecordType = !string.IsNullOrEmpty(typeField) &&
                                     row.TryGetProperty(typeField, out var rtProp) &&
                                     rtProp.ValueKind == JsonValueKind.String
                    ? rtProp.GetString() ?? ""
                    : "";

                // Handle parent task id (string or number)
                int parentTaskId = 0;
                foreach (var propertyName in new[] { "Parent_TaskId", "Parent_task_idId" })
                {
                    if (!row.TryGetProperty(propertyName, out var ptid))
                        continue;

                    if (ptid.ValueKind == JsonValueKind.Number &&
                        ptid.TryGetInt32(out var number) && number > 0) 
                    {
                        parentTaskId = number;
                        break;
                    }

                    if (ptid.ValueKind == JsonValueKind.String &&
                        int.TryParse(ptid.GetString(), out var parsed) && parsed > 0)
                    {
                        parentTaskId = parsed;
                        break;
                    }
                }
                int Id = row.GetProperty("Id").GetInt32();
                foreach (var assigned in assignedUsers)
                {
                    var newTask = new SharePointTask
                    {
                        ID = Id,
                        Created = row.GetProperty("Created").GetDateTime(),
                        Modified = row.GetProperty("Modified").GetDateTime(),
                        TaskStatus = row.TryGetProperty("TaskStatus", out var status) ? status.GetString() ?? "" : "",
                        Reassign_x0020_Remark = row.TryGetProperty("Reassign_x0020_Remark", out var remark) ? remark.GetString() ?? "" : "",
                        Author = row.GetUserFieldSafe("Author", userMappings),
                        AssignedTo = assigned,
                        RecordType = taskRecordType,
                        Parent_task_id = (parentTaskId == Id) ? 0 : parentTaskId
                    };
                    tasks.Add(newTask);
                    TrackUser(newTask.AssignedTo);
                    TrackUser(newTask.Author);
                }
            }


        }

        return tasks;
    }

    public async Task<List<SharePointTask>> GetParentWithIncomingTasksAsync(
    string listTitle, string subTaskListTitle, int recordId, List<UserMapping> userMappings = null )
    {
        // User_Records flow: subTaskListTitle is Internal_Records_Associated_Task, which has the Record / CC / ForYourRef column.
        var subs = await GetIncomingTasksForRecordAsync(subTaskListTitle, recordId, 500, userMappings, readRecordType: true);

        return subs;
    }
    public async Task<List<SharePointTask>> GetParentWithExternalIncomingTasksAsync(
    string listTitle, string subTaskListTitle, int recordId, List<UserMapping> userMappings = null)
    {
        var subs = await GetIncomingTasksForRecordAsync(subTaskListTitle, recordId, 500, userMappings);


        return subs;
    }


    public async Task<List<(string FileName, byte[] Bytes, string contentType)>> GetItemAttachmentsAsync(string listTitle, int itemId)
    {
        var url = $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/items({itemId})/AttachmentFiles";
        var req = new HttpRequestMessage(HttpMethod.Get, url);
        req.Headers.Add("Accept", "application/json;odata=verbose");

        var res = await _client.SendAsync(req);
        res.EnsureSuccessStatusCode();
        var raw = await res.Content.ReadAsStringAsync();

        var files = new List<(string FileName, byte[] Bytes, string contentType)>();

        using var doc = JsonDocument.Parse(raw);
        var results = doc.RootElement
                         .GetProperty("d")
                         .GetProperty("results");

        foreach (var f in results.EnumerateArray())
        {
            var fileName = f.GetProperty("FileName").GetString();
            var fileUrl = f.GetProperty("ServerRelativeUrl").GetString();

            // Download file bytes
            var fileReq = new HttpRequestMessage(HttpMethod.Get, $"{_absUrl}{fileUrl}");
            var fileRes = await _client.SendAsync(fileReq);
            fileRes.EnsureSuccessStatusCode();

            var bytes = await fileRes.Content.ReadAsByteArrayAsync();
            var contentType = fileRes.Content.Headers.ContentType?.MediaType ?? "application/octet-stream";

            files.Add((fileName, bytes, contentType));
        }


        return files;
    }

    public async Task<List<int>> GetIncomingFolderIdsAsync(
     string libraryName,
     string incomingFolderName = "Incoming",
     int? lastProcessedId = null)
    {
        var ids = new List<int>();
        const int pageSize = 5000;
        var last = lastProcessedId ?? 0;

        while (true)
        {
            var endpoint =
                $"{_siteUrl}/_api/web/GetFolderByServerRelativeUrl('{libraryName}/{incomingFolderName}')/Folders" +
                $"?$filter=ListItemAllFields/Id gt {last}&$select=ListItemAllFields/Id&$expand=ListItemAllFields&$orderBy=ListItemAllFields/Id asc&$top={pageSize}";

            using var request = new HttpRequestMessage(HttpMethod.Get, endpoint);
            request.Headers.Add("Accept", "application/json;odata=nometadata");

            var response = await _client.SendAsync(request);
            response.EnsureSuccessStatusCode();

            var json = await response.Content.ReadAsStringAsync();
            using var doc = JsonDocument.Parse(json);

            var pageMax = last;
            var count = 0;
            if (doc.RootElement.TryGetProperty("value", out var folders))
            {
                foreach (var folder in folders.EnumerateArray())
                {
                    count++;
                    if (!folder.TryGetProperty("ListItemAllFields", out var d)) continue;
                    if (!d.TryGetProperty("Id", out var id)) continue;
                    var v = id.GetInt32();
                    if (v <= last) continue;
                    ids.Add(v);
                    if (v > pageMax) pageMax = v;
                }
            }

            // stop when the page is not full, or no progress was made
            if (count < pageSize || pageMax <= last) break;
            last = pageMax;
        }

        return ids;
    }

    /// <summary>
    /// Lists every item in a list with Status = Sent (the only records the migration accepts).
    /// Pages by ID so it is not limited to a single RowLimit page.
    /// </summary>
    public async Task<List<ReadyRecordItem>> GetSentRecordSummariesAsync(string listTitle)
    {
        var result = new List<ReadyRecordItem>();
        const int pageSize = 2000;
        var lastId = 0;

        while (true)
        {
            var viewXml = $@"
<View>
  <Query>
    <Where>
      <And>
        <Gt><FieldRef Name='ID' /><Value Type='Counter'>{lastId}</Value></Gt>
        <Eq><FieldRef Name='Status' /><Value Type='Text'>Sent</Value></Eq>
      </And>
    </Where>
    <OrderBy><FieldRef Name='ID' Ascending='True' /></OrderBy>
  </Query>
  <ViewFields>
    <FieldRef Name='ID' /><FieldRef Name='Title' /><FieldRef Name='Subject' />
    <FieldRef Name='Record_Type' /><FieldRef Name='Reference_Number' /><FieldRef Name='Created' />
  </ViewFields>
  <RowLimit>{pageSize}</RowLimit>
</View>";

            Console.WriteLine($"[ready] {listTitle}: fetching Sent items with ID > {lastId}...");
            using var doc = await InvokeRLDSAsync(listTitle, viewXml);
            if (!doc.RootElement.TryGetProperty("Row", out var rows))
            {
                Console.WriteLine($"[ready] {listTitle}: no 'Row' in response: {doc.RootElement.ToString()[..Math.Min(300, doc.RootElement.ToString().Length)]}");
                break;
            }

            var count = 0;
            var startLast = lastId;
            foreach (var r in rows.EnumerateArray())
            {
                count++;
                if (!int.TryParse(r.GetStringSafe("ID"), out var id)) continue;
                lastId = Math.Max(lastId, id);
                result.Add(new ReadyRecordItem
                {
                    Id = id,
                    Title = r.GetStringSafe("Title"),
                    Subject = r.GetStringSafe("Subject"),
                    RecordType = r.GetStringSafe("Record_Type"),
                    ReferenceNumber = r.GetStringSafe("Reference_Number"),
                    Created = r.GetStringSafe("Created"),
                    Source = listTitle
                });
            }

            Console.WriteLine($"[ready] {listTitle}: got {count} rows (total {result.Count}).");
            if (count < pageSize || lastId == startLast) break;
        }

        return result;
    }

    /// <summary>
    /// Record ids (the RecordID column) of the tasks on an Internal_Records_Associated_Task-style list whose record-type column
    /// (SharePoint:TaskRecordTypeField) equals one of <paramref name="types"/> exactly, e.g. "CC" and "ForYourRef".
    /// Maps each record id to the types it has. Pages by ID so it is not limited to a single RowLimit page.
    /// </summary>
    public async Task<SortedDictionary<int, SortedSet<string>>> GetRecordIdsByTaskTypeAsync(string listTitle, params string[] types)
    {
        if (string.IsNullOrEmpty(_taskRecordTypeField))
            throw new InvalidOperationException("SharePoint:TaskRecordTypeField is not configured.");
        if (types.Length == 0)
            throw new ArgumentException("At least one type is required.", nameof(types));

        string Eq(string t) =>
            $"<Eq><FieldRef Name='{_taskRecordTypeField}' /><Value Type='Text'>{System.Security.SecurityElement.Escape(t)}</Value></Eq>";
        // CAML <Or> takes exactly two children, so nest it for more than two types.
        string Any(string[] ts) => ts.Length == 1 ? Eq(ts[0]) : $"<Or>{Eq(ts[0])}{Any(ts[1..])}</Or>";
        var typeFilter = Any(types);

        var result = new SortedDictionary<int, SortedSet<string>>();
        const int pageSize = 2000;
        var lastId = 0;
        var tasksWithoutRecordId = 0;

        while (true)
        {
            var viewXml = $@"
<View>
  <Query>
    <Where>
      <And>
        <Gt><FieldRef Name='ID' /><Value Type='Counter'>{lastId}</Value></Gt>
        {typeFilter}
      </And>
    </Where>
    <OrderBy><FieldRef Name='ID' Ascending='True' /></OrderBy>
  </Query>
  <ViewFields>
    <FieldRef Name='ID' /><FieldRef Name='RecordID' /><FieldRef Name='{_taskRecordTypeField}' />
  </ViewFields>
  <RowLimit>{pageSize}</RowLimit>
</View>";

            Console.WriteLine($"[cc-fyr] {listTitle}: fetching tasks with ID > {lastId}...");
            using var doc = await InvokeRLDSAsync(listTitle, viewXml);
            if (!doc.RootElement.TryGetProperty("Row", out var rows))
            {
                // An error answer must not look like "no tasks found".
                var text = doc.RootElement.ToString();
                if (text.Contains("error", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException(
                        $"SharePoint could not list tasks of '{listTitle}': {text[..Math.Min(300, text.Length)]}");
                break;
            }

            var count = 0;
            var startLast = lastId;
            foreach (var r in rows.EnumerateArray())
            {
                count++;
                if (!int.TryParse(r.GetStringSafe("ID"), out var id)) continue;
                lastId = Math.Max(lastId, id);

                var recordId = ParseLooseInt(r, "RecordID");
                if (recordId is null or <= 0) { tasksWithoutRecordId++; continue; }

                // Store the type as requested (the filter matched it case-insensitively).
                var rawType = (r.GetStringSafe(_taskRecordTypeField) ?? "").Trim();
                var type = types.FirstOrDefault(t => t.Equals(rawType, StringComparison.OrdinalIgnoreCase)) ?? rawType;

                if (!result.TryGetValue(recordId.Value, out var set))
                    result[recordId.Value] = set = new SortedSet<string>(StringComparer.Ordinal);
                set.Add(type);
            }

            Console.WriteLine($"[cc-fyr] {listTitle}: got {count} tasks (records so far {result.Count}).");
            if (count < pageSize || lastId == startLast) break;
        }

        if (tasksWithoutRecordId > 0)
            Console.WriteLine($"[cc-fyr] {listTitle}: {tasksWithoutRecordId} task(s) have no RecordID and were left out.");
        return result;
    }

    // A numeric/lookup cell as RenderListDataAsStream returns it: 123, "1,234", "123.00" or [{ "lookupId": 123, ... }].
    private static int? ParseLooseInt(JsonElement row, string name)
    {
        if (!row.TryGetProperty(name, out var p)) return null;
        if (p.ValueKind == JsonValueKind.Array) p = p.EnumerateArray().FirstOrDefault();
        if (p.ValueKind == JsonValueKind.Object)
        {
            foreach (var key in new[] { "lookupId", "LookupId", "id" })
                if (p.TryGetProperty(key, out var inner)) { p = inner; break; }
        }

        var text = p.ValueKind switch
        {
            JsonValueKind.Number => p.ToString(),
            JsonValueKind.String => p.GetString(),
            _ => null
        };
        if (string.IsNullOrWhiteSpace(text)) return null;

        return decimal.TryParse(text.Replace(",", "").Trim(), System.Globalization.NumberStyles.Number,
                   System.Globalization.CultureInfo.InvariantCulture, out var d) && d == decimal.Truncate(d)
            ? (int)d
            : null;
    }

    /// <summary>
    /// Authenticates <paramref name="username"/> against SharePoint (NTLM) and returns the record ids (the RecordID column) of the tasks
    /// assigned to that user, directly or through a group they belong to, on <paramref name="listTitle"/>.
    /// <paramref name="types"/> filters the task record-type column (Record / CC / ForYourRef); null or empty = no filter.
    /// Follows ListData.NextHref until it is empty. Throws UnauthorizedAccessException when the credentials are rejected.
    /// </summary>
    public async Task<(int TaskCount, List<int> RecordIds)> GetRecordIdsAssignedToUserAsync(
        string username, string password, string? domain, string listTitle, IReadOnlyList<string>? types)
    {
        var (client, digest) = await OpenUserSessionAsync(username, password, domain);
        using var clientScope = client;

        // Tasks assigned to the user (or one of their groups), optionally of the given record types.
        var typeField = string.IsNullOrEmpty(_taskRecordTypeField) ? null : _taskRecordTypeField;
        var useTypes = typeField != null && types is { Count: > 0 };
        string Eq(string t) =>
            $"<Eq><FieldRef Name='{typeField}'/><Value Type='Text'>{System.Security.SecurityElement.Escape(t)}</Value></Eq>";
        string Any(IReadOnlyList<string> ts, int i = 0) => i == ts.Count - 1 ? Eq(ts[i]) : $"<Or>{Eq(ts[i])}{Any(ts, i + 1)}</Or>";

        const string assigned =
            "<Or><Eq><FieldRef Name='AssignedTo' LookupId='TRUE' /><Value Type='Integer'><UserID/></Value></Eq>" +
            "<Membership Type='CurrentUserGroups'><FieldRef Name='AssignedTo' /></Membership></Or>";
        var where = useTypes ? $"<And>{assigned}{Any(types!)}</And>" : assigned;
        var viewXml =
            $"<View><Query><OrderBy><FieldRef Name='ID' Ascending='FALSE'/></OrderBy><Where>{where}</Where></Query>" +
            "<RowLimit Paged=\"TRUE\">5000</RowLimit>" +
            "<ViewFields><FieldRef Name='Id' /><FieldRef Name='RecordID' /></ViewFields></View>";

        var taskCount = 0;
        var noRecordId = 0;
        var ids = new SortedSet<int>();
        await ReadListRowsAsync(client, digest, listTitle, viewXml, r =>
        {
            taskCount++;
            var recordId = ParseLooseInt(r, "RecordID");
            if (recordId is null or <= 0) { noRecordId++; return; }
            ids.Add(recordId.Value);
        });

        if (noRecordId > 0)
            Console.WriteLine($"[by-user] {listTitle}: {noRecordId} task(s) have no RecordID and were left out.");
        return (taskCount, ids.ToList());
    }

    /// <summary>
    /// Authenticates <paramref name="username"/> against SharePoint (NTLM) and returns the ids of the items of <paramref name="listTitle"/>
    /// (User_Records) that the user created (Author) and that are not deleted, with Record_Type = Outgoing: the letters the user sent.
    /// Only Sent items can be migrated, so the others are counted in NotSent and left out of RecordIds.
    /// Throws UnauthorizedAccessException when the credentials are rejected.
    /// </summary>
    public async Task<(int ItemCount, int OutgoingCount, int NotSent, List<int> RecordIds)> GetOutgoingRecordIdsCreatedByUserAsync(
        string username, string password, string? domain, string listTitle)
    {
        var (client, digest) = await OpenUserSessionAsync(username, password, domain);
        using var clientScope = client;

        // The same query the SharePoint list view sends for "my records": created by the current user, not deleted.
        // Record_Type and Status are read from the rows (a choice column; no guess about how CAML compares it).
        const string viewXml =
            "<View><Query><OrderBy><FieldRef Name='ID' Ascending='FALSE'/></OrderBy><Where><And>" +
            "<Eq><FieldRef Name='Author' LookupId='TRUE' /><Value Type='Integer'><UserID/></Value></Eq>" +
            "<Eq><FieldRef Name='Is_Deleted'/><Value Type='Boolean'>0</Value></Eq>" +
            "</And></Where></Query><RowLimit Paged=\"TRUE\">1000</RowLimit>" +
            "<ViewFields><FieldRef Name='Id' /><FieldRef Name='Record_Type' /><FieldRef Name='Status' /></ViewFields></View>";

        var itemCount = 0;
        var outgoing = 0;
        var notSent = 0;
        var ids = new SortedSet<int>();
        await ReadListRowsAsync(client, digest, listTitle, viewXml, r =>
        {
            itemCount++;
            if (!string.Equals((r.GetStringSafe("Record_Type") ?? "").Trim(), "Outgoing", StringComparison.OrdinalIgnoreCase)) return;
            var id = ParseLooseInt(r, "ID");
            if (id is null or <= 0) return;
            outgoing++;
            if (!string.Equals((r.GetStringSafe("Status") ?? "").Trim(), "Sent", StringComparison.OrdinalIgnoreCase)) { notSent++; return; }
            ids.Add(id.Value);
        });

        Console.WriteLine($"[by-user] {listTitle}: {itemCount} item(s) created by the user, {outgoing} Outgoing, {notSent} of them not Sent.");
        return (itemCount, outgoing, notSent, ids.ToList());
    }

    /// <summary>
    /// A client that carries the user's own credentials, and a form digest for POSTs. The caller disposes the client.
    /// Throws UnauthorizedAccessException when SharePoint rejects the credentials.
    /// </summary>
    private async Task<(HttpClient Client, string Digest)> OpenUserSessionAsync(string username, string password, string? domain)
    {
        // "DOMAIN\\user" or "user@domain" in the username wins over the separate domain field.
        var user = username.Trim();
        var dom = string.IsNullOrWhiteSpace(domain) ? _defaultDomain : domain.Trim();
        if (user.Contains('\\')) { var parts = user.Split('\\', 2); dom = parts[0]; user = parts[1]; }
        // A UPN (user@domain) is sent as the user name with no separate domain; adding one makes NTLM fail.
        else if (user.Contains('@')) dom = null;

        var handler = new HttpClientHandler { Credentials = new NetworkCredential(user, password, dom) };
        if (!_rejectUnauthorized)
            handler.ServerCertificateCustomValidationCallback = HttpClientHandler.DangerousAcceptAnyServerCertificateValidator;
        var client = new HttpClient(handler) { Timeout = TimeSpan.FromMinutes(10) };
        try
        {
            // 1) Authenticate: only the user's own credentials can read their identity.
            using (var me = new HttpRequestMessage(HttpMethod.Get, $"{_siteUrl}/_api/web/currentuser"))
            {
                me.Headers.Add("Accept", "application/json;odata=nometadata");
                using var meResp = await client.SendAsync(me);
                if (meResp.StatusCode == HttpStatusCode.Unauthorized)
                    throw new UnauthorizedAccessException(
                        $"SharePoint rejected the username or password (401) for user '{user}', domain '{dom}'. " +
                        $"Challenge: {string.Join(", ", meResp.Headers.WwwAuthenticate.Select(h => h.Scheme))}. " +
                        "Try DOMAIN\\user, or user@upn with an empty domain.");
                meResp.EnsureSuccessStatusCode();
            }

            // 2) Digest for the POSTs.
            using var ctx = new HttpRequestMessage(HttpMethod.Post, $"{_siteUrl}/_api/contextinfo");
            ctx.Headers.Add("Accept", "application/json;odata=verbose");
            using var ctxResp = await client.SendAsync(ctx);
            ctxResp.EnsureSuccessStatusCode();
            using var ctxDoc = JsonDocument.Parse(await ctxResp.Content.ReadAsStringAsync());
            var digest = ctxDoc.RootElement.GetProperty("d").GetProperty("GetContextWebInformation")
                .GetProperty("FormDigestValue").GetString()!;
            return (client, digest);
        }
        catch
        {
            client.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Runs <paramref name="viewXml"/> on the list through RenderListDataAsStream and hands every row to <paramref name="onRow"/>,
    /// following ListData.NextHref until it is empty.
    /// </summary>
    private async Task ReadListRowsAsync(HttpClient client, string digest, string listTitle, string viewXml, Action<JsonElement> onRow)
    {
        var body = JsonSerializer.Serialize(new
        {
            parameters = new { RenderOptions = 7, ViewXml = viewXml }
        });

        var baseUrl = $"{_siteUrl}/_api/web/lists/getbytitle('{listTitle}')/RenderListDataAsStream";
        var nextHref = "";
        var rowCount = 0;
        var seenHrefs = new HashSet<string>();

        do
        {
            using var req = new HttpRequestMessage(HttpMethod.Post, baseUrl + nextHref);
            req.Headers.Add("Accept", "application/json;odata=verbose");
            req.Headers.Add("X-RequestDigest", digest);
            req.Content = new StringContent(body, Encoding.UTF8, "application/json");
            using var resp = await client.SendAsync(req);
            var text = await resp.Content.ReadAsStringAsync();
            if (!resp.IsSuccessStatusCode)
                throw new InvalidOperationException(
                    $"SharePoint could not list items of '{listTitle}' ({(int)resp.StatusCode}): {text[..Math.Min(300, text.Length)]}");

            using var doc = JsonDocument.Parse(text);
            var root = doc.RootElement;
            if (!root.TryGetProperty("ListData", out var listData) && root.TryGetProperty("d", out var d))
                d.TryGetProperty("ListData", out listData);
            if (listData.ValueKind != JsonValueKind.Object || !listData.TryGetProperty("Row", out var rows))
                throw new InvalidOperationException($"Unexpected answer listing items of '{listTitle}': {text[..Math.Min(300, text.Length)]}");

            foreach (var r in rows.EnumerateArray())
            {
                rowCount++;
                onRow(r);
            }

            nextHref = listData.TryGetProperty("NextHref", out var nh) && nh.ValueKind == JsonValueKind.String ? nh.GetString() ?? "" : "";
            Console.WriteLine($"[by-user] {listTitle}: {rowCount} item(s) so far{(nextHref.Length > 0 ? ", next page..." : ".")}");
            // Guard against a server that keeps answering with the same link.
            if (nextHref.Length > 0 && !seenHrefs.Add(nextHref)) break;
        } while (nextHref.Length > 0);
    }

    /// <summary>Summaries of every folder under Records/Incoming, fetched in one call.</summary>
    public async Task<List<ReadyRecordItem>> GetIncomingFolderSummariesAsync(
        string libraryName = "Records", string incomingFolderName = "Incoming")
    {
        var result = new List<ReadyRecordItem>();
        const int pageSize = 5000;
        var lastId = 0;

        while (true)
        {
            var endpoint =
                $"{_siteUrl}/_api/web/GetFolderByServerRelativeUrl('{libraryName}/{incomingFolderName}')/Folders" +
                $"?$filter=ListItemAllFields/Id gt {lastId}" +
                "&$select=Name,ListItemAllFields/Id,ListItemAllFields/Subject,ListItemAllFields/Reference_Number,ListItemAllFields/Created" +
                $"&$expand=ListItemAllFields&$orderby=ListItemAllFields/Id asc&$top={pageSize}";

            Console.WriteLine($"[ready] {libraryName}/{incomingFolderName}: fetching folders with ID > {lastId}...");
            using var request = new HttpRequestMessage(HttpMethod.Get, endpoint);
            request.Headers.Add("Accept", "application/json;odata=nometadata");
            var response = await _client.SendAsync(request);
            response.EnsureSuccessStatusCode();

            using var doc = JsonDocument.Parse(await response.Content.ReadAsStringAsync());
            if (!doc.RootElement.TryGetProperty("value", out var folders)) break;

            var count = 0;
            var startLast = lastId;
            foreach (var f in folders.EnumerateArray())
            {
                count++;
                if (!f.TryGetProperty("ListItemAllFields", out var d) || !d.TryGetProperty("Id", out var idEl)) continue;
                var id = idEl.GetInt32();
                lastId = Math.Max(lastId, id);
                result.Add(new ReadyRecordItem
                {
                    Id = id,
                    Title = f.GetStringSafe("Name"),
                    Subject = d.GetStringSafe("Subject"),
                    ReferenceNumber = d.GetStringSafe("Reference_Number"),
                    Created = d.GetStringSafe("Created"),
                    RecordType = "Incoming",
                    Source = $"{libraryName}/{incomingFolderName}"
                });
            }

            Console.WriteLine($"[ready] {libraryName}/{incomingFolderName}: got {count} folders (total {result.Count}).");
            if (count < pageSize || lastId == startLast) break;
        }

        return result;
    }

    public async Task<SharePointFolder?> GetIncomingFolderByIdAsync(string libraryName, int itemId, List<UserMapping> userMappings = null)
    {
        var endpoint =
            $"{_siteUrl}/_api/web/lists/getbytitle('{libraryName}')/items({itemId})" +
            "?$select=Id,RecordId,Reference_Number,RecordFileName,Sending_Department,FileRef,FileLeafRef," +
            "Sending_Organization_Name,Recipient_Organization_Name,Delivery_Personnel_Name," +
            "Status,Subject,Created,Modified,GregorianDate,Date_Of_Dispatch,RecordType,Author/Id,Author/Title,Author/Name&" +
            "$expand=Author";

        using var request = new HttpRequestMessage(HttpMethod.Get, endpoint);
        request.Headers.Add("Accept", "application/json;odata=nometadata");

        var response = await _client.SendAsync(request);

        // SharePoint list item IDs are not contiguous. Deleted items leave gaps,
        // so a range migration must treat 404 as "item not found" rather than
        // aborting the entire range.
        if (response.StatusCode == HttpStatusCode.NotFound)
            return null;

        response.EnsureSuccessStatusCode();

        var json = await response.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(json);

        var d = doc.RootElement;

        if (d.ValueKind == JsonValueKind.Undefined || d.ValueKind == JsonValueKind.Null)
            return null;
        var newFolder = new SharePointFolder
        {
            ID = d.TryGetProperty("Id", out var id) ? id.GetInt32() : 0,
            Subject = d.TryGetProperty("Subject", out var subj) ? GetStringSafe(subj) : null,
            FileRef = d.TryGetProperty("FileRef", out var fr) ? GetStringSafe(fr) : null,
            FileLeafRef = d.TryGetProperty("FileLeafRef", out var flr) ? GetStringSafe(flr) : null,
            Sending_Organization_Name = d.TryGetProperty("Sending_Organization_Name", out var son) ? GetStringSafe(son) : null,
            RecordFileName = d.TryGetProperty("RecordFileName", out var rfn) ? GetStringSafe(rfn) : null,
            Incoming_Record_Date = d.TryGetProperty("Created", out var cr) ? GetStringSafe(cr) : null,
            Reference_Number = d.TryGetProperty("Reference_Number", out var rn) ? GetStringSafe(rn) : null,
            Delivery_Personnel_Name = d.TryGetProperty("Delivery_Personnel_Name", out var dpn) ? GetStringSafe(dpn) : null,
            RecordNumber = d.TryGetProperty("RecordId", out var recn) ? GetStringSafe(recn) : null,
            Author = d.GetUserFieldSafe("Author", userMappings)
        };
        TrackUser(newFolder.Author);
        return newFolder;

    }


    public async Task<List<(string FileName, byte[] Bytes, string ContentType)>>
    GetFilesInFolderAsync(string folderServerRelativeUrl)
    {
        var filesResult = new List<(string FileName, byte[] Bytes, string ContentType)>();

        // 1) Get all files metadata under the given folder
        var endpoint = $"{_siteUrl}/_api/web/GetFolderByServerRelativeUrl('{folderServerRelativeUrl}')/Files";

        using var request = new HttpRequestMessage(HttpMethod.Get, endpoint);
        request.Headers.Add("Accept", "application/json;odata=nometadata");

        var response = await _client.SendAsync(request);
        response.EnsureSuccessStatusCode();

        var json = await response.Content.ReadAsStringAsync();
        using var doc = JsonDocument.Parse(json);

        if (doc.RootElement.TryGetProperty("value", out var files))
        {
            foreach (var file in files.EnumerateArray())
            {
                var name = file.GetProperty("Name").GetString();
                var serverRelativeUrl = file.GetProperty("ServerRelativeUrl").GetString();
               

                if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(serverRelativeUrl))
                    continue;

                // 2) Download the file bytes
                var fileEndpoint = $"{_siteUrl}/_api/web/GetFileByServerRelativeUrl('{serverRelativeUrl}')/$value";

                using var fileRequest = new HttpRequestMessage(HttpMethod.Get, fileEndpoint);
                var fileResponse = await _client.SendAsync(fileRequest);
                fileResponse.EnsureSuccessStatusCode();
                var contentType = fileResponse.Content.Headers.ContentType?.MediaType ?? "application/octet-stream";
                var fileBytes = await fileResponse.Content.ReadAsByteArrayAsync();

                filesResult.Add((name, fileBytes, contentType ?? "application/octet-stream"));
            }
        }

        return filesResult;
    }

    /// <summary>
    /// Lists the files directly under a document library's root (name, server-relative url, size) without downloading them.
    /// </summary>
    public async Task<List<(string Name, string ServerRelativeUrl, long Size, DateTime? Created)>> ListLibraryFilesAsync(string libraryTitle)
    {
        var result = new List<(string, string, long, DateTime?)>();
        var next = $"{_siteUrl.TrimEnd('/')}/_api/web/lists/getbytitle('{libraryTitle.Replace("'", "''")}')/RootFolder/Files" +
                   "?$select=Name,ServerRelativeUrl,Length,TimeCreated&$top=500";

        while (!string.IsNullOrEmpty(next))
        {
            using var req = new HttpRequestMessage(HttpMethod.Get, next);
            req.Headers.Add("Accept", "application/json;odata=nometadata");
            using var res = await _client.SendAsync(req);
            res.EnsureSuccessStatusCode();

            using var doc = JsonDocument.Parse(await res.Content.ReadAsStringAsync());
            foreach (var f in doc.RootElement.GetProperty("value").EnumerateArray())
            {
                var name = f.GetStringSafe("Name");
                var url = f.GetStringSafe("ServerRelativeUrl");
                if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(url)) continue;
                long size = 0;
                if (f.TryGetProperty("Length", out var len))
                    _ = len.ValueKind == JsonValueKind.String ? long.TryParse(len.GetString(), out size) : len.TryGetInt64(out size);
                DateTime? created = f.TryGetProperty("TimeCreated", out var tc) && tc.ValueKind == JsonValueKind.String &&
                                    DateTime.TryParse(tc.GetString(), null, System.Globalization.DateTimeStyles.AdjustToUniversal | System.Globalization.DateTimeStyles.AssumeUniversal, out var dt) ? dt : null;
                result.Add((name, url, size, created));
            }

            next = doc.RootElement.TryGetProperty("odata.nextLink", out var nl) ? nl.GetString() : null;
        }

        return result;
    }

    /// <summary>Downloads one file by its server-relative url.</summary>
    public async Task<byte[]> DownloadFileAsync(string serverRelativeUrl)
    {
        var escaped = serverRelativeUrl.Replace("%", "%25").Replace("#", "%23").Replace("'", "''");
        using var req = new HttpRequestMessage(HttpMethod.Get,
            $"{_siteUrl.TrimEnd('/')}/_api/web/GetFileByServerRelativeUrl('{escaped}')/$value");
        using var res = await _client.SendAsync(req);
        res.EnsureSuccessStatusCode();
        return await res.Content.ReadAsByteArrayAsync();
    }

    private static string GetStringSafe(JsonElement element)
    {
        return element.ValueKind switch
        {
            JsonValueKind.String => element.GetString(),
            JsonValueKind.Number => element.TryGetInt64(out var num) ? num.ToString() : element.ToString(),
            JsonValueKind.Null => null,
            _ => element.ToString()
        };
    }


}

public static class JsonExtensions
{
    public static string? GetStringSafe(this JsonElement element, string propertyName)
    {
        if (!element.TryGetProperty(propertyName, out var prop))
            return null;

        return prop.ValueKind switch
        {
            JsonValueKind.String => prop.GetString(),
            JsonValueKind.Number => prop.ToString(),
            JsonValueKind.True or JsonValueKind.False => prop.GetBoolean().ToString(),
            JsonValueKind.Object => prop.ToString(),
            JsonValueKind.Array => string.Join(";", prop.EnumerateArray().Select(x => x.GetString())),
            _ => null
        };
    }

    public static DateTime? GetDateSafe(this JsonElement element, string propertyName)
    {
        if (!element.TryGetProperty(propertyName, out var prop)) return null;
        if (prop.ValueKind != JsonValueKind.String) return null;

        return DateTime.TryParse(prop.GetString(), out var dt) ? dt : null;
    }

    public static int GetIntSafe(this JsonElement element, string propertyName)
    {
        if (!element.TryGetProperty(propertyName, out var prop)) return 0;
        if (prop.ValueKind == JsonValueKind.String && int.TryParse(prop.GetString(), out var val)) return val;
        if (prop.ValueKind == JsonValueKind.Number && prop.TryGetInt32(out var num)) return num;
        return 0;
    }

    public static string GetUserFieldSafe(this JsonElement element, string propertyName, List<UserMapping> userMappings = null)
    {
        if (!element.TryGetProperty(propertyName, out var prop))
            return "*";

        // Multi-value person fields come back as { "results": [ {user}, ... ] } under odata=verbose
        if (prop.ValueKind == JsonValueKind.Object &&
            prop.TryGetProperty("results", out var results) &&
            results.ValueKind == JsonValueKind.Array)
        {
            prop = results;
        }

        if (prop.ValueKind == JsonValueKind.Object)
            return ResolveUserOrGroup(prop, userMappings);

        if (prop.ValueKind == JsonValueKind.Array)
        {
            var users = prop.EnumerateArray()
                            .Select(item => ResolveUserOrGroup(item, userMappings))
                            .Where(u => !string.IsNullOrWhiteSpace(u));
            return string.Join(",", users);
        }

        if (prop.ValueKind == JsonValueKind.String)
        {
            var userName = prop.GetString();

            // If we have user mappings, try to find a mapping for this username
            if (userMappings != null && !string.IsNullOrWhiteSpace(userName))
            {
                var mapping = userMappings.FirstOrDefault(m =>
                    m.PrevUserName.Equals(userName, StringComparison.OrdinalIgnoreCase));

                if (mapping != null)
                {
                    return mapping.CurrentUserName ?? "*";
                }
            }

            return userName ?? "*";
        }

        return "*";
    }
    private static string ResolveUserOrGroup(JsonElement element, List<UserMapping> userMappings = null )
    {
        if (element.ValueKind != JsonValueKind.Object) return "";

        string resolvedName = "";

        if (element.TryGetProperty("Name", out var name) && name.ValueKind == JsonValueKind.String)
        {
            var val = name.GetString() ?? "";
            if (val.Contains("\\"))
            {
                resolvedName = val.Split('\\').Last();
            }
            else if (element.TryGetProperty("Title", out var title1) && title1.ValueKind == JsonValueKind.String)
            {
                resolvedName = title1.GetString().Split('\\').Last() ?? "";
            }
        }
        else if (element.TryGetProperty("Title", out var title) && title.ValueKind == JsonValueKind.String)
        {
            resolvedName = title.GetString() ?? "";
        }

        // Apply user mapping if available and we have a resolved name
        if (!string.IsNullOrEmpty(resolvedName) && userMappings != null)
        {
            var mapping = userMappings.FirstOrDefault(m =>
                m.PrevUserName.Equals(resolvedName, StringComparison.OrdinalIgnoreCase));

            if (mapping != null)
            {
                return mapping.CurrentUserName;
            }
        }

        return resolvedName;
    }
    public static string[] ResolveUsersOrGroups(this JsonElement element, string propertyName, List<UserMapping> userMappings = null)
    {
        if (!element.TryGetProperty(propertyName, out var prop))
            return Array.Empty<string>();

        return prop.ValueKind switch
        {
            JsonValueKind.Array => prop.EnumerateArray()
                                       .SelectMany(u => ExtractUsersOrGroups(u, userMappings)) // flatten List<string>
                                       .Where(x => !string.IsNullOrWhiteSpace(x))
                                       .ToArray(),

            JsonValueKind.Object => ExtractUsersOrGroups(prop, userMappings)
                                       .Where(x => !string.IsNullOrWhiteSpace(x))
                                       .ToArray(),

            JsonValueKind.String => HandleStringUserOrGroup(prop.GetString(), userMappings),

            _ => Array.Empty<string>()
        };
    }

    private static string[] HandleStringUserOrGroup(string? str, List<UserMapping> userMappings = null)
    {
        if (string.IsNullOrWhiteSpace(str)) return Array.Empty<string>();

        // Sometimes SP serializes as JSON string
        if (str.TrimStart().StartsWith("{") || str.TrimStart().StartsWith("["))
        {
            try
            {
                using var doc = JsonDocument.Parse(str);
                // recursive on root
                return doc.RootElement.ResolveUsersOrGroups("", userMappings);
            }
            catch
            {
                return ApplyUserMapping(new[] { str }, userMappings);
            }
        }

        return ApplyUserMapping(new[] { str }, userMappings);
    }

    public static List<string> ExtractUsersOrGroups(JsonElement userElement, List<UserMapping> userMappings = null)
    {
        var users = new List<string>();

        if (userElement.ValueKind == JsonValueKind.Object)
        {
            // If SharePoint returned { "results": [ ... ] }
            if (userElement.TryGetProperty("results", out var results) && results.ValueKind == JsonValueKind.Array)
            {
                foreach (var u in results.EnumerateArray())
                {
                    var login = ExtractSingleUserOrGroup(u, userMappings);
                    if (!string.IsNullOrWhiteSpace(login))
                        users.Add(login);
                }
                return users;
            }

            // Otherwise assume it's a single object
            var single = ExtractSingleUserOrGroup(userElement, userMappings);
            if (!string.IsNullOrWhiteSpace(single))
                users.Add(single);
        }

        return users;
    }

    private static string ExtractSingleUserOrGroup(JsonElement user, List<UserMapping> userMappings = null)
    {
        if (user.ValueKind != JsonValueKind.Object) return "";

        string resolvedName = "";

        // Prefer Name (claims login or DOMAIN\username)
        if (user.TryGetProperty("Name", out var name) && name.ValueKind == JsonValueKind.String)
        {
            var val = name.GetString() ?? "";
            if (!string.IsNullOrWhiteSpace(val))
            {
                if (val.Contains("\\"))
                {
                    resolvedName = val.Split('\\').Last();
                }
                else
                {
                    // Fallback: Title (display name → check if it contains "\")
                    if (user.TryGetProperty("Title", out var t) && t.ValueKind == JsonValueKind.String)
                    {
                        var val2 = t.GetString() ?? "";
                        resolvedName = val2.Contains("\\") ? val2.Split('\\').Last() : val2;
                    }
                }
            }
        }

        // Fallback: LoginName (sometimes exists)
        if (string.IsNullOrEmpty(resolvedName) &&
            user.TryGetProperty("LoginName", out var login) && login.ValueKind == JsonValueKind.String)
        {
            var val = login.GetString() ?? "";
            resolvedName = val.Contains("\\") ? val.Split('\\').Last() : val;
        }

        // Fallback: Title (if not already used)
        if (string.IsNullOrEmpty(resolvedName) &&
            user.TryGetProperty("Title", out var title) && title.ValueKind == JsonValueKind.String)
        {
            resolvedName = title.GetString() ?? "";
        }

        // Apply user mapping if available
        return ApplyUserMapping(resolvedName, userMappings);
    }

    private static string ExtractUserOrGroup(JsonElement userElement, List<UserMapping> userMappings = null)
    {
        if (userElement.ValueKind != JsonValueKind.Object) return "";

        string resolvedName = "";

        if (userElement.TryGetProperty("Name", out var name) && name.ValueKind == JsonValueKind.String)
        {
            var val = name.GetString() ?? "";
            resolvedName = val.Contains("\\") ? val.Split('\\').Last() : val;
        }

        if (string.IsNullOrEmpty(resolvedName) &&
            userElement.TryGetProperty("LoginName", out var login) && login.ValueKind == JsonValueKind.String)
        {
            resolvedName = login.GetString() ?? "";
        }

        if (string.IsNullOrEmpty(resolvedName) &&
            userElement.TryGetProperty("Title", out var title) && title.ValueKind == JsonValueKind.String)
        {
            resolvedName = title.GetString() ?? "";
        }

        // Apply user mapping if available
        return ApplyUserMapping(resolvedName, userMappings);
    }

    // Helper method to apply user mapping to a single username
    private static string ApplyUserMapping(string username, List<UserMapping> userMappings = null)
    {
        if (string.IsNullOrWhiteSpace(username)) return username;

        // Apply user mapping if available
        if (userMappings != null)
        {
            var mapping = userMappings.FirstOrDefault(m =>
                m.PrevUserName.Equals(username, StringComparison.OrdinalIgnoreCase));

            if (mapping != null)
            {
                return mapping.CurrentUserName;
            }
        }

        return username;
    }

    // Helper method to apply user mapping to an array of usernames
    private static string[] ApplyUserMapping(string[] usernames, List<UserMapping> userMappings = null)
    {
        if (usernames == null || usernames.Length == 0) return usernames;
        if (userMappings == null) return usernames;

        var result = new string[usernames.Length];
        for (int i = 0; i < usernames.Length; i++)
        {
            result[i] = ApplyUserMapping(usernames[i], userMappings);
        }
        return result;
    }
}
