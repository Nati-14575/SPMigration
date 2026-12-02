namespace SPMigration.Models
{
    // ---- Input: one AD user (same shape as UserDetails.json; unknown fields are ignored) ----
    public class UserAssetUserInput
    {
        public string? SamAccountName { get; set; }
        public string? DisplayName { get; set; }
        public string? Name { get; set; }
        public string? Description { get; set; }
        public string? UserPrincipalName { get; set; }
    }

    public static class UserAssetTypes
    {
        public const string Signature = "signature";
        public const string Teeter = "teeter";
    }

    /// <summary>A file of the Signature / Teeter library, with the user name taken out of its file name.</summary>
    public class UserAssetFile
    {
        public string Type { get; set; } = string.Empty;          // signature | teeter
        public string FileName { get; set; } = string.Empty;      // "Mr. Israel Solomon - English.png"
        public string ServerRelativeUrl { get; set; } = string.Empty;
        public long Size { get; set; }
        public string DisplayName { get; set; } = string.Empty;   // "Mr. Israel Solomon" (parsed from the file name)
        public string? Language { get; set; }                     // en | am (teeter only)
        public DateTime? Created { get; set; }
        /// <summary>"png" or "jpg" ("jpeg" is stored as "jpg").</summary>
        public string Extension { get; set; } = "png";
        public string ContentType => Extension == "png" ? "image/png" : "image/jpeg";
    }

    // ---- What is sent to the IAM migrate-signatures / migrate-stamps APIs (camelCase) ----
    public class UserAssetFileInfo
    {
        /// <summary>The full object key inside the bucket, folder included.</summary>
        public string FileName { get; set; } = string.Empty;
        public string ContentType { get; set; } = "image/png";
        public string? Originalname { get; set; }
        public long Size { get; set; }
    }

    public class UserAssetBody
    {
        public UserAssetFileInfo FileInfo { get; set; } = new();
        public DateTime? CreatedAt { get; set; }
        /// <summary>Stamps only: "en" or "am".</summary>
        public string? Locale { get; set; }
    }

    public class SignatureRow
    {
        public string Username { get; set; } = string.Empty;
        public UserAssetBody Signature { get; set; } = new();
    }

    public class StampRow
    {
        public string Username { get; set; } = string.Empty;
        /// <summary>Only for users who hold more than one position.</summary>
        public string? PositionId { get; set; }
        public UserAssetBody Stamp { get; set; } = new();
    }

    public class SignaturesRequest { public List<SignatureRow> Signatures { get; set; } = new(); }
    public class StampsRequest { public List<StampRow> Stamps { get; set; } = new(); }

    // ---- What the IAM APIs answer: a summary plus one result per row, in the order sent ----
    public class UserAssetApiResponse
    {
        public int Total { get; set; }
        public int Passed { get; set; }
        public int Skipped { get; set; }
        public int Failed { get; set; }
        public List<UserAssetApiRowResult> Results { get; set; } = new();
    }

    public class UserAssetApiRowResult
    {
        public int Index { get; set; }
        public string? Username { get; set; }
        public string? Status { get; set; }   // passed | skipped | failed
        public string? Reason { get; set; }
        public string? EmployeeId { get; set; }
        public string? EmployeePositionId { get; set; }
        public string? Id { get; set; }
    }

    // ---- Report ----
    public static class UserAssetStatus
    {
        public const string Uploaded = "Uploaded";
        public const string Skipped = "Skipped";
        public const string Failed = "Failed";
        public const string NoUser = "NoUser";
        public const string Ambiguous = "Ambiguous";
        public const string Unparsed = "Unparsed";
        public const string DryRun = "DryRun";
    }

    public class UserAssetItemResult
    {
        public string Type { get; set; } = string.Empty;
        public string File { get; set; } = string.Empty;
        public string? DisplayName { get; set; }
        public string? Username { get; set; }
        public string? Language { get; set; }
        public string Status { get; set; } = string.Empty;
        public string? ObjectKey { get; set; }
        /// <summary>The IAM API's reason for passed / skipped / failed rows, or what went wrong before it was called.</summary>
        public string? Error { get; set; }
        public string? EmployeeId { get; set; }
        public string? EmployeePositionId { get; set; }
        public DateTime Timestamp { get; set; } = DateTime.UtcNow;
    }

    /// <summary>One line of the run log (same idea as MigrationRunLog).</summary>
    public class UserAssetRunLog
    {
        public DateTime StartTime { get; set; }
        public DateTime EndTime { get; set; }
        public double DurationMinutes => (EndTime - StartTime).TotalMinutes;
        public string Type { get; set; } = string.Empty;
        public int FilesFound { get; set; }
        public int Uploaded { get; set; }
        public int Skipped { get; set; }
        public int Failed { get; set; }
        public int NoUser { get; set; }
        public int Ambiguous { get; set; }
        public int Unparsed { get; set; }
    }

    public class UserAssetReport
    {
        public bool DryRun { get; set; }
        public DateTime StartedAt { get; set; }
        public DateTime? FinishedAt { get; set; }
        public int FilesFound { get; set; }
        public int Uploaded { get; set; }
        public int Skipped { get; set; }
        public int Failed { get; set; }
        public int NoUser { get; set; }
        public int Ambiguous { get; set; }
        public int Unparsed { get; set; }
        /// <summary>Dry run only: the exact request(s) that a real run would send.</summary>
        public List<object>? Requests { get; set; }
        public List<UserAssetItemResult> Results { get; set; } = new();
    }
}
