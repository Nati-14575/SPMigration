namespace SPMigration.Models
{
    /// <summary>Records found through the tasks assigned to one user.</summary>
    public class UserTaskScanResult
    {
        public string User { get; set; } = string.Empty;
        /// <summary>"Internal", "External" or "Outgoing".</summary>
        public string RunType { get; set; } = string.Empty;
        /// <summary>The task list that was read.</summary>
        public string Source { get; set; } = string.Empty;
        /// <summary>Record types asked for; empty when the list has no such column (External).</summary>
        public List<string> RecordTypes { get; set; } = new();
        /// <summary>Tasks read (Internal, External). For Outgoing: the records the user created.</summary>
        public int TaskCount { get; set; }
        /// <summary>Outgoing only: how many of the user's records are Outgoing (Sent or not).</summary>
        public int? OutgoingCount { get; set; }
        /// <summary>Outgoing only: Outgoing records that are not Sent (drafts and the like). They cannot be migrated and are left out of Ids.</summary>
        public int? NotSent { get; set; }
        /// <summary>Distinct record ids (User_Records ids for Internal and Outgoing, Incoming folder ids for External), ascending.</summary>
        public List<int> Ids { get; set; } = new();
    }
}
