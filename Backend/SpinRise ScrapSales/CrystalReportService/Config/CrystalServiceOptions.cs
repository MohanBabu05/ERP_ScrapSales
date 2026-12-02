namespace CrystalReportService.Config
{
    /// <summary>
    /// Strongly-typed view over the Web.config appSettings. Bound once at startup
    /// by <see cref="ConfigurationLoader"/> and registered as a singleton. No value
    /// is ever read from ConfigurationManager outside the loader — everything here.
    /// </summary>
    public sealed class CrystalServiceOptions
    {
        public string ReportsRoot { get; set; } = string.Empty;

        public DatabaseOptions Db { get; set; } = new DatabaseOptions();

        public int MaxConcurrentReports { get; set; } = 4;

        public int ConcurrencyAcquireTimeoutSeconds { get; set; } = 30;

        // Extra attempts (beyond the first) for the specific class of transient Crystal
        // COM failure documented on CrystalReportEngine.Render() — "Failed to load database
        // information" raised from inside ExportToStream despite Load/Logon having already
        // succeeded, self-resolving on a fresh ReportDocument moments later with no code or
        // data change in between (confirmed by repeated pass/fail/pass cycles for the same
        // .rpt in Logs\crystal-report-service-*.log, e.g. 16-Aug-2026 and 19-Aug-2026).
        public int RenderRetryCount { get; set; } = 2;

        public int RenderRetryDelayMilliseconds { get; set; } = 500;

        public string LogFolder { get; set; } = "Logs";

        public string TempFolder { get; set; } = "Temp";

        public string DefaultExportFormat { get; set; } = "Pdf";
    }

    public sealed class DatabaseOptions
    {
        public string Server { get; set; } = string.Empty;

        public string Database { get; set; } = string.Empty;

        public string User { get; set; } = string.Empty;

        public string Password { get; set; } = string.Empty;

        public bool IntegratedSecurity { get; set; }
    }
}
