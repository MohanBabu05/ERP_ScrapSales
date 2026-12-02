using System;
using System.Configuration;
using System.Globalization;
using System.IO;
using System.Web.Hosting;

namespace CrystalReportService.Config
{
    /// <summary>
    /// The single place that touches ConfigurationManager. Reads the Web.config
    /// appSettings into a <see cref="CrystalServiceOptions"/> and validates the
    /// non-optional keys so misconfiguration fails fast at startup, not per-request.
    /// </summary>
    public static class ConfigurationLoader
    {
        public static CrystalServiceOptions Load()
        {
            var o = new CrystalServiceOptions
            {
                ReportsRoot = ResolveReportsRoot(),
                Db = new DatabaseOptions
                {
                    Server = Require("Crystal:Db:Server"),
                    Database = Optional("Crystal:Db:Database", string.Empty),
                    User = Optional("Crystal:Db:User", string.Empty),
                    Password = Optional("Crystal:Db:Password", string.Empty),
                    IntegratedSecurity = Bool("Crystal:Db:IntegratedSecurity", false),
                },
                MaxConcurrentReports = Int("Crystal:MaxConcurrentReports", 4),
                ConcurrencyAcquireTimeoutSeconds = Int("Crystal:ConcurrencyAcquireTimeoutSeconds", 30),
                RenderRetryCount = Int("Crystal:RenderRetryCount", 2),
                RenderRetryDelayMilliseconds = Int("Crystal:RenderRetryDelayMilliseconds", 500),
                LogFolder = Optional("Crystal:LogFolder", "Logs"),
                TempFolder = Optional("Crystal:TempFolder", "Temp"),
                DefaultExportFormat = Optional("Crystal:DefaultExportFormat", "Pdf"),
            };

            if (o.MaxConcurrentReports < 1)
                throw new ConfigurationErrorsException("Crystal:MaxConcurrentReports must be >= 1.");
            if (o.RenderRetryCount < 0)
                throw new ConfigurationErrorsException("Crystal:RenderRetryCount must be >= 0.");
            if (!o.Db.IntegratedSecurity && string.IsNullOrWhiteSpace(o.Db.User))
                throw new ConfigurationErrorsException(
                    "Crystal:Db:User is required unless Crystal:Db:IntegratedSecurity is true.");

            return o;
        }

        /// <summary>
        /// Resolves Crystal:ReportsRoot. A relative value (e.g. "Reports") is resolved against
        /// the application's physical folder — so the reports live INSIDE the service and deploy
        /// with it. An absolute value is used as-is (point it at a shared drive if you prefer).
        /// </summary>
        private static string ResolveReportsRoot()
        {
            var configured = Require("Crystal:ReportsRoot");
            if (Path.IsPathRooted(configured))
                return configured;

            var basePath = HostingEnvironment.ApplicationPhysicalPath ?? AppDomain.CurrentDomain.BaseDirectory;
            return Path.Combine(basePath, configured);
        }

        private static string Require(string key)
        {
            var v = ConfigurationManager.AppSettings[key];
            if (string.IsNullOrWhiteSpace(v))
                throw new ConfigurationErrorsException($"Required appSetting '{key}' is missing or empty.");
            return v.Trim();
        }

        private static string Optional(string key, string fallback)
        {
            var v = ConfigurationManager.AppSettings[key];
            return string.IsNullOrWhiteSpace(v) ? fallback : v.Trim();
        }

        private static int Int(string key, int fallback)
        {
            var v = ConfigurationManager.AppSettings[key];
            return int.TryParse(v, NumberStyles.Integer, CultureInfo.InvariantCulture, out var i) ? i : fallback;
        }

        private static bool Bool(string key, bool fallback)
        {
            var v = ConfigurationManager.AppSettings[key];
            return bool.TryParse(v, out var b) ? b : fallback;
        }
    }
}
