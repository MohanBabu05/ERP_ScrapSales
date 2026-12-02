using System;
using System.Text.RegularExpressions;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using CrystalReportService.Config;
using Serilog;

namespace CrystalReportService.Helpers
{
    /// <summary>
    /// Applies runtime database credentials to EVERY table in the main report AND
    /// every subreport, overriding whatever stale logon the .rpt was saved with.
    /// This is what stops the login popup and makes any report point at the target DB.
    /// Generic — no report-specific knowledge.
    /// </summary>
    public static class CrystalLogonApplier
    {
        private static readonly ILogger _log = Log.ForContext(typeof(CrystalLogonApplier));

        // "Proc(SP_Name;1)" -- the OLE DB (ADO) driver's saved form for a stored-procedure table.
        private static readonly Regex ProcLocation = new Regex(@"^Proc\((.+)\)$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        public static void Apply(ReportDocument report, DatabaseOptions db, string overrideDatabase)
        {
            var databaseName = string.IsNullOrWhiteSpace(overrideDatabase) ? db.Database : overrideDatabase.Trim();

            // Main report tables.
            ApplyToTables(report.Database.Tables, db, databaseName, "main report");

            // Every subreport -- same treatment as the legacy clsCrystal.CrystalPrint.
            foreach (ReportDocument sub in report.Subreports)
                ApplyToTables(sub.Database.Tables, db, databaseName, "subreport " + sub.Name);
        }

        /// <summary>
        /// Re-points one table's EXISTING connection at the target server/database.
        ///
        /// Edited in place rather than replaced with a new ConnectionInfo (the approach until
        /// 25-Sep-2026). A new object carries only what is set on it, so it loses the nested
        /// QE_LogonProperties bag -- where OLE DB (ADO) tables keep Data Source / Initial
        /// Catalog. For main-report tables that went unnoticed; for SUBREPORT tables it made the
        /// Location rewrite below fail, the subreport kept its saved catalog, and export died with
        /// "Failed to load database information". Confirmed on PO List Datewise (subreport
        /// DWAbs.rpt) for Sivadharshini -- it only ever worked on JAT, the catalog it was saved
        /// against -- and on the legacy GMS Trip Sheet / Vehiclewise Mileage subreports.
        /// Editing the existing connection is also what the legacy class did (SetLogOnInfo on
        /// each table).
        ///
        /// The top-level ADO keys (Data Source / Initial Catalog / Provider ...) are still set:
        /// two reports (Purchase Analysis Supplier Wise, Comparative Quotation Statement Supplier
        /// Wise) read them there -- found 31-Jul-2026, "Database logon failed" without them.
        ///
        /// ConnectionInfo.Attributes is a DbConnectionAttributes with no indexer; its key/value
        /// bag is .Collection (a NameValuePairs2), written with .Set(key, value).
        /// </summary>
        private static void Retarget(ConnectionInfo connectionInfo, DatabaseOptions db, string databaseName)
        {
            connectionInfo.ServerName = db.Server;
            connectionInfo.DatabaseName = databaseName;
            connectionInfo.IntegratedSecurity = db.IntegratedSecurity;
            if (!db.IntegratedSecurity)
            {
                connectionInfo.UserID = db.User;
                connectionInfo.Password = db.Password;
            }

            var collection = connectionInfo.Attributes.Collection;
            collection.Set("Server", db.Server);
            collection.Set("Database", databaseName);
            collection.Set("Data Source", db.Server);
            collection.Set("Initial Catalog", databaseName);
            collection.Set("Provider", "SQLOLEDB");
            collection.Set("Use DSN Properties", false);
            collection.Set("Integrated Security", db.IntegratedSecurity);
            collection.Set("Trusted_Connection", db.IntegratedSecurity ? "True" : "False");
            collection.Set("QE_DatabaseName", databaseName);
            collection.Set("QE_ServerDescription", db.Server);

            // OLE DB (ADO) tables: the connection Crystal actually opens comes from here.
            foreach (NameValuePair2 pair in collection)
            {
                if (!string.Equals(pair.Name as string, "QE_LogonProperties", StringComparison.OrdinalIgnoreCase))
                    continue;
                var logon = pair.Value as DbConnectionAttributes;
                if (logon == null)
                    continue;
                logon.Collection.Set("Data Source", db.Server);
                logon.Collection.Set("Initial Catalog", databaseName);
                logon.Collection.Set("Integrated Security", db.IntegratedSecurity);
            }
        }

        private static void ApplyToTables(Tables tables, DatabaseOptions db, string databaseName, string scopeLabel)
        {
            foreach (Table table in tables)
            {
                var logonInfo = table.LogOnInfo;
                Retarget(logonInfo.ConnectionInfo, db, databaseName);
                table.ApplyLogOnInfo(logonInfo);

                // Re-point the table/SP location at the target catalog. A report saved
                // with a three-part name (e.g. JAT.dbo.KSP_...) can otherwise bind to the
                // saved catalog even after ApplyLogOnInfo — rewriting the qualifier here
                // keeps a report portable across databases (JAT / SKS / client DBs).
                //
                // Not every report stores a plain or three-part name. Some are saved with
                // a driver-specific form such as "Proc(SP_Name;1)" (seen on reports saved
                // by the Crystal designer against the OLE DB (ADO) driver). Prefixing a
                // catalog onto that yields an invalid identifier and Crystal throws
                // "The table '...' could not be found", which surfaced as a 502
                // DB_LOGIN_FAILED. ApplyLogOnInfo above has already pointed the table at
                // the right database, so the rewrite is an optimisation, not a
                // requirement — skip it when the saved form clearly isn't a bare/qualified
                // name, and never let a rewrite failure abort an otherwise valid render.
                //
                // CORRECTION (30-Aug-2026): a bare semicolon-suffixed form ("SP_Name;1", no
                // wrapping parens) was briefly ALSO added to this skip condition, on the
                // theory that it was another ADO-style reference needing the same treatment.
                // That was wrong and reverted. Confirmed live: a main-report table saved
                // exactly that way ("pobudget.rpt" -> "SP_R_BudgetUtilizarion;1") rewrites
                // and queries fine when the rewrite is attempted -- skipping it instead
                // broke VerifyDatabase()/export for every report with this shape (Purchase
                // Budget, RFQ List, PO Plain Format, Pending PO List Datewise all regressed
                // to 500s). The one subreport that genuinely can't take this rewrite
                // ("Purchase Order List/datewise.rpt" -> "DWAbs.rpt" -> "KSP_POLIST_DATEWISE;1")
                // is already handled correctly by the try/catch below on its own -- the
                // rewrite attempt throws, gets caught and logged as a warning (not swallowed,
                // per the earlier fix), and export then hits the same pre-existing,
                // already-documented transient "Failed to load database information" COM
                // class this file's retry loop exists for -- no special-case skip needed.
                var location = table.Location;

                // "Proc(SP_Name;1)" (OLE DB/ADO driver): UNWRAP it and rewrite the inner
                // name, "db.dbo.SP_Name;1" -- the same thing the legacy clsCrystal.CrystalPrint
                // does (Location = GSTRDBNAME & ".dbo." & Name for every non-Command table).
                // The paren-guard below used to skip these entirely, relying on LogOnInfo
                // alone; that only works while the server the .rpt was saved against is
                // reachable. A report saved against another server (the legacy GMS
                // designers: hercules\sql2016, kalsofte\sql) then fails "Log on failed" /
                // "The parameter is incorrect" -- confirmed 25-Sep-2026 on 11 GMS reports.
                // What broke on 31-Jul was prefixing a catalog onto the WRAPPED form
                // ("db.dbo.Proc(SP;1)" is not a valid identifier); the unwrapped form is
                // what the Crystal designer itself saves, and renders (verified on the same
                // 11 reports). A rewrite failure still falls through to the try/catch below.
                var procMatch = ProcLocation.Match(location);
                if (procMatch.Success)
                    location = procMatch.Groups[1].Value;
                else if (location.IndexOf('(') >= 0)
                {
                    // Any other parenthesised form: unknown shape -- leave it to LogOnInfo.
                    _log.Debug(
                        "CrystalLogonApplier: skipped Location rewrite for table {Table} ({Scope}) -- unrecognised parenthesised location {Location}, targeting {Database} via LogOnInfo only.",
                        table.Name, scopeLabel, location, databaseName);
                    continue;
                }

                var lastDot = location.LastIndexOf('.');
                var bareName = lastDot >= 0 ? location.Substring(lastDot + 1) : location;
                var rewritten = string.IsNullOrWhiteSpace(databaseName)
                    ? bareName
                    : databaseName + ".dbo." + bareName;

                try
                {
                    table.Location = rewritten;
                }
                catch (Exception ex)
                {
                    // Previously silent: this table's Location rewrite failed, so it keeps
                    // querying whatever database the .rpt was saved against (e.g. a report
                    // saved as "JAT.dbo.PP_DIVMAS" would stay pinned to JAT even when a
                    // different company's request logs on elsewhere) -- the LogOnInfo/
                    // ConnectionInfo override above does NOT change this, since Location is
                    // a separate property. Logged as a warning (not swallowed) precisely
                    // because this is the suspected mechanism behind "wrong company name" /
                    // "empty table" reports on non-JAT companies (28-Aug-2026 investigation) --
                    // if this ever fires in production, it is very likely the root cause.
                    _log.Warning(ex,
                        "CrystalLogonApplier: Location rewrite FAILED for table {Table} ({Scope}) -- attempted {Rewritten}, kept original saved location {OriginalLocation}. This table will keep querying whichever database it was saved against, not {Database}.",
                        table.Name, scopeLabel, rewritten, location, databaseName);
                }
            }
        }
    }
}
