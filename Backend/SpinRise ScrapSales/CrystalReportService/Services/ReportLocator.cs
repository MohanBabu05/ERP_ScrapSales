using System;
using System.IO;
using System.Linq;
using CrystalReportService.Config;
using CrystalReportService.Services.Exceptions;

namespace CrystalReportService.Services
{
    /// <summary>
    /// Maps ReportPath -> absolute .rpt under ReportsRoot. This is the entire
    /// "report discovery" mechanism: any .rpt dropped anywhere under ReportsRoot
    /// is renderable with ZERO code change — the caller just names its relative path.
    /// A path-traversal guard prevents escaping the root.
    ///
    /// PER-DATABASE OVERRIDE ("_db/&lt;database&gt;/..."):
    /// Almost every report re-points to whichever catalog the caller asks for, because
    /// CrystalLogonApplier rewrites its saved logon at render time. A report whose data
    /// comes from a STORED PROCEDURE BOUND INSIDE A SUBREPORT cannot: Crystal captures
    /// that procedure's catalog-qualified identity in the subreport and the Engine API
    /// cannot rewrite it, so the report only ever renders against the catalog it was
    /// designed against. Verified 26-Aug-2026 in both directions on
    /// "Periodical/Purchase Order List/datewise.rpt": the JAT-bound original renders on
    /// JAT and fails on JatSpinDemo, and a JatSpinDemo-bound copy does the exact reverse.
    /// Of 49 reports only 3 contain subreports, and only these 2 put a stored procedure
    /// in one -- they are the only reports that need an override.
    ///
    /// So the catalog choice moves up one level: the CALLER still supplies the database
    /// dynamically (Spinrise passes it from the session's JWT), and this locator serves
    /// the copy built for that catalog when one exists. Layout:
    ///
    ///   Reports/_db/JatSpinDemo/Periodical/Purchase Order List/datewise.rpt   (override)
    ///   Reports/Periodical/Purchase Order List/datewise.rpt                   (shared/default)
    ///
    /// Anything without an override falls straight through to the shared copy, so the
    /// other 47 reports are completely unaffected.
    /// </summary>
    public sealed class ReportLocator : IReportLocator
    {
        /// <summary>Folder under ReportsRoot holding per-database report overrides.</summary>
        private const string OverrideFolder = "_db";

        private readonly string _root;

        public ReportLocator(CrystalServiceOptions options)
        {
            // Canonical, trailing-separator form so the StartsWith containment check is exact.
            _root = Path.GetFullPath(options.ReportsRoot)
                        .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                    + Path.DirectorySeparatorChar;
        }

        public string Resolve(string relativeReportPath, string database)
        {
            if (string.IsNullOrWhiteSpace(relativeReportPath))
                throw CrystalRenderException.InvalidReportPath(relativeReportPath ?? "(null)");

            // Normalise slashes; reject absolute/rooted input outright.
            var cleaned = relativeReportPath.Replace('/', Path.DirectorySeparatorChar).Trim();
            if (Path.IsPathRooted(cleaned))
                throw CrystalRenderException.InvalidReportPath(relativeReportPath);

            // 1) Per-database override, when the database name is safe to use as a folder.
            //    A database name arrives from a JWT claim, so it is never trusted as a path
            //    segment: anything outside [A-Za-z0-9_-] skips the override entirely rather
            //    than risking a traversal, and the containment check below still backstops it.
            if (IsSafeFolderName(database))
            {
                var overridePath = TryResolve(
                    Path.Combine(OverrideFolder, database, cleaned), relativeReportPath);
                if (overridePath != null)
                    return overridePath;
            }

            // 2) Shared copy — the path every report without an override takes.
            var sharedPath = TryResolve(cleaned, relativeReportPath);
            if (sharedPath != null)
                return sharedPath;

            throw CrystalRenderException.ReportNotFound(relativeReportPath);
        }

        /// <summary>
        /// Validates and returns the absolute path for a candidate under the root, or null
        /// when the file simply is not there. Anything malformed still throws — a bad path
        /// must not silently fall through to the next candidate and surface as "not found".
        /// </summary>
        private string TryResolve(string candidate, string originalRequestPath)
        {
            string full;
            try
            {
                full = Path.GetFullPath(Path.Combine(_root, candidate));
            }
            catch (Exception)
            {
                throw CrystalRenderException.InvalidReportPath(originalRequestPath);
            }

            // Containment: the resolved path must still be under the root.
            if (!full.StartsWith(_root, StringComparison.OrdinalIgnoreCase))
                throw CrystalRenderException.InvalidReportPath(originalRequestPath);

            if (!string.Equals(Path.GetExtension(full), ".rpt", StringComparison.OrdinalIgnoreCase))
                throw CrystalRenderException.InvalidReportPath(originalRequestPath);

            return File.Exists(full) ? full : null;
        }

        private static bool IsSafeFolderName(string name) =>
            !string.IsNullOrWhiteSpace(name) &&
            name.All(c => char.IsLetterOrDigit(c) || c == '_' || c == '-');
    }
}
