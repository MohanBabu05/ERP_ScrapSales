namespace CrystalReportService.Services
{
    /// <summary>Resolves a request's relative ReportPath to a validated absolute .rpt path.</summary>
    public interface IReportLocator
    {
        /// <summary>
        /// Returns the absolute path to the report, guaranteeing it exists and lies
        /// inside the configured ReportsRoot. Throws CrystalRenderException otherwise.
        ///
        /// <paramref name="database"/> is the catalog this render targets. A report
        /// placed under "_db/&lt;database&gt;/" wins over the shared copy of the same
        /// relative path, which is what lets a report that CANNOT switch catalog at
        /// runtime still be served per database. Reports with no such override -- the
        /// overwhelming majority -- resolve exactly as before.
        /// </summary>
        string Resolve(string relativeReportPath, string database);
    }
}
