namespace SpinRiseScrapSales.Application.Areas.Common.Reporting.DTOs;

/// <summary>
/// Generic request to render any Crystal .rpt via the CrystalReportService.
/// Same shape as Spinrise's CrystalReportRequest (Spinrise.Application/Areas/PurchaseOrder/Reporting),
/// so every Scrap Sales print carries over unchanged at merge. Report-agnostic: the same
/// shape serves every report (Scrap Invoice, Outpass, Day Book, Stock Statement …).
/// </summary>
public sealed class CrystalReportRequest
{
    /// <summary>
    /// Path to the .rpt relative to the Crystal service's ReportsRoot,
    /// e.g. "ScrapSales/Setup/Scrapinvoice.rpt" (Reports\ScrapSales\&lt;menu folder&gt;\&lt;file&gt;.rpt).
    /// </summary>
    public string ReportPath { get; set; } = string.Empty;

    /// <summary>Crystal parameter name → value (scalar or array for multi-value). Optional params may be omitted.</summary>
    public Dictionary<string, object?> Parameters { get; set; } = new();

    /// <summary>
    /// Target database. Set server-side (standalone: the API's connection string; inside Spinrise:
    /// the caller's token) — a client-supplied value is ignored. See CrystalReportController.
    /// </summary>
    public string? Database { get; set; }

    /// <summary>Export format: "Pdf" (default), "Excel", "Word", "Csv".</summary>
    public string? ExportFormat { get; set; }

    /// <summary>
    /// Optional raw Crystal record-selection-formula override — only for a report with no
    /// parameters whose selection is a literal baked into the .rpt. Omitted leaves the report's
    /// own saved formula untouched.
    /// </summary>
    public string? RecordSelectionFormula { get; set; }

    /// <summary>
    /// Optional Crystal formula-field text overrides (formula name → formula text), applied after
    /// parameters are bound (the VB's CrystalReport1.Formulas(n) = "..."). Unknown names are ignored.
    /// </summary>
    public Dictionary<string, string>? Formulas { get; set; }
}
