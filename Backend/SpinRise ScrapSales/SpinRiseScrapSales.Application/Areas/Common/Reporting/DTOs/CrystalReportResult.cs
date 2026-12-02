namespace SpinRiseScrapSales.Application.Areas.Common.Reporting.DTOs;

/// <summary>The rendered document returned by the CrystalReportService (same as Spinrise's).</summary>
public sealed class CrystalReportResult
{
    public byte[] Content { get; init; } = Array.Empty<byte>();

    public string ContentType { get; init; } = "application/pdf";

    public string FileName { get; init; } = "report.pdf";
}
