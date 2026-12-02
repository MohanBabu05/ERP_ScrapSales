using SpinRiseScrapSales.Application.Areas.Common.Reporting.DTOs;

namespace SpinRiseScrapSales.Application.Areas.Common.Reporting.Interfaces;

/// <summary>
/// Client over the .NET Framework CrystalReportService (Backend\SpinRise ScrapSales\CrystalReportService).
/// Lives in Application so controllers depend on the interface, not the HTTP implementation —
/// same as Spinrise's ICrystalReportClient.
/// </summary>
public interface ICrystalReportClient
{
    Task<CrystalReportResult> RenderAsync(CrystalReportRequest request, CancellationToken cancellationToken = default);
}
