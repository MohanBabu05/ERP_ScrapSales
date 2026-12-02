using SpinRiseScrapSales.Application.DTOs.Reports;

namespace SpinRiseScrapSales.Application.Interfaces.Reports
{
    public interface IReportLookupService
    {
        Task<IEnumerable<ReportOptionDto>> GetInvoiceTypesAsync(string divCode, DateTime fromDate, DateTime toDate);
        Task<IEnumerable<ReportInvoiceDto>> GetInvoiceNumbersAsync(string divCode, string invType, DateTime fromDate, DateTime toDate);
        Task<IEnumerable<string>> GetPrintTypesAsync(string divCode);
        Task<IEnumerable<ReportOptionDto>> GetPartiesAsync(string divCode, DateTime fromDate, DateTime toDate);
        Task<IEnumerable<ReportOptionDto>> GetDepartmentsAsync(string divCode);
        Task<ReportDivisionHeaderDto> GetDivisionHeaderAsync(string divCode);
    }
}
