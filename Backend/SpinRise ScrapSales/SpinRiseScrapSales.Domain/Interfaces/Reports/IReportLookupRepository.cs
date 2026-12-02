using SpinRiseScrapSales.Domain.Entities.Reports;

namespace SpinRiseScrapSales.Domain.Interfaces.Reports
{
    public interface IReportLookupRepository
    {
        Task<IEnumerable<ReportLookupItem>> GetInvoiceTypesAsync(string divCode, DateTime fromDate, DateTime toDate);
        Task<IEnumerable<ReportInvoiceItem>> GetInvoiceNumbersAsync(string divCode, string invType, DateTime fromDate, DateTime toDate);
        Task<IEnumerable<string>> GetPrintTypesAsync(string divCode);
        Task<IEnumerable<ReportLookupItem>> GetPartiesAsync(string divCode, DateTime fromDate, DateTime toDate);
        Task<IEnumerable<ReportLookupItem>> GetDepartmentsAsync(string divCode);
        Task<ReportDivisionHeader?> GetDivisionHeaderAsync(string divCode);
    }
}
