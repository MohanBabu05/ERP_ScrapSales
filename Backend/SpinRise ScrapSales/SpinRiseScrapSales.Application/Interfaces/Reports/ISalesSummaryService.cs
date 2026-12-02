using SpinRiseScrapSales.Domain.Entities.Reports;

namespace SpinRiseScrapSales.Application.Interfaces.Reports
{
    public interface ISalesSummaryService
    {
        Task<IEnumerable<SalesSummaryRow>> GetAsync(string divCode, DateTime fromDate, DateTime toDate, string? groupBy, string? status);
    }
}
