using SpinRiseScrapSales.Domain.Entities.Reports;

namespace SpinRiseScrapSales.Domain.Interfaces.Reports
{
    public interface ISalesSummaryRepository
    {
        /// <param name="groupBy">PARTY, SCRAP or TAX.</param>
        /// <param name="status">A all, N active, Y cancelled invoices.</param>
        Task<IEnumerable<SalesSummaryRow>> GetAsync(string divCode, DateTime fromDate, DateTime toDate, string groupBy, string status);
    }
}
