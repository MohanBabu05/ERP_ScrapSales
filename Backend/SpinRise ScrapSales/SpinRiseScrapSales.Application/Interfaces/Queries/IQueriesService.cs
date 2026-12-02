using SpinRiseScrapSales.Domain.Entities.Queries;

namespace SpinRiseScrapSales.Application.Interfaces.Queries
{
    public interface IQueriesService
    {
        Task<IEnumerable<InvoiceQueryRow>> GetInvoicesAsync(string divCode, string? invType, string? fromInvNo, string? toInvNo,
            string? fromParty, string? toParty, DateTime? fromDate, DateTime? toDate);
        Task<IEnumerable<InvoiceQueryLine>> GetInvoiceLinesAsync(string divCode, string? invType, string? invNo);
        Task<IEnumerable<SalesTransactionRow>> GetSalesTransactionsAsync(string divCode, DateTime? fromDate, DateTime? toDate, string? status);
    }
}
