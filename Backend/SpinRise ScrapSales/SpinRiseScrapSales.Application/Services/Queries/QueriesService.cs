using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.Interfaces.Queries;
using SpinRiseScrapSales.Domain.Entities.Queries;
using SpinRiseScrapSales.Domain.Interfaces.Queries;

namespace SpinRiseScrapSales.Application.Services.Queries
{
    // Scrap Sales > Queries (Invoice Details, Sales Transaction). Read-only. The selection rules
    // (required filters, From not after To) are also in the KSP_SpinRiseScrapSales_Query_* procedures.
    public class QueriesService : IQueriesService
    {
        private readonly IQueriesRepository _repository;

        public QueriesService(IQueriesRepository repository)
        {
            _repository = repository;
        }

        public Task<IEnumerable<InvoiceQueryRow>> GetInvoicesAsync(string divCode, string? invType, string? fromInvNo,
            string? toInvNo, string? fromParty, string? toParty, DateTime? fromDate, DateTime? toDate) =>
            _repository.GetInvoicesAsync(divCode, Key(invType, "Invoice Type", 2), Key(fromInvNo, "From Invoice No", 8),
                Key(toInvNo, "To Invoice No", 8), Key(fromParty, "From Customer", 7), Key(toParty, "To Customer", 7),
                fromDate ?? throw new BusinessRuleException("Financial year is required."),
                toDate ?? throw new BusinessRuleException("Financial year is required."));

        public Task<IEnumerable<InvoiceQueryLine>> GetInvoiceLinesAsync(string divCode, string? invType, string? invNo) =>
            _repository.GetInvoiceLinesAsync(divCode, Key(invType, "Invoice Type", 2), Key(invNo, "Invoice No", 8));

        public Task<IEnumerable<SalesTransactionRow>> GetSalesTransactionsAsync(string divCode, DateTime? fromDate,
            DateTime? toDate, string? status) =>
            _repository.GetSalesTransactionsAsync(divCode, fromDate, toDate,
                string.IsNullOrWhiteSpace(status) ? "A" : status.Trim());

        // An over-long value would be cut to another invoice or customer inside the procedure.
        private static string Key(string? value, string label, int length)
        {
            var text = (value ?? string.Empty).Trim().ToUpperInvariant();
            if (text.Length == 0) throw new BusinessRuleException($"{label} is required.");
            if (text.Length > length) throw new BusinessRuleException($"Invalid {label}.");
            return text;
        }
    }
}
