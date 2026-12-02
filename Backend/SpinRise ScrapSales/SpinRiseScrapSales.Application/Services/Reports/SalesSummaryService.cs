using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.Interfaces.Reports;
using SpinRiseScrapSales.Domain.Entities.Reports;
using SpinRiseScrapSales.Domain.Interfaces.Reports;

namespace SpinRiseScrapSales.Application.Services.Reports
{
    // Scrap Sales > Reports > Sales Summary (Party-wise, Scrap Type-wise, Tax / HSN). The invoice
    // selection and the totals are the Sales Day Book's (KSP_SpinRiseScrapSales_Report_SalesSummary).
    public class SalesSummaryService : ISalesSummaryService
    {
        private readonly ISalesSummaryRepository _repository;

        public SalesSummaryService(ISalesSummaryRepository repository)
        {
            _repository = repository;
        }

        public Task<IEnumerable<SalesSummaryRow>> GetAsync(string divCode, DateTime fromDate, DateTime toDate, string? groupBy, string? status)
        {
            if (fromDate == default || toDate == default)
                throw new BusinessRuleException("From Date and To Date are required.");
            if (fromDate.Date > toDate.Date)
                throw new BusinessRuleException("From Date should not be greater than To Date.");

            var group = (groupBy ?? string.Empty).Trim().ToUpperInvariant();
            if (group is not ("PARTY" or "SCRAP" or "TAX"))
                throw new BusinessRuleException("Select the summary type.");

            var invoices = (status ?? "A").Trim().ToUpperInvariant();
            if (invoices is not ("A" or "N" or "Y"))
                throw new BusinessRuleException("Select the invoice status.");

            return _repository.GetAsync(divCode, fromDate, toDate, group, invoices);
        }
    }
}
