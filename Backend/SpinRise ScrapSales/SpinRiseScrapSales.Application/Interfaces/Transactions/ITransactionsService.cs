using SpinRiseScrapSales.Application.DTOs.Transactions;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Entities.Transactions;

namespace SpinRiseScrapSales.Application.Interfaces.Transactions
{
    public interface ITransactionsService
    {
        Task<InvoiceSetup> GetInvoiceSetupAsync(string divCode, DateTime? invDate);
        Task<IEnumerable<InvoiceDeliveryAddress>> GetDeliveryAddressesAsync(string? slCode);
        Task<string> GetNextInvoiceNoAsync(string divCode, string? invType, DateTime? invDate);
        Task<IEnumerable<InvoiceListRow>> GetInvoicesAsync(string divCode, DateTime? fromDate, DateTime? toDate);
        Task<InvoiceRecord> GetInvoiceAsync(string divCode, string invType, string invNo);
        Task<InvoiceCalculation> CalculateInvoiceAsync(InvoiceSaveRequest request, SetupContext ctx);
        Task<InvoiceCalculation> AddInvoiceAsync(InvoiceSaveRequest request, SetupContext ctx);
        Task<InvoiceCalculation> UpdateInvoiceAsync(string invType, string invNo, InvoiceSaveRequest request, SetupContext ctx);
        Task DeleteInvoiceAsync(string invType, string invNo, SetupContext ctx);
        Task CancelInvoiceAsync(string invType, string invNo, InvoiceCancelRequest request, SetupContext ctx);

        Task MarkInvoicePrintedAsync(string divCode, string invType, string invNo, string? toInvNo);

        Task<OutpassSetup> GetOutpassSetupAsync(string divCode);
        Task<IEnumerable<OutpassInvoice>> GetOutpassInvoicesAsync(string divCode, DateTime? invDate, string? docNo, DateTime? docDate);
        Task<IEnumerable<OutpassListRow>> GetOutpassesAsync(string divCode, DateTime? fromDate, DateTime? toDate);
        Task<OutpassRecord> GetOutpassAsync(string divCode, string docNo, DateTime? docDate);
        Task<string> AddOutpassAsync(OutpassSaveRequest request, SetupContext ctx);
        Task UpdateOutpassAsync(string docNo, DateTime? docDate, OutpassSaveRequest request, SetupContext ctx);
        Task DeleteOutpassAsync(string divCode, string docNo, DateTime? docDate);
    }
}
