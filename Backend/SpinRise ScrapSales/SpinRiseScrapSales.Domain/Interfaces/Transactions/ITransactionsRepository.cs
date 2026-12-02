using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Entities.Transactions;

namespace SpinRiseScrapSales.Domain.Interfaces.Transactions
{
    public interface ITransactionsRepository
    {
        Task<InvoiceSetup> GetInvoiceSetupAsync(string divCode, DateTime invDate);
        Task<IEnumerable<InvoiceDeliveryAddress>> GetDeliveryAddressesAsync(string slCode);
        Task<string> GetNextInvoiceNoAsync(string divCode, string invType, DateTime invDate);
        Task<IEnumerable<InvoiceListRow>> GetInvoicesAsync(string divCode, DateTime fromDate, DateTime toDate);
        Task<InvoiceRecord?> GetInvoiceAsync(string divCode, string invType, string invNo);
        /// <param name="action">CALC, ADD or EDIT.</param>
        Task<InvoiceCalculation> SaveInvoiceAsync(string action, InvoiceInput invoice, string linesXml, SetupContext ctx);
        Task DeleteInvoiceAsync(string invType, string invNo, SetupContext ctx);
        Task CancelInvoiceAsync(string invType, string invNo, string remarks, SetupContext ctx);

        Task MarkInvoicesPrintedAsync(string divCode, string invType, string invNo, string? toInvNo);

        Task<OutpassSetup> GetOutpassSetupAsync(string divCode);
        Task<IEnumerable<OutpassInvoice>> GetOutpassInvoicesAsync(string divCode, DateTime invDate, string? docNo, DateTime? docDate);
        Task<IEnumerable<OutpassListRow>> GetOutpassesAsync(string divCode, DateTime fromDate, DateTime toDate);
        Task<OutpassRecord?> GetOutpassAsync(string divCode, string docNo, DateTime docDate);
        Task<string> SaveOutpassAsync(bool isNew, OutpassInput outpass, string invoicesXml, SetupContext ctx);
        Task DeleteOutpassAsync(string divCode, string docNo, DateTime docDate);
    }
}
