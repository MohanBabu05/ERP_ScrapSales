using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Setup
{
    public interface IInvoiceTypeRepository
    {
        Task<IEnumerable<InvoiceType>> GetListAsync(string divCode);
        Task<InvoiceType?> GetByCodeAsync(string divCode, string code);
        Task AddAsync(InvoiceType type, SetupContext ctx);
        Task UpdateAsync(InvoiceType type, SetupContext ctx);
        Task<SetupDeleteResult> DeleteAsync(string divCode, string code);
        Task<IEnumerable<LookupItem>> GetTransactionCodeLookupAsync(string divCode);
        Task<IEnumerable<GlLookupItem>> GetTcsAccountLookupAsync();
    }
}
