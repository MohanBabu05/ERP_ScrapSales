using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Setup
{
    public interface IInvoiceGroupRepository
    {
        Task<IEnumerable<InvoiceGroup>> GetListAsync(string divCode);
        Task<InvoiceGroup?> GetByCodeAsync(string divCode, string code);
        Task AddAsync(InvoiceGroup group, SetupContext ctx);
        Task UpdateAsync(InvoiceGroup group, SetupContext ctx);
        Task<SetupDeleteResult> DeleteAsync(string divCode, string code);
    }
}
