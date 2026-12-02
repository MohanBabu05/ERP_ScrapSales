using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Setup
{
    public interface ITaxRepository
    {
        Task<IEnumerable<Tax>> GetListAsync();
        Task<Tax?> GetByCodeAsync(string code);
        Task AddAsync(Tax tax, SetupContext ctx);
        Task UpdateAsync(Tax tax, SetupContext ctx);
        Task<SetupDeleteResult> DeleteAsync(string code, SetupContext ctx);
        Task<IEnumerable<GlLookupItem>> GetGlLookupAsync();
        Task<IEnumerable<TaxLookupItem>> GetTaxLookupAsync(bool activeOnly);
    }
}
