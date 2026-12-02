using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Setup
{
    public interface ITaxService
    {
        Task<IEnumerable<TaxDto>> GetListAsync();
        Task<TaxDto?> GetByCodeAsync(string code);
        Task AddAsync(CreateTaxRequest request, SetupContext ctx);
        Task UpdateAsync(string code, UpdateTaxRequest request, SetupContext ctx);
        Task DeleteAsync(string code, SetupContext ctx);
        Task<IEnumerable<LookupOptionDto>> GetGlLookupAsync();
        Task<IEnumerable<TaxLookupDto>> GetTaxLookupAsync(bool activeOnly);
    }
}
