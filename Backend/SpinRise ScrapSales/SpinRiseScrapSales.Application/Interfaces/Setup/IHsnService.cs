using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Setup
{
    public interface IHsnService
    {
        Task<IEnumerable<HsnDto>> GetListAsync();
        Task<HsnDto?> GetByCodeAsync(string code);
        Task AddAsync(CreateHsnRequest request, SetupContext ctx);
        Task UpdateAsync(string code, UpdateHsnRequest request, SetupContext ctx);
        Task DeleteAsync(string code, SetupContext ctx);
        Task<IEnumerable<LookupOptionDto>> GetActiveLookupAsync();
    }
}
