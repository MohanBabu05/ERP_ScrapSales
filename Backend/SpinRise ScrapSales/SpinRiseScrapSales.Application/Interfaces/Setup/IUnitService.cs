using SpinRiseScrapSales.Application.DTOs.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Setup
{
    public interface IUnitService
    {
        Task<IEnumerable<UnitDto>> GetListAsync();
        Task<UnitDto?> GetByCodeAsync(string code);
        Task AddAsync(CreateUnitRequest request, string userId);
        Task UpdateAsync(string code, UpdateUnitRequest request, string userId);
        Task DeleteAsync(string code);
    }
}
