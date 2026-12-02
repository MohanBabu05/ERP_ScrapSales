using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Setup
{
    public interface IUnitRepository
    {
        Task<IEnumerable<Unit>> GetListAsync();
        Task<Unit?> GetByCodeAsync(string code);
        Task AddAsync(string code, string description, string userId);
        Task UpdateAsync(string code, string description, string userId);
        Task<UnitDeleteResult> DeleteAsync(string code);
    }
}
