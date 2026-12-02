using SpinRiseScrapSales.Domain.Entities;

namespace SpinRiseScrapSales.Domain.Interfaces
{
    public interface IDivisionRepository
    {
        Task<IEnumerable<Division>> GetAllAsync();
    }
}
