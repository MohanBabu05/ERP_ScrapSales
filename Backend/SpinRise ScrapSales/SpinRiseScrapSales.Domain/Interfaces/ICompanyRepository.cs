using SpinRiseScrapSales.Domain.Entities;

namespace SpinRiseScrapSales.Domain.Interfaces
{
    public interface ICompanyRepository
    {
        Task<IEnumerable<Company>> GetAllAsync();
    }
}
