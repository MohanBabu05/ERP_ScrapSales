using SpinRiseScrapSales.Application.DTOs;

namespace SpinRiseScrapSales.Application.Interfaces
{
    public interface IDivisionService
    {
        Task<IEnumerable<DivisionDto>> GetDivisionsAsync();
    }
}
