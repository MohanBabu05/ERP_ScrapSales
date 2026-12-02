using SpinRiseScrapSales.Application.DTOs;

namespace SpinRiseScrapSales.Application.Interfaces
{
    public interface IFinYearService
    {
        Task<FinYearDto?> ValidateAsync(DateOnly selectedDate);
    }
}
