using SpinRiseScrapSales.Application.DTOs;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Application.Services
{
    public class FinYearService : IFinYearService
    {
        private readonly IFinYearRepository _finYearRepository;

        public FinYearService(IFinYearRepository finYearRepository)
        {
            _finYearRepository = finYearRepository;
        }

        public async Task<FinYearDto?> ValidateAsync(DateOnly selectedDate)
        {
            var yearEnd = await _finYearRepository.GetYearEndAsync(selectedDate);
            if (yearEnd is null)
            {
                return null;
            }

            return new FinYearDto
            {
                SelectedDate = selectedDate,
                AyLDate = yearEnd.Value
            };
        }
    }
}
