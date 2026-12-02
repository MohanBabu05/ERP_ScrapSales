using SpinRiseScrapSales.Application.DTOs;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Application.Services
{
    public class DivisionService : IDivisionService
    {
        private readonly IDivisionRepository _divisionRepository;

        public DivisionService(IDivisionRepository divisionRepository)
        {
            _divisionRepository = divisionRepository;
        }

        public async Task<IEnumerable<DivisionDto>> GetDivisionsAsync()
        {
            var divisions = await _divisionRepository.GetAllAsync();

            return divisions.Select(d => new DivisionDto
            {
                DivCode = d.DivCode,
                DivName = d.DivName
            });
        }
    }
}
