using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Application.Services.Setup
{
    public class UnitService : IUnitService
    {
        private readonly IUnitRepository _unitRepository;

        public UnitService(IUnitRepository unitRepository)
        {
            _unitRepository = unitRepository;
        }

        public async Task<IEnumerable<UnitDto>> GetListAsync()
        {
            var units = await _unitRepository.GetListAsync();
            return units.Select(ToDto);
        }

        public async Task<UnitDto?> GetByCodeAsync(string code)
        {
            var unit = await _unitRepository.GetByCodeAsync(Normalize(code));
            return unit is null ? null : ToDto(unit);
        }

        public Task AddAsync(CreateUnitRequest request, string userId) =>
            _unitRepository.AddAsync(Normalize(request.Code), Normalize(request.Description), userId);

        public async Task UpdateAsync(string code, UpdateUnitRequest request, string userId)
        {
            var key = Normalize(code);
            if (await _unitRepository.GetByCodeAsync(key) is null)
                throw new NotFoundException("Unit not found.");

            await _unitRepository.UpdateAsync(key, Normalize(request.Description), userId);
        }

        public async Task DeleteAsync(string code)
        {
            var result = await _unitRepository.DeleteAsync(Normalize(code));
            switch (result.Status)
            {
                case "NOTFOUND":
                    throw new NotFoundException("Unit not found.");
                case "BLOCKED":
                    // The procedure names the reason — relay it verbatim, as Spinrise does.
                    throw new ConflictException(result.Message ?? "This Unit cannot be deleted because other records use it.");
            }
        }

        // Both fields are stored upper-case; the procedures do the same.
        private static string Normalize(string value) => (value ?? string.Empty).Trim().ToUpperInvariant();

        private static UnitDto ToDto(Unit unit) => new()
        {
            Code = unit.Code,
            Description = unit.Description,
            UserId = unit.UserId,
            EntDate = unit.EntDate
        };
    }
}
