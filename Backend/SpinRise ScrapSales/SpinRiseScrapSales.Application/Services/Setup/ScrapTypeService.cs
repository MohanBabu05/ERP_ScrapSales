using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;
using static SpinRiseScrapSales.Application.Common.SetupHelpers;

namespace SpinRiseScrapSales.Application.Services.Setup
{
    // Scrap Sales > Setup > Scrap Type (per division). Rules (generated ID, unique name, UOM / Tax / HSN
    // exist, YYYYMM year-months, delete refused while rates / receipts / stock use it) live in
    // KSP_SpinRiseScrapSales_ScrapType_*.
    public class ScrapTypeService : IScrapTypeService
    {
        private readonly IScrapTypeRepository _repository;

        public ScrapTypeService(IScrapTypeRepository repository)
        {
            _repository = repository;
        }

        public async Task<IEnumerable<ScrapTypeDto>> GetListAsync(string divCode) =>
            (await _repository.GetListAsync(divCode)).Select(Map<ScrapTypeDto>);

        public async Task<ScrapTypeDto?> GetByCodeAsync(string divCode, string code)
        {
            var row = await _repository.GetByCodeAsync(divCode, Upper(code));
            return row is null ? null : Map<ScrapTypeDto>(row);
        }

        public Task<string> AddAsync(SaveScrapTypeRequest request, SetupContext ctx) =>
            _repository.AddAsync(ToEntity(string.Empty, request), ctx);

        public async Task UpdateAsync(string code, SaveScrapTypeRequest request, SetupContext ctx)
        {
            var key = Upper(code);
            if (await _repository.GetByCodeAsync(ctx.DivCode, key) is null)
                throw new NotFoundException("Scrap Type not found.");
            await _repository.UpdateAsync(ToEntity(key, request), ctx);
        }

        public async Task DeleteAsync(string code, SetupContext ctx) =>
            ThrowIfNotDeleted(await _repository.DeleteAsync(ctx.DivCode, Upper(code)), "Scrap Type");

        // Scrap Type dropdown of the Scrap Rate screen.
        public async Task<IEnumerable<LookupOptionDto>> GetLookupAsync(string divCode) =>
            (await _repository.GetListAsync(divCode)).Select(s => new LookupOptionDto { Code = s.Code, Name = s.Description });

        public async Task<IEnumerable<LookupOptionDto>> GetUomLookupAsync() =>
            (await _repository.GetUomLookupAsync()).Select(u => new LookupOptionDto { Code = u.Code, Name = u.Name });

        private static ScrapType ToEntity(string code, SaveScrapTypeRequest r) => new()
        {
            Code = code,
            Description = Upper(r.Description),
            Uom = Upper(r.Uom),
            Rate = r.Rate,
            TaxCode = Upper(r.TaxCode),
            FromYearMon = r.FromYearMon,
            ToYearMon = r.ToYearMon,
            Hsn = (r.Hsn ?? string.Empty).Trim()
        };
    }
}
