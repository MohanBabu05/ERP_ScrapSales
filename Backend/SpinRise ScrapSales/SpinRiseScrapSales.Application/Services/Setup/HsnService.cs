using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;
using static SpinRiseScrapSales.Application.Common.SetupHelpers;

namespace SpinRiseScrapSales.Application.Services.Setup
{
    // Scrap Sales > Setup > HSN. Rules (6 or 8 digits, no repeated ID, delete refused while Scrap Type /
    // invoices / products / items use it, audit row in ig_setup_log_sales) live in KSP_SpinRiseScrapSales_Hsn_*.
    public class HsnService : IHsnService
    {
        private readonly IHsnRepository _hsnRepository;

        public HsnService(IHsnRepository hsnRepository)
        {
            _hsnRepository = hsnRepository;
        }

        public async Task<IEnumerable<HsnDto>> GetListAsync() =>
            (await _hsnRepository.GetListAsync()).Select(Map<HsnDto>);

        public async Task<HsnDto?> GetByCodeAsync(string code)
        {
            var row = await _hsnRepository.GetByCodeAsync(Upper(code));
            return row is null ? null : Map<HsnDto>(row);
        }

        public Task AddAsync(CreateHsnRequest request, SetupContext ctx) =>
            _hsnRepository.AddAsync(new Hsn { Code = Upper(request.Code), Description = Upper(request.Description), IsActive = request.IsActive }, ctx);

        public async Task UpdateAsync(string code, UpdateHsnRequest request, SetupContext ctx)
        {
            var key = Upper(code);
            if (await _hsnRepository.GetByCodeAsync(key) is null)
                throw new NotFoundException("HSN not found.");
            await _hsnRepository.UpdateAsync(new Hsn { Code = key, Description = Upper(request.Description), IsActive = request.IsActive }, ctx);
        }

        public async Task DeleteAsync(string code, SetupContext ctx) =>
            ThrowIfNotDeleted(await _hsnRepository.DeleteAsync(Upper(code), ctx), "HSN");

        // HSN dropdown of the Scrap Type screen: active HSNs only.
        public async Task<IEnumerable<LookupOptionDto>> GetActiveLookupAsync() =>
            (await _hsnRepository.GetListAsync())
                .Where(h => h.IsActive)
                .Select(h => new LookupOptionDto { Code = h.Code, Name = h.Description });
    }
}
