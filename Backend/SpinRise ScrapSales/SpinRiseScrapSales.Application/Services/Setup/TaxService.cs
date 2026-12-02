using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;
using static SpinRiseScrapSales.Application.Common.SetupHelpers;

namespace SpinRiseScrapSales.Application.Services.Setup
{
    // Scrap Sales > Setup > Tax. The rules (ITC <= Tax %, To date >= From date, GL accounts exist,
    // no repeated ID, delete refused while PO / Scrap records use the tax) live in the procedures.
    public class TaxService : ITaxService
    {
        private readonly ITaxRepository _taxRepository;

        public TaxService(ITaxRepository taxRepository)
        {
            _taxRepository = taxRepository;
        }

        public async Task<IEnumerable<TaxDto>> GetListAsync() =>
            (await _taxRepository.GetListAsync()).Select(ToDto);

        public async Task<TaxDto?> GetByCodeAsync(string code)
        {
            var row = await _taxRepository.GetByCodeAsync(Upper(code));
            return row is null ? null : ToDto(row);
        }

        public Task AddAsync(CreateTaxRequest request, SetupContext ctx) =>
            _taxRepository.AddAsync(ToEntity(Upper(request.Code), request), ctx);

        public async Task UpdateAsync(string code, UpdateTaxRequest request, SetupContext ctx)
        {
            var key = Upper(code);
            if (await _taxRepository.GetByCodeAsync(key) is null)
                throw new NotFoundException("Tax not found.");
            await _taxRepository.UpdateAsync(ToEntity(key, request), ctx);
        }

        public async Task DeleteAsync(string code, SetupContext ctx) =>
            ThrowIfNotDeleted(await _taxRepository.DeleteAsync(Upper(code), ctx), "Tax");

        public async Task<IEnumerable<LookupOptionDto>> GetGlLookupAsync() =>
            (await _taxRepository.GetGlLookupAsync()).Select(g => new LookupOptionDto { Code = g.GlCode, Name = g.GlHead });

        public async Task<IEnumerable<TaxLookupDto>> GetTaxLookupAsync(bool activeOnly) =>
            (await _taxRepository.GetTaxLookupAsync(activeOnly))
                .Select(t => new TaxLookupDto { Code = t.Code, Name = t.Name, TaxPer = t.TaxPer });

        private static Tax ToEntity(string code, UpdateTaxRequest r) => new()
        {
            TaxCode = code,
            TaxName = Upper(r.Description),
            Abbreviation = Upper(r.Abbreviation),
            StatusOfTaxPercent = Upper(r.StatusOfTaxPer) == "Y",
            TaxPercent = r.TaxPer,
            Itc = r.Itc,
            ItcExclude = Upper(r.ItcExclude) == "Y",
            SurchargePercent = r.SurchargePer,
            ItcGlCode = OrNull(r.ItcGlCode),
            CgstGlCode = OrNull(r.CgstGlCode),
            SgstGlCode = OrNull(r.SgstGlCode),
            IgstGlCode = OrNull(r.IgstGlCode),
            EffectiveFromDate = r.EffFromDate?.Date,
            EffectiveToDate = r.EffToDate?.Date,
            RcmCgstGlCode = OrNull(r.RcmCgstGlCode),
            RcmSgstGlCode = OrNull(r.RcmSgstGlCode),
            RcmIgstGlCode = OrNull(r.RcmIgstGlCode),
            IsActive = r.IsActive
        };

        private static TaxDto ToDto(Tax t) => new()
        {
            Code = t.TaxCode,
            Description = t.TaxName,
            Abbreviation = t.Abbreviation,
            StatusOfTaxPer = t.StatusOfTaxPercent ? "Y" : "N",
            TaxPer = t.TaxPercent,
            Itc = t.Itc,
            ItcExclude = t.ItcExclude ? "Y" : "N",
            SurchargePer = t.SurchargePercent,
            ItcGlCode = t.ItcGlCode,
            CgstGlCode = t.CgstGlCode,
            SgstGlCode = t.SgstGlCode,
            IgstGlCode = t.IgstGlCode,
            EffFromDate = t.EffectiveFromDate,
            EffToDate = t.EffectiveToDate,
            RcmCgstGlCode = t.RcmCgstGlCode,
            RcmSgstGlCode = t.RcmSgstGlCode,
            RcmIgstGlCode = t.RcmIgstGlCode,
            IsActive = t.IsActive
        };
    }
}
