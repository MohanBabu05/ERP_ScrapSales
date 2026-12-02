using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;
using static SpinRiseScrapSales.Application.Common.SetupHelpers;

namespace SpinRiseScrapSales.Application.Services.Setup
{
    // Scrap Sales > Setup > Scrap Rate (per division; key Scrap Type + From / To Year-Month).
    // The pre-GST levies are not on the screen (customer does not use them): Add saves 0, Modify keeps the stored values.
    // Rules (Scrap Type of the division, YYYYMM, To >= From, GST ID active, GST % from the GST ID,
    // no repeated key) live in KSP_SpinRiseScrapSales_ScrapRate_Save.
    public class ScrapRateService : IScrapRateService
    {
        private readonly IScrapRateRepository _repository;

        public ScrapRateService(IScrapRateRepository repository)
        {
            _repository = repository;
        }

        public async Task<IEnumerable<ScrapRateDto>> GetListAsync(string divCode) =>
            (await _repository.GetListAsync(divCode)).Select(ToDto);

        public async Task<ScrapRateDto?> GetAsync(string divCode, string scrapType, int fromYearMon, int toYearMon)
        {
            var row = await _repository.GetAsync(divCode, Upper(scrapType), fromYearMon, toYearMon);
            return row is null ? null : ToDto(row);
        }

        public async Task<string> AddAsync(CreateScrapRateRequest request, SetupContext ctx)
        {
            var entity = ToEntity(Upper(request.ScrapType), request.FromYearMon, request.ToYearMon, request);
            await _repository.SaveAsync(entity, isNew: true, ctx);
            return Label(entity.ScrapType, entity.FromYearMon, entity.ToYearMon);
        }

        public async Task UpdateAsync(string scrapType, int fromYearMon, int toYearMon, UpdateScrapRateRequest request, SetupContext ctx)
        {
            var key = Upper(scrapType);
            var existing = await _repository.GetAsync(ctx.DivCode, key, fromYearMon, toYearMon)
                           ?? throw new NotFoundException("Scrap Rate not found.");

            // The levies are not on the screen any more; keep what is stored so Modify never clears them.
            var entity = ToEntity(key, fromYearMon, toYearMon, request);
            entity.ScPer = existing.ScPer;
            entity.BedPer = existing.BedPer;
            entity.ItPer = existing.ItPer;
            entity.ItscPer = existing.ItscPer;
            entity.EduCessPer = existing.EduCessPer;
            entity.CessPer = existing.CessPer;
            entity.HscCessPer = existing.HscCessPer;
            entity.EConTcsPer = existing.EConTcsPer;
            entity.HsOnTcsPer = existing.HsOnTcsPer;
            await _repository.SaveAsync(entity, isNew: false, ctx);
        }

        public async Task DeleteAsync(string scrapType, int fromYearMon, int toYearMon, SetupContext ctx) =>
            ThrowIfNotDeleted(await _repository.DeleteAsync(ctx.DivCode, Upper(scrapType), fromYearMon, toYearMon), "Scrap Rate");

        /// <summary>Row label used in messages: "S00001 (202704-202803)".</summary>
        public static string Label(string scrapType, int from, int to) => $"{scrapType} ({from}-{to})";

        private static ScrapRateDto ToDto(ScrapRate r)
        {
            var dto = Map<ScrapRateDto>(r);
            dto.Code = Label(r.ScrapType, r.FromYearMon, r.ToYearMon);
            return dto;
        }

        private static ScrapRate ToEntity(string scrapType, int from, int to, UpdateScrapRateRequest r)
        {
            var e = Map<ScrapRate>(r);
            e.ScrapType = scrapType;
            e.FromYearMon = from;
            e.ToYearMon = to;
            e.GstId = Upper(r.GstId);
            e.TaxIncl = Upper(r.TaxIncl);
            return e;
        }
    }
}
