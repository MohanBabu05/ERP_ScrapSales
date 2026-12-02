using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Setup
{
    public interface IScrapRateService
    {
        Task<IEnumerable<ScrapRateDto>> GetListAsync(string divCode);
        Task<ScrapRateDto?> GetAsync(string divCode, string scrapType, int fromYearMon, int toYearMon);
        /// <returns>The new row's label, e.g. "S00001 (202704-202803)".</returns>
        Task<string> AddAsync(CreateScrapRateRequest request, SetupContext ctx);
        Task UpdateAsync(string scrapType, int fromYearMon, int toYearMon, UpdateScrapRateRequest request, SetupContext ctx);
        Task DeleteAsync(string scrapType, int fromYearMon, int toYearMon, SetupContext ctx);
    }
}
