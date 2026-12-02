using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Setup
{
    public interface IScrapRateRepository
    {
        Task<IEnumerable<ScrapRate>> GetListAsync(string divCode);
        Task<ScrapRate?> GetAsync(string divCode, string scrapType, int fromYearMon, int toYearMon);
        Task SaveAsync(ScrapRate rate, bool isNew, SetupContext ctx);
        Task<SetupDeleteResult> DeleteAsync(string divCode, string scrapType, int fromYearMon, int toYearMon);
    }
}
