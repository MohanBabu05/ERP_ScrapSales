using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Setup
{
    public interface IScrapTypeRepository
    {
        Task<IEnumerable<ScrapType>> GetListAsync(string divCode);
        Task<ScrapType?> GetByCodeAsync(string divCode, string code);
        /// <returns>The generated Scrap Type ID.</returns>
        Task<string> AddAsync(ScrapType scrapType, SetupContext ctx);
        Task UpdateAsync(ScrapType scrapType, SetupContext ctx);
        Task<SetupDeleteResult> DeleteAsync(string divCode, string code);
        Task<IEnumerable<LookupItem>> GetUomLookupAsync();
    }
}
