using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Setup
{
    public interface IScrapTypeService
    {
        Task<IEnumerable<ScrapTypeDto>> GetListAsync(string divCode);
        Task<ScrapTypeDto?> GetByCodeAsync(string divCode, string code);
        /// <returns>The generated Scrap Type ID.</returns>
        Task<string> AddAsync(SaveScrapTypeRequest request, SetupContext ctx);
        Task UpdateAsync(string code, SaveScrapTypeRequest request, SetupContext ctx);
        Task DeleteAsync(string code, SetupContext ctx);
        Task<IEnumerable<LookupOptionDto>> GetLookupAsync(string divCode);
        Task<IEnumerable<LookupOptionDto>> GetUomLookupAsync();
    }
}
