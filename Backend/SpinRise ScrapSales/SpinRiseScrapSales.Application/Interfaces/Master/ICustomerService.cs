using SpinRiseScrapSales.Application.DTOs.Master;
using SpinRiseScrapSales.Domain.Entities.Master;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Master
{
    public interface ICustomerService
    {
        Task<IEnumerable<CustomerDto>> GetListAsync();
        Task<CustomerDto?> GetAsync(string slCode);
        /// <returns>The generated Customer ID.</returns>
        Task<string> AddAsync(CreateCustomerRequest request, SetupContext ctx);
        Task UpdateAsync(string slCode, UpdateCustomerRequest request, SetupContext ctx);
        Task DeleteAsync(string slCode, SetupContext ctx);
        Task<IEnumerable<CustomerLookupItem>> GetLookupAsync(string lookup);
    }
}
