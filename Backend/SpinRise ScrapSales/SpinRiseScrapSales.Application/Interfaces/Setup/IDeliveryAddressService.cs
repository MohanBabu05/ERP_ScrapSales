using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Setup
{
    public interface IDeliveryAddressService
    {
        Task<IEnumerable<DeliveryAddressDto>> GetListAsync();
        Task<DeliveryAddressDto?> GetAsync(string slCode, string delCode);
        /// <returns>The generated Delivery ID.</returns>
        Task<string> AddAsync(CreateDeliveryAddressRequest request, SetupContext ctx);
        Task UpdateAsync(string slCode, string delCode, UpdateDeliveryAddressRequest request, SetupContext ctx);
        Task DeleteAsync(string slCode, string delCode);
        Task<IEnumerable<LookupOptionDto>> GetCustomerLookupAsync();
        Task<IEnumerable<LookupOptionDto>> GetGstStateLookupAsync();
    }
}
