using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Setup
{
    public interface IDeliveryAddressRepository
    {
        Task<IEnumerable<DeliveryAddress>> GetListAsync();
        Task<DeliveryAddress?> GetAsync(string slCode, string delCode);
        /// <returns>The saved Delivery ID (generated on Add).</returns>
        Task<string> SaveAsync(DeliveryAddress address, bool isNew, SetupContext ctx);
        Task<SetupDeleteResult> DeleteAsync(string slCode, string delCode);
        Task<IEnumerable<LookupItem>> GetCustomerLookupAsync();
        Task<IEnumerable<LookupItem>> GetGstStateLookupAsync();
    }
}
