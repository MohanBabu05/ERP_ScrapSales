using SpinRiseScrapSales.Domain.Entities.Master;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Master
{
    public interface ICustomerRepository
    {
        Task<IEnumerable<Customer>> GetListAsync();
        Task<Customer?> GetAsync(string slCode);
        /// <returns>The saved Customer ID (generated on Add).</returns>
        Task<string> SaveAsync(Customer customer, bool isNew, SetupContext ctx);
        Task<SetupDeleteResult> DeleteAsync(string slCode, SetupContext ctx);
        /// <param name="lookup">PARTYTYPE, CUSTTYPE, CITY, AGENT1, AGENT2 or CARRIER.</param>
        Task<IEnumerable<CustomerLookupItem>> GetLookupAsync(string lookup);
    }
}
