using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Setup
{
    public interface IProductTypeRepository
    {
        Task<IEnumerable<ProductType>> GetListAsync();
        Task<ProductType?> GetByCodeAsync(string code);
        Task AddAsync(ProductType productType, string userId);
        Task UpdateAsync(ProductType productType, string userId);
        Task<ProductTypeDeleteResult> DeleteAsync(string code, string divCode);
        Task<IEnumerable<LookupItem>> GetNotifyLookupAsync();
    }
}
