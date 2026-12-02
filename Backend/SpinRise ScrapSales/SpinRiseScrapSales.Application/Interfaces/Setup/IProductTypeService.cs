using SpinRiseScrapSales.Application.DTOs.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Setup
{
    public interface IProductTypeService
    {
        Task<IEnumerable<ProductTypeDto>> GetListAsync();
        Task<ProductTypeDto?> GetByCodeAsync(string code);
        Task AddAsync(CreateProductTypeRequest request, string userId);
        Task UpdateAsync(string code, UpdateProductTypeRequest request, string userId);
        Task DeleteAsync(string code, string divCode);
        Task<IEnumerable<LookupOptionDto>> GetNotifyLookupAsync();
    }
}
