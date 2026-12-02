using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Setup
{
    public interface IInvoiceGroupService
    {
        Task<IEnumerable<InvoiceGroupDto>> GetListAsync(string divCode);
        Task<InvoiceGroupDto?> GetByCodeAsync(string divCode, string code);
        Task AddAsync(CreateInvoiceGroupRequest request, SetupContext ctx);
        Task UpdateAsync(string code, UpdateInvoiceGroupRequest request, SetupContext ctx);
        Task DeleteAsync(string code, SetupContext ctx);
        Task<IEnumerable<LookupOptionDto>> GetLookupAsync(string divCode);
    }
}
