using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Application.Interfaces.Setup
{
    public interface IInvoiceTypeService
    {
        Task<IEnumerable<InvoiceTypeDto>> GetListAsync(string divCode);
        Task<InvoiceTypeDto?> GetByCodeAsync(string divCode, string code);
        Task AddAsync(CreateInvoiceTypeRequest request, SetupContext ctx);
        Task UpdateAsync(string code, UpdateInvoiceTypeRequest request, SetupContext ctx);
        Task DeleteAsync(string code, SetupContext ctx);
        Task<IEnumerable<LookupOptionDto>> GetTransactionCodeLookupAsync(string divCode);
        /// <summary>The accounts that may be the TCS A/c: TCS payable (output) only.</summary>
        Task<IEnumerable<LookupOptionDto>> GetTcsAccountLookupAsync();
    }
}
