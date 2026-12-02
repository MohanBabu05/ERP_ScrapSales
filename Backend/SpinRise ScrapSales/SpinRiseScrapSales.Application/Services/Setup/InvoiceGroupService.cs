using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;
using static SpinRiseScrapSales.Application.Common.SetupHelpers;

namespace SpinRiseScrapSales.Application.Services.Setup
{
    // Scrap Sales > Setup > Invoice Group (per division). Rules (no repeated ID, number control row in
    // IG_DOCCONTROL, delete refused while Invoice Types / invoices use it) live in KSP_SpinRiseScrapSales_InvoiceGroup_*.
    public class InvoiceGroupService : IInvoiceGroupService
    {
        private readonly IInvoiceGroupRepository _repository;

        public InvoiceGroupService(IInvoiceGroupRepository repository)
        {
            _repository = repository;
        }

        public async Task<IEnumerable<InvoiceGroupDto>> GetListAsync(string divCode) =>
            (await _repository.GetListAsync(divCode)).Select(Map<InvoiceGroupDto>);

        public async Task<InvoiceGroupDto?> GetByCodeAsync(string divCode, string code)
        {
            var row = await _repository.GetByCodeAsync(divCode, Upper(code));
            return row is null ? null : Map<InvoiceGroupDto>(row);
        }

        public Task AddAsync(CreateInvoiceGroupRequest request, SetupContext ctx) =>
            _repository.AddAsync(new InvoiceGroup
            {
                Code = Upper(request.Code),
                Description = Upper(request.Description),
                ProductCat = Upper(request.ProductCat)
            }, ctx);

        public async Task UpdateAsync(string code, UpdateInvoiceGroupRequest request, SetupContext ctx)
        {
            var key = Upper(code);
            if (await _repository.GetByCodeAsync(ctx.DivCode, key) is null)
                throw new NotFoundException("Invoice Group not found.");
            await _repository.UpdateAsync(new InvoiceGroup
            {
                Code = key,
                Description = Upper(request.Description),
                ProductCat = Upper(request.ProductCat)
            }, ctx);
        }

        public async Task DeleteAsync(string code, SetupContext ctx) =>
            ThrowIfNotDeleted(await _repository.DeleteAsync(ctx.DivCode, Upper(code)), "Invoice Group");

        // Invoice Group dropdowns of the Invoice Type screen.
        public async Task<IEnumerable<LookupOptionDto>> GetLookupAsync(string divCode) =>
            (await _repository.GetListAsync(divCode)).Select(g => new LookupOptionDto { Code = g.Code, Name = g.Description });

        /// <summary>Product Category label as the VB combo shows it.</summary>
        public static string CategoryLabel(string code) => code switch
        {
            "C" => "COTTON YARN",
            "N" => "NCSY YARN",
            "S" => "CSY YARN",
            "A" => "ANY",
            _ => code
        };
    }
}
