using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;
using static SpinRiseScrapSales.Application.Common.SetupHelpers;

namespace SpinRiseScrapSales.Application.Services.Setup
{
    // Scrap Sales > Setup > Invoice Type (per division). The entity and DTOs share property names, so
    // values are copied with SetupHelpers.Map; text is trimmed and the IDs / flags upper-cased here.
    // Rules (required Yes / No choices and GST accounts, accounts exist in fa_glmas, number control in
    // IG_DOCCONTROL) live in KSP_SpinRiseScrapSales_InvoiceType_*.
    public class InvoiceTypeService : IInvoiceTypeService
    {
        private readonly IInvoiceTypeRepository _repository;

        public InvoiceTypeService(IInvoiceTypeRepository repository)
        {
            _repository = repository;
        }

        public async Task<IEnumerable<InvoiceTypeDto>> GetListAsync(string divCode) =>
            (await _repository.GetListAsync(divCode)).Select(Map<InvoiceTypeDto>);

        public async Task<InvoiceTypeDto?> GetByCodeAsync(string divCode, string code)
        {
            var row = await _repository.GetByCodeAsync(divCode, Upper(code));
            return row is null ? null : Map<InvoiceTypeDto>(row);
        }

        public Task AddAsync(CreateInvoiceTypeRequest request, SetupContext ctx) =>
            _repository.AddAsync(ToEntity(Upper(request.Code), request), ctx);

        public async Task UpdateAsync(string code, UpdateInvoiceTypeRequest request, SetupContext ctx)
        {
            var key = Upper(code);
            if (await _repository.GetByCodeAsync(ctx.DivCode, key) is null)
                throw new NotFoundException("Invoice Type not found.");
            await _repository.UpdateAsync(ToEntity(key, request), ctx);
        }

        public async Task DeleteAsync(string code, SetupContext ctx) =>
            ThrowIfNotDeleted(await _repository.DeleteAsync(ctx.DivCode, Upper(code)), "Invoice Type");

        public async Task<IEnumerable<LookupOptionDto>> GetTcsAccountLookupAsync() =>
            (await _repository.GetTcsAccountLookupAsync()).Select(g => new LookupOptionDto { Code = g.GlCode, Name = g.GlHead });

        public async Task<IEnumerable<LookupOptionDto>> GetTransactionCodeLookupAsync(string divCode) =>
            (await _repository.GetTransactionCodeLookupAsync(divCode)).Select(t => new LookupOptionDto { Code = t.Code, Name = t.Name });

        /// <summary>Invoice Category label as the VB combo shows it.</summary>
        public static string CategoryLabel(string code) => code switch
        {
            "D" => "DOMESTIC",
            "E" => "EXPORT",
            "C" => "CONSIGNMENT",
            "T" => "DEPOT",
            "P" => "PROCESS",
            "J" => "CONVERSION",
            _ => code
        };

        private static InvoiceType ToEntity(string code, UpdateInvoiceTypeRequest request)
        {
            var e = Map<InvoiceType>(request);
            e.Code = code;
            // Every text value trimmed; IDs, flags and the name upper-case (the VB ToUpCase); Declaration as typed.
            foreach (var prop in typeof(InvoiceType).GetProperties().Where(p => p.PropertyType == typeof(string) && p.CanWrite))
            {
                var value = (string?)prop.GetValue(e) ?? string.Empty;
                prop.SetValue(e, prop.Name == nameof(InvoiceType.Declaration) ? value.Trim() : Upper(value));
            }
            return e;
        }
    }
}
