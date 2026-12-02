using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Application.Services.Setup
{
    public class ProductTypeService : IProductTypeService
    {
        private readonly IProductTypeRepository _productTypeRepository;

        public ProductTypeService(IProductTypeRepository productTypeRepository)
        {
            _productTypeRepository = productTypeRepository;
        }

        public async Task<IEnumerable<ProductTypeDto>> GetListAsync()
        {
            var rows = await _productTypeRepository.GetListAsync();
            return rows.Select(ToDto);
        }

        public async Task<ProductTypeDto?> GetByCodeAsync(string code)
        {
            var row = await _productTypeRepository.GetByCodeAsync(Upper(code));
            return row is null ? null : ToDto(row);
        }

        public Task AddAsync(CreateProductTypeRequest request, string userId) =>
            _productTypeRepository.AddAsync(new ProductType
            {
                Code = Upper(request.Code),
                Description = Upper(request.Description),
                ProductCat = Upper(request.ProductCat),
                Blended = Upper(request.Blended),
                NotifyCode = (request.NotifyCode ?? string.Empty).Trim(),
                TcsPer = request.TcsPer
            }, userId);

        public async Task UpdateAsync(string code, UpdateProductTypeRequest request, string userId)
        {
            var key = Upper(code);
            if (await _productTypeRepository.GetByCodeAsync(key) is null)
                throw new NotFoundException("Product Type not found.");

            await _productTypeRepository.UpdateAsync(new ProductType
            {
                Code = key,
                ProductCat = Upper(request.ProductCat),
                Blended = Upper(request.Blended),
                NotifyCode = (request.NotifyCode ?? string.Empty).Trim(),
                TcsPer = request.TcsPer
            }, userId);
        }

        public async Task DeleteAsync(string code, string divCode)
        {
            var result = await _productTypeRepository.DeleteAsync(Upper(code), divCode);
            switch (result.Status)
            {
                case "NOTFOUND":
                    throw new NotFoundException("Product Type not found.");
                case "BLOCKED":
                    // The procedure names the reason — relay it verbatim, as Spinrise does.
                    throw new ConflictException(result.Message ?? "This Product Type cannot be deleted because other records use it.");
            }
        }

        public async Task<IEnumerable<LookupOptionDto>> GetNotifyLookupAsync()
        {
            var rows = await _productTypeRepository.GetNotifyLookupAsync();
            return rows.Select(r => new LookupOptionDto { Code = r.Code, Name = r.Name });
        }

        /// <summary>Product Category label as the VB combo shows it.</summary>
        public static string CategoryLabel(string code) => code switch
        {
            "C" => "COTTON YARN",
            "N" => "NCSY YARN",
            "S" => "CSY YARN",
            _ => code
        };

        private static string Upper(string? value) => (value ?? string.Empty).Trim().ToUpperInvariant();

        private static ProductTypeDto ToDto(ProductType p) => new()
        {
            Code = p.Code,
            Description = p.Description,
            ProductCat = p.ProductCat,
            Blended = p.Blended,
            NotifyCode = p.NotifyCode,
            NotifyName = p.NotifyName,
            TcsPer = p.TcsPer,
            UserId = p.UserId,
            EntDate = p.EntDate
        };
    }
}
