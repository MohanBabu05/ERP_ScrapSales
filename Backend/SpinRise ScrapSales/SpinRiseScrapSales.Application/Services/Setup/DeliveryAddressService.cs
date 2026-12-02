using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;
using static SpinRiseScrapSales.Application.Common.SetupHelpers;

namespace SpinRiseScrapSales.Application.Services.Setup
{
    // Scrap Sales > Setup > Delivery Address (shared by every division; key Customer + Delivery ID).
    // Rules (customer exists, generated DA ID, company unique per customer, GST / PAN format, PIN,
    // delete refused while orders / invoices use the address) live in KSP_SpinRiseScrapSales_DeliveryAddress_*.
    public class DeliveryAddressService : IDeliveryAddressService
    {
        private readonly IDeliveryAddressRepository _repository;

        public DeliveryAddressService(IDeliveryAddressRepository repository)
        {
            _repository = repository;
        }

        public async Task<IEnumerable<DeliveryAddressDto>> GetListAsync() =>
            (await _repository.GetListAsync()).Select(ToDto);

        public async Task<DeliveryAddressDto?> GetAsync(string slCode, string delCode)
        {
            var row = await _repository.GetAsync(Upper(slCode), Upper(delCode));
            return row is null ? null : ToDto(row);
        }

        public Task<string> AddAsync(CreateDeliveryAddressRequest request, SetupContext ctx) =>
            _repository.SaveAsync(ToEntity(Upper(request.SlCode), string.Empty, request), isNew: true, ctx);

        public async Task UpdateAsync(string slCode, string delCode, UpdateDeliveryAddressRequest request, SetupContext ctx)
        {
            var sl = Upper(slCode);
            var del = Upper(delCode);
            if (await _repository.GetAsync(sl, del) is null)
                throw new NotFoundException("Delivery Address not found.");
            await _repository.SaveAsync(ToEntity(sl, del, request), isNew: false, ctx);
        }

        public async Task DeleteAsync(string slCode, string delCode) =>
            ThrowIfNotDeleted(await _repository.DeleteAsync(Upper(slCode), Upper(delCode)), "Delivery Address");

        public async Task<IEnumerable<LookupOptionDto>> GetCustomerLookupAsync() =>
            (await _repository.GetCustomerLookupAsync()).Select(c =>
                new LookupOptionDto { Code = c.Code, Name = c.Name, SuppType = c.SuppType });

        public async Task<IEnumerable<LookupOptionDto>> GetGstStateLookupAsync() =>
            (await _repository.GetGstStateLookupAsync()).Select(s => new LookupOptionDto { Code = s.Code, Name = s.Name });

        private static DeliveryAddressDto ToDto(DeliveryAddress a)
        {
            var dto = Map<DeliveryAddressDto>(a);
            dto.Code = a.DelCode;
            dto.Description = a.CompanyName;
            return dto;
        }

        private static DeliveryAddress ToEntity(string slCode, string delCode, UpdateDeliveryAddressRequest r) => new()
        {
            SlCode = slCode,
            DelCode = delCode,
            CompanyName = Upper(r.CompanyName),
            Add1 = (r.Add1 ?? string.Empty).Trim(),
            Add2 = (r.Add2 ?? string.Empty).Trim(),
            Add3 = (r.Add3 ?? string.Empty).Trim(),
            City = Upper(r.City),
            Pin = (r.Pin ?? string.Empty).Trim(),
            Phone = (r.Phone ?? string.Empty).Trim(),
            GstStateCode = (r.GstStateCode ?? string.Empty).Trim(),
            GstinNo = Upper(r.GstinNo),
            Pan = Upper(r.Pan)
        };
    }
}
