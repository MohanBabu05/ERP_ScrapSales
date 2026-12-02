using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Master;
using SpinRiseScrapSales.Application.Interfaces.Master;
using SpinRiseScrapSales.Domain.Entities.Master;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Master;
using static SpinRiseScrapSales.Application.Common.SetupHelpers;

namespace SpinRiseScrapSales.Application.Services.Master
{
    // Scrap Sales > Masters > Customer. The business rules (generated ID, City and GST checks, repeats,
    // locks once the customer has transactions, delete refused while records use the customer) live in
    // KSP_SpinRiseScrapSales_CustomerMaster_*, so they hold for every caller.
    public class CustomerService : ICustomerService
    {
        private readonly ICustomerRepository _repository;

        public CustomerService(ICustomerRepository repository)
        {
            _repository = repository;
        }

        public async Task<IEnumerable<CustomerDto>> GetListAsync() =>
            (await _repository.GetListAsync()).Select(ToDto);

        public async Task<CustomerDto?> GetAsync(string slCode)
        {
            var row = await _repository.GetAsync(Upper(slCode));
            return row is null ? null : ToDto(row);
        }

        public Task<string> AddAsync(CreateCustomerRequest request, SetupContext ctx)
        {
            var customer = ToEntity(request);
            customer.PartyTypeCode = Upper(request.PartyTypeCode);
            return _repository.SaveAsync(customer, isNew: true, ctx);
        }

        public async Task UpdateAsync(string slCode, UpdateCustomerRequest request, SetupContext ctx)
        {
            var code = Upper(slCode);
            if (code.Length == 0 || await _repository.GetAsync(code) is null)
                throw new NotFoundException("Customer not found.");
            var customer = ToEntity(request);
            customer.SlCode = code;
            await _repository.SaveAsync(customer, isNew: false, ctx);
        }

        public async Task DeleteAsync(string slCode, SetupContext ctx) =>
            ThrowIfNotDeleted(await _repository.DeleteAsync(Upper(slCode), ctx), "Customer");

        public Task<IEnumerable<CustomerLookupItem>> GetLookupAsync(string lookup) =>
            _repository.GetLookupAsync(lookup);

        private static CustomerDto ToDto(Customer c)
        {
            var dto = Map<CustomerDto>(c);
            dto.Code = c.SlCode;
            dto.Description = c.CustomerName;
            return dto;
        }

        // Text is cleaned (trimmed, upper-cased) by the procedure; empty means "no value".
        private static Customer ToEntity(UpdateCustomerRequest r) => new()
        {
            CustomerName = Text(r.CustomerName), Abbr = Text(r.Abbr), CustomerType = Text(r.CustomerType),
            SupplierType = Text(r.SupplierType), Pan = Text(r.Pan), GstinNo = Text(r.GstinNo), Active = r.Active,
            Add1 = Text(r.Add1), Add2 = Text(r.Add2), Add3 = Text(r.Add3), AreaCode = Text(r.AreaCode), Pin = Text(r.Pin),
            Phone1 = Text(r.Phone1), Phone2 = Text(r.Phone2), Email = Text(r.Email), Email2 = Text(r.Email2),
            WebSite = Text(r.WebSite), Telegram = Text(r.Telegram), ContactPerson = Text(r.ContactPerson),
            Designation = Text(r.Designation), ContactPhone = Text(r.ContactPhone), Fax = Text(r.Fax),
            Agent1 = Text(r.Agent1), Agent2 = Text(r.Agent2), CarrierCode = Text(r.CarrierCode),
            PaymentTerms = Text(r.PaymentTerms), CreditDays = r.CreditDays
        };

        private static string Text(string? value) => (value ?? string.Empty).Trim();
    }
}
