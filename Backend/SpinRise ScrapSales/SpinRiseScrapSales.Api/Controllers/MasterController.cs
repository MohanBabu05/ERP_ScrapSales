using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Application.DTOs.Master;
using SpinRiseScrapSales.Application.Interfaces.Master;
using SpinRiseScrapSales.Infrastructure.Reports;

namespace SpinRiseScrapSales.Api.Controllers;

// Scrap Sales > Masters menu (ModuleMenu group "Masters": Customer).
// Every Masters screen's actions go in this controller; its DTOs, services and
// repositories live in the "Master" folder of each project.
// Errors (rule, not found, in use) are turned into ApiResponse by ExceptionHandlingMiddleware.
[Route("api/v1/scrap-sales/master")]
public class MasterController : ScrapScreenController
{
    // Screen dropdown -> list of KSP_SpinRiseScrapSales_CustomerMaster_Lookup.
    private static readonly Dictionary<string, string> CustomerLookups = new(StringComparer.OrdinalIgnoreCase)
    {
        ["party-type"] = "PARTYTYPE", ["customer-type"] = "CUSTTYPE", ["city"] = "CITY",
        ["agent1"] = "AGENT1", ["agent2"] = "AGENT2", ["carrier"] = "CARRIER"
    };

    private readonly ICustomerService _customerService;

    public MasterController(ICustomerService customerService)
    {
        _customerService = customerService;
    }

    // ------------- Customer (mnucust, dbo.FA_SLMAS, ERP 7.4 Customer screen) -------------

    [HttpGet("customer")]
    public async Task<IActionResult> GetCustomers() =>
        OkResponse(await _customerService.GetListAsync());

    [HttpGet("customer/lookups/{name}")]
    public async Task<IActionResult> GetCustomerLookup(string name) =>
        CustomerLookups.TryGetValue(name, out var lookup)
            ? OkResponse(await _customerService.GetLookupAsync(lookup))
            : NotFoundResponse("List not found.");

    [HttpGet("customer/{code}")]
    public async Task<IActionResult> GetCustomer(string code)
    {
        var row = await _customerService.GetAsync(code);
        return row is null ? NotFoundResponse("Customer not found.") : OkResponse(row);
    }

    // The Customer ID is generated (party type + first letter + number); it comes back as data.code.
    [HttpPost("customer")]
    public async Task<IActionResult> AddCustomer([FromBody] CreateCustomerRequest request)
    {
        var code = await _customerService.AddAsync(request, CurrentContext());
        return OkResponse(new { code }, $"Customer \"{code}\" created successfully.");
    }

    [HttpPut("customer/{code}")]
    public async Task<IActionResult> UpdateCustomer(string code, [FromBody] UpdateCustomerRequest request)
    {
        await _customerService.UpdateAsync(code, request, CurrentContext());
        return OkResponse("Customer updated successfully.");
    }

    [HttpDelete("customer/{code}")]
    public async Task<IActionResult> DeleteCustomer(string code)
    {
        await _customerService.DeleteAsync(code, CurrentContext());
        return OkResponse("Customer deleted successfully.");
    }

    // Same columns as the ERP 7.4 Customer Excel, plus Active.
    [HttpPost("customer/export")]
    public async Task<IActionResult> ExportCustomers([FromBody] ExportRequest request)
    {
        var items = Pick(await _customerService.GetListAsync(), request, r => r.SlCode);
        var bytes = SetupExcelDocument.Generate(
            "Customer",
            new[]
            {
                "Customer ID", "Customer Name", "Address 1", "Address 2", "Address 3", "City", "PIN Code", "State",
                "Country", "GST Number", "GST State ID", "PAN", "UAM No.", "Phone", "E-Mail", "Contact Person",
                "Designation", "Type of Enterprise", "Group", "Credit Days", "Payment Terms", "Active"
            },
            items.Select(r => new object?[]
            {
                r.SlCode, r.CustomerName, r.Add1, r.Add2, r.Add3, r.City, r.Pin, r.StateName,
                r.CountryName, r.GstinNo, r.GstStateCode, r.Pan, r.UamNo, r.Phone1, r.Email, r.ContactPerson,
                r.Designation, r.EnterpriseType, r.GroupCode, r.CreditDays, r.PaymentTerms, r.Active ? "Yes" : "No"
            }));
        return File(bytes, ExcelType, "Customer.xlsx");
    }
}
