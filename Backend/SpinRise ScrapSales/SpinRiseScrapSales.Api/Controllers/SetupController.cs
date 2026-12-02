using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Application.DTOs.Setup;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Application.Services.Setup;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Infrastructure.Reports;

namespace SpinRiseScrapSales.Api.Controllers;

// Scrap Sales > Setup menu (ModuleMenu group "Setup": Unit, Product Type, Tax, Invoice Group,
// Invoice Type, Scrap Type, Scrap Rate, Delivery Address, HSN).
// Every Setup screen's actions go in this controller; its DTOs, services and
// repositories live in the "Setup" folder of each project.
// Errors (rule, not found, in use) are turned into ApiResponse by ExceptionHandlingMiddleware.
[Route("api/v1/scrap-sales/setup")]
public class SetupController : ScrapScreenController
{
    private readonly IUnitService _unitService;
    private readonly IProductTypeService _productTypeService;
    private readonly ITaxService _taxService;
    private readonly IHsnService _hsnService;
    private readonly IInvoiceGroupService _invoiceGroupService;
    private readonly IInvoiceTypeService _invoiceTypeService;
    private readonly IScrapTypeService _scrapTypeService;
    private readonly IScrapRateService _scrapRateService;
    private readonly IDeliveryAddressService _deliveryAddressService;

    public SetupController(
        IUnitService unitService,
        IProductTypeService productTypeService,
        ITaxService taxService,
        IHsnService hsnService,
        IInvoiceGroupService invoiceGroupService,
        IInvoiceTypeService invoiceTypeService,
        IScrapTypeService scrapTypeService,
        IScrapRateService scrapRateService,
        IDeliveryAddressService deliveryAddressService)
    {
        _unitService = unitService;
        _productTypeService = productTypeService;
        _taxService = taxService;
        _hsnService = hsnService;
        _invoiceGroupService = invoiceGroupService;
        _invoiceTypeService = invoiceTypeService;
        _scrapTypeService = scrapTypeService;
        _scrapRateService = scrapRateService;
        _deliveryAddressService = deliveryAddressService;
    }

    // ───────────── Unit (mnuUnit, dbo.ig_PackType, VB6 Unit.frm) ─────────────

    [HttpGet("unit")]
    public async Task<IActionResult> GetUnits() =>
        OkResponse(await _unitService.GetListAsync());

    [HttpGet("unit/{code}")]
    public async Task<IActionResult> GetUnit(string code)
    {
        var unit = await _unitService.GetByCodeAsync(code);
        return unit is null ? NotFoundResponse("Unit not found.") : OkResponse(unit);
    }

    [HttpPost("unit")]
    public async Task<IActionResult> AddUnit([FromBody] CreateUnitRequest request)
    {
        await _unitService.AddAsync(request, CurrentUserId());
        return OkResponse($"Unit \"{Key(request.Code)}\" created successfully.");
    }

    [HttpPut("unit/{code}")]
    public async Task<IActionResult> UpdateUnit(string code, [FromBody] UpdateUnitRequest request)
    {
        await _unitService.UpdateAsync(code, request, CurrentUserId());
        return OkResponse("Unit updated successfully.");
    }

    // Same export as Spinrise's Store Setup screens (title row, S.No., Unit ID, Unit Name).
    [HttpPost("unit/export")]
    public async Task<IActionResult> ExportUnits([FromBody] ExportRequest request)
    {
        var items = Pick(await _unitService.GetListAsync(), request, r => r.Code);
        var bytes = SetupExcelDocument.Generate(
            "Unit",
            new[] { "Unit ID", "Unit Name" },
            items.Select(r => new object?[] { r.Code, r.Description }));
        return File(bytes, ExcelType, "Unit.xlsx");
    }

    [HttpDelete("unit/{code}")]
    public async Task<IActionResult> DeleteUnit(string code)
    {
        await _unitService.DeleteAsync(code);
        return OkResponse("Unit deleted successfully.");
    }

    // ───────────── Product Type (mnup, dbo.ig_producttype, VB6 Producttype.frm) ─────────────

    [HttpGet("product-type")]
    public async Task<IActionResult> GetProductTypes() =>
        OkResponse(await _productTypeService.GetListAsync());

    // Notify dropdown (ig_notify), as the VB form's Notify lookup.
    [HttpGet("product-type/lookups/notify")]
    public async Task<IActionResult> GetNotifyLookup() =>
        OkResponse(await _productTypeService.GetNotifyLookupAsync());

    [HttpPost("product-type/export")]
    public async Task<IActionResult> ExportProductTypes([FromBody] ExportRequest request)
    {
        var items = Pick(await _productTypeService.GetListAsync(), request, r => r.Code);
        var bytes = SetupExcelDocument.Generate(
            "Product Type",
            new[] { "Product Type ID", "Product Type Name", "Product Category", "Blended", "Notify", "TCS %" },
            items.Select(r => new object?[]
            {
                r.Code, r.Description, ProductTypeService.CategoryLabel(r.ProductCat),
                YesNo(r.Blended), r.NotifyName, r.TcsPer
            }));
        return File(bytes, ExcelType, "ProductType.xlsx");
    }

    [HttpGet("product-type/{code}")]
    public async Task<IActionResult> GetProductType(string code)
    {
        var row = await _productTypeService.GetByCodeAsync(code);
        return row is null ? NotFoundResponse("Product Type not found.") : OkResponse(row);
    }

    [HttpPost("product-type")]
    public async Task<IActionResult> AddProductType([FromBody] CreateProductTypeRequest request)
    {
        await _productTypeService.AddAsync(request, CurrentUserId());
        return OkResponse($"Product Type \"{Key(request.Code)}\" created successfully.");
    }

    [HttpPut("product-type/{code}")]
    public async Task<IActionResult> UpdateProductType(string code, [FromBody] UpdateProductTypeRequest request)
    {
        await _productTypeService.UpdateAsync(code, request, CurrentUserId());
        return OkResponse("Product Type updated successfully.");
    }

    [HttpDelete("product-type/{code}")]
    public async Task<IActionResult> DeleteProductType(string code)
    {
        await _productTypeService.DeleteAsync(code, CurrentDivCode());
        return OkResponse("Product Type deleted successfully.");
    }

    // ───────────── Tax (mnutax, dbo.ig_tax, VB6 Taxcode.frm) ─────────────

    [HttpGet("tax")]
    public async Task<IActionResult> GetTaxes() =>
        OkResponse(await _taxService.GetListAsync());

    // GL account dropdowns (fa_glmas) — Spinrise PO's ksp_PO_GetGLCodeLookup.
    [HttpGet("tax/lookups/gl")]
    public async Task<IActionResult> GetGlLookup() =>
        OkResponse(await _taxService.GetGlLookupAsync());

    [HttpPost("tax/export")]
    public async Task<IActionResult> ExportTaxes([FromBody] ExportRequest request)
    {
        var items = Pick(await _taxService.GetListAsync(), request, r => r.Code);
        var bytes = SetupExcelDocument.Generate(
            "Tax",
            new[]
            {
                "Tax ID", "Tax Name", "Abbreviation", "Status of Tax %", "Tax %", "ITC", "ITC Exclude", "Surcharge %",
                "ITC GL ID", "CGST GL ID", "SGST GL ID", "IGST GL ID", "Effective From Date", "Effective To Date",
                "RCM CGST GL ID", "RCM SGST GL ID", "RCM IGST GL ID", "Active"
            },
            items.Select(r => new object?[]
            {
                r.Code, r.Description, r.Abbreviation, YesNo(r.StatusOfTaxPer), r.TaxPer, r.Itc, YesNo(r.ItcExclude),
                r.SurchargePer, r.ItcGlCode, r.CgstGlCode, r.SgstGlCode, r.IgstGlCode, Date(r.EffFromDate),
                Date(r.EffToDate), r.RcmCgstGlCode, r.RcmSgstGlCode, r.RcmIgstGlCode, r.IsActive ? "Yes" : "No"
            }));
        return File(bytes, ExcelType, "Tax.xlsx");
    }

    [HttpGet("tax/{code}")]
    public async Task<IActionResult> GetTax(string code)
    {
        var row = await _taxService.GetByCodeAsync(code);
        return row is null ? NotFoundResponse("Tax not found.") : OkResponse(row);
    }

    [HttpPost("tax")]
    public async Task<IActionResult> AddTax([FromBody] CreateTaxRequest request)
    {
        await _taxService.AddAsync(request, CurrentContext());
        return OkResponse($"Tax \"{Key(request.Code)}\" created successfully.");
    }

    [HttpPut("tax/{code}")]
    public async Task<IActionResult> UpdateTax(string code, [FromBody] UpdateTaxRequest request)
    {
        await _taxService.UpdateAsync(code, request, CurrentContext());
        return OkResponse("Tax updated successfully.");
    }

    [HttpDelete("tax/{code}")]
    public async Task<IActionResult> DeleteTax(string code)
    {
        await _taxService.DeleteAsync(code, CurrentContext());
        return OkResponse("Tax deleted successfully.");
    }

    // ───────────── Invoice Group (mnucex, dbo.IG_CEXINVTYPE, VB6 cexInvType.frm) ─────────────

    [HttpGet("invoice-group")]
    public async Task<IActionResult> GetInvoiceGroups() =>
        OkResponse(await _invoiceGroupService.GetListAsync(CurrentDivCode()));

    [HttpPost("invoice-group/export")]
    public async Task<IActionResult> ExportInvoiceGroups([FromBody] ExportRequest request)
    {
        var items = Pick(await _invoiceGroupService.GetListAsync(CurrentDivCode()), request, r => r.Code);
        var bytes = SetupExcelDocument.Generate(
            "Invoice Group",
            new[] { "Invoice Group ID", "Invoice Group Name", "Product Category" },
            items.Select(r => new object?[] { r.Code, r.Description, InvoiceGroupService.CategoryLabel(r.ProductCat) }));
        return File(bytes, ExcelType, "InvoiceGroup.xlsx");
    }

    [HttpGet("invoice-group/{code}")]
    public async Task<IActionResult> GetInvoiceGroup(string code)
    {
        var row = await _invoiceGroupService.GetByCodeAsync(CurrentDivCode(), code);
        return row is null ? NotFoundResponse("Invoice Group not found.") : OkResponse(row);
    }

    [HttpPost("invoice-group")]
    public async Task<IActionResult> AddInvoiceGroup([FromBody] CreateInvoiceGroupRequest request)
    {
        await _invoiceGroupService.AddAsync(request, CurrentContext());
        return OkResponse($"Invoice Group \"{Key(request.Code)}\" created successfully.");
    }

    [HttpPut("invoice-group/{code}")]
    public async Task<IActionResult> UpdateInvoiceGroup(string code, [FromBody] UpdateInvoiceGroupRequest request)
    {
        await _invoiceGroupService.UpdateAsync(code, request, CurrentContext());
        return OkResponse("Invoice Group updated successfully.");
    }

    [HttpDelete("invoice-group/{code}")]
    public async Task<IActionResult> DeleteInvoiceGroup(string code)
    {
        await _invoiceGroupService.DeleteAsync(code, CurrentContext());
        return OkResponse("Invoice Group deleted successfully.");
    }

    // ───────────── Invoice Type (mnucomm, dbo.IG_INVTYPE, VB6 InvType.frm) ─────────────

    [HttpGet("invoice-type")]
    public async Task<IActionResult> GetInvoiceTypes() =>
        OkResponse(await _invoiceTypeService.GetListAsync(CurrentDivCode()));

    // Invoice Group dropdowns (CY / CSY / NCSY Invoice Ref.) — the division's IG_CEXINVTYPE.
    [HttpGet("invoice-type/lookups/invoice-group")]
    public async Task<IActionResult> GetInvoiceGroupLookup() =>
        OkResponse(await _invoiceGroupService.GetLookupAsync(CurrentDivCode()));

    // Transaction ID dropdown (fa_tcmas).
    [HttpGet("invoice-type/lookups/transaction-code")]
    public async Task<IActionResult> GetTransactionCodeLookup() =>
        OkResponse(await _invoiceTypeService.GetTransactionCodeLookupAsync(CurrentDivCode()));

    // GL account dropdowns (fa_glmas), same list as Tax.
    [HttpGet("invoice-type/lookups/gl")]
    public async Task<IActionResult> GetInvoiceTypeGlLookup() =>
        OkResponse(await _taxService.GetGlLookupAsync());

    // The TCS A/c: TCS payable (output) accounts only.
    [HttpGet("invoice-type/lookups/tcs-account")]
    public async Task<IActionResult> GetTcsAccountLookup() =>
        OkResponse(await _invoiceTypeService.GetTcsAccountLookupAsync());

    [HttpPost("invoice-type/export")]
    public async Task<IActionResult> ExportInvoiceTypes([FromBody] ExportRequest request)
    {
        var items = Pick(await _invoiceTypeService.GetListAsync(CurrentDivCode()), request, r => r.Code);
        var bytes = SetupExcelDocument.Generate(
            "Invoice Type",
            new[]
            {
                "Invoice Type ID", "Invoice Type Name", "Invoice Category", "CY Invoice Ref.", "CSY Invoice Ref.",
                "NCSY Invoice Ref.", "Document No. Group", "CEX Document No. Group", "Transaction ID",
                "Final Invoice", "FA Transfer", "Tax", "CGST A/c", "SGST A/c", "IGST A/c", "Sales A/c Local", "Sales A/c Inter State"
            },
            items.Select(r => new object?[]
            {
                r.Code, r.Description, InvoiceTypeService.CategoryLabel(r.InvCat), r.CexRefCy, r.CexRefCsy, r.CexRefNcsy,
                r.DocNoGrp, r.CexNoGrp, r.TcCode == 0 ? null : $"{r.TcCode} - {r.TcName}",
                YesNo(r.FinalInvoice), YesNo(r.FaTransfer), YesNo(r.Tax), r.CgstAc, r.SgstAc, r.IgstAc, r.SaleAcL, r.SaleAcIs
            }));
        return File(bytes, ExcelType, "InvoiceType.xlsx");
    }

    [HttpGet("invoice-type/{code}")]
    public async Task<IActionResult> GetInvoiceType(string code)
    {
        var row = await _invoiceTypeService.GetByCodeAsync(CurrentDivCode(), code);
        return row is null ? NotFoundResponse("Invoice Type not found.") : OkResponse(row);
    }

    [HttpPost("invoice-type")]
    public async Task<IActionResult> AddInvoiceType([FromBody] CreateInvoiceTypeRequest request)
    {
        await _invoiceTypeService.AddAsync(request, CurrentContext());
        return OkResponse($"Invoice Type \"{Key(request.Code)}\" created successfully.");
    }

    [HttpPut("invoice-type/{code}")]
    public async Task<IActionResult> UpdateInvoiceType(string code, [FromBody] UpdateInvoiceTypeRequest request)
    {
        await _invoiceTypeService.UpdateAsync(code, request, CurrentContext());
        return OkResponse("Invoice Type updated successfully.");
    }

    [HttpDelete("invoice-type/{code}")]
    public async Task<IActionResult> DeleteInvoiceType(string code)
    {
        await _invoiceTypeService.DeleteAsync(code, CurrentContext());
        return OkResponse("Invoice Type deleted successfully.");
    }

    // ───────────── Scrap Type (srtype, dbo.ig_scraptype, VB6 State.frm) ─────────────

    [HttpGet("scrap-type")]
    public async Task<IActionResult> GetScrapTypes() =>
        OkResponse(await _scrapTypeService.GetListAsync(CurrentDivCode()));

    [HttpGet("scrap-type/lookups/uom")]
    public async Task<IActionResult> GetUomLookup() =>
        OkResponse(await _scrapTypeService.GetUomLookupAsync());

    [HttpGet("scrap-type/lookups/hsn")]
    public async Task<IActionResult> GetHsnLookup() =>
        OkResponse(await _hsnService.GetActiveLookupAsync());

    // Active taxes effective today only.
    [HttpGet("scrap-type/lookups/tax")]
    public async Task<IActionResult> GetScrapTypeTaxLookup() =>
        OkResponse(await _taxService.GetTaxLookupAsync(activeOnly: true));

    [HttpPost("scrap-type/export")]
    public async Task<IActionResult> ExportScrapTypes([FromBody] ExportRequest request)
    {
        var items = Pick(await _scrapTypeService.GetListAsync(CurrentDivCode()), request, r => r.Code);
        var bytes = SetupExcelDocument.Generate(
            "Scrap Type",
            new[] { "Scrap Type ID", "Scrap Name", "UOM", "Rate", "Tax", "From Year-Month", "To Year-Month", "HSN ID" },
            items.Select(r => new object?[]
            {
                r.Code, r.Description, r.Uom, r.Rate, r.TaxName, YearMon(r.FromYearMon), YearMon(r.ToYearMon), r.Hsn
            }));
        return File(bytes, ExcelType, "ScrapType.xlsx");
    }

    [HttpGet("scrap-type/{code}")]
    public async Task<IActionResult> GetScrapType(string code)
    {
        var row = await _scrapTypeService.GetByCodeAsync(CurrentDivCode(), code);
        return row is null ? NotFoundResponse("Scrap Type not found.") : OkResponse(row);
    }

    // The ID is generated (S + 5 digits); it comes back as data.code for the screen's message.
    [HttpPost("scrap-type")]
    public async Task<IActionResult> AddScrapType([FromBody] SaveScrapTypeRequest request)
    {
        var code = await _scrapTypeService.AddAsync(request, CurrentContext());
        return OkResponse(new { code }, $"Scrap Type \"{code}\" created successfully.");
    }

    [HttpPut("scrap-type/{code}")]
    public async Task<IActionResult> UpdateScrapType(string code, [FromBody] SaveScrapTypeRequest request)
    {
        await _scrapTypeService.UpdateAsync(code, request, CurrentContext());
        return OkResponse("Scrap Type updated successfully.");
    }

    [HttpDelete("scrap-type/{code}")]
    public async Task<IActionResult> DeleteScrapType(string code)
    {
        await _scrapTypeService.DeleteAsync(code, CurrentContext());
        return OkResponse("Scrap Type deleted successfully.");
    }

    // ───────────── Scrap Rate (srrate, dbo.IG_SCRAPRATE, VB6 srate.frm) ─────────────
    // Key in the route: {scrapType}/{fromYearMon}/{toYearMon}.

    [HttpGet("scrap-rate")]
    public async Task<IActionResult> GetScrapRates() =>
        OkResponse(await _scrapRateService.GetListAsync(CurrentDivCode()));

    [HttpGet("scrap-rate/lookups/scrap-type")]
    public async Task<IActionResult> GetScrapTypeLookup() =>
        OkResponse(await _scrapTypeService.GetLookupAsync(CurrentDivCode()));

    // VB: select TAX_CODE as GST_ID, DESCRIPTION, ST_PER from ig_tax where taxstatus = 'Y'.
    [HttpGet("scrap-rate/lookups/gst")]
    public async Task<IActionResult> GetGstLookup() =>
        OkResponse(await _taxService.GetTaxLookupAsync(activeOnly: true));

    [HttpPost("scrap-rate/export")]
    public async Task<IActionResult> ExportScrapRates([FromBody] ExportRequest request)
    {
        var items = Pick(await _scrapRateService.GetListAsync(CurrentDivCode()), request, r => $"{r.ScrapType}/{r.FromYearMon}/{r.ToYearMon}");
        var bytes = SetupExcelDocument.Generate(
            "Scrap Rate",
            new[] { "Scrap Type", "Scrap Name", "UOM", "From Year-Month", "To Year-Month", "Rate", "GST ID", "GST %", "Tax Inclusive", "TCS %" },
            items.Select(r => new object?[]
            {
                r.ScrapType, r.ScrapName, r.Uom, r.FromYearMon, r.ToYearMon, r.Rate, r.GstId, r.StPer, YesNo(r.TaxIncl), r.TcsPer
            }));
        return File(bytes, ExcelType, "ScrapRate.xlsx");
    }

    [HttpGet("scrap-rate/{scrapType}/{fromYearMon:int}/{toYearMon:int}")]
    public async Task<IActionResult> GetScrapRate(string scrapType, int fromYearMon, int toYearMon)
    {
        var row = await _scrapRateService.GetAsync(CurrentDivCode(), scrapType, fromYearMon, toYearMon);
        return row is null ? NotFoundResponse("Scrap Rate not found.") : OkResponse(row);
    }

    [HttpPost("scrap-rate")]
    public async Task<IActionResult> AddScrapRate([FromBody] CreateScrapRateRequest request)
    {
        var code = await _scrapRateService.AddAsync(request, CurrentContext());
        return OkResponse(new { code }, $"Scrap Rate \"{code}\" created successfully.");
    }

    [HttpPut("scrap-rate/{scrapType}/{fromYearMon:int}/{toYearMon:int}")]
    public async Task<IActionResult> UpdateScrapRate(string scrapType, int fromYearMon, int toYearMon, [FromBody] UpdateScrapRateRequest request)
    {
        await _scrapRateService.UpdateAsync(scrapType, fromYearMon, toYearMon, request, CurrentContext());
        return OkResponse("Scrap Rate updated successfully.");
    }

    [HttpDelete("scrap-rate/{scrapType}/{fromYearMon:int}/{toYearMon:int}")]
    public async Task<IActionResult> DeleteScrapRate(string scrapType, int fromYearMon, int toYearMon)
    {
        await _scrapRateService.DeleteAsync(scrapType, fromYearMon, toYearMon, CurrentContext());
        return OkResponse("Scrap Rate deleted successfully.");
    }

    // ───────────── Delivery Address (mnu_DelAdd, dbo.ig_deladd, VB6 Deladd.frm) ─────────────
    // Key in the route: {slCode}/{delCode}.

    [HttpGet("delivery-address")]
    public async Task<IActionResult> GetDeliveryAddresses() =>
        OkResponse(await _deliveryAddressService.GetListAsync());

    [HttpGet("delivery-address/lookups/customer")]
    public async Task<IActionResult> GetCustomerLookup() =>
        OkResponse(await _deliveryAddressService.GetCustomerLookupAsync());

    [HttpGet("delivery-address/lookups/gst-state")]
    public async Task<IActionResult> GetGstStateLookup() =>
        OkResponse(await _deliveryAddressService.GetGstStateLookupAsync());

    [HttpPost("delivery-address/export")]
    public async Task<IActionResult> ExportDeliveryAddresses([FromBody] ExportRequest request)
    {
        var items = Pick(await _deliveryAddressService.GetListAsync(), request, r => $"{r.SlCode}/{r.DelCode}");
        var bytes = SetupExcelDocument.Generate(
            "Delivery Address",
            new[]
            {
                "Customer ID", "Customer Name", "Delivery ID", "Company Name", "Address 1", "Address 2", "Address 3",
                "City", "PIN Code", "Phone", "GST State", "GST Number", "PAN"
            },
            items.Select(r => new object?[]
            {
                r.SlCode, r.SlName, r.DelCode, r.CompanyName, r.Add1, r.Add2, r.Add3, r.City, r.Pin, r.Phone,
                string.IsNullOrEmpty(r.GstStateCode) ? null : $"{r.GstStateCode} - {r.GstStateName}",
                r.GstinNo, r.Pan
            }));
        return File(bytes, ExcelType, "DeliveryAddress.xlsx");
    }

    [HttpGet("delivery-address/{slCode}/{delCode}")]
    public async Task<IActionResult> GetDeliveryAddress(string slCode, string delCode)
    {
        var row = await _deliveryAddressService.GetAsync(slCode, delCode);
        return row is null ? NotFoundResponse("Delivery Address not found.") : OkResponse(row);
    }

    // The Delivery ID is generated (DA + number); it comes back as data.code for the screen's message.
    [HttpPost("delivery-address")]
    public async Task<IActionResult> AddDeliveryAddress([FromBody] CreateDeliveryAddressRequest request)
    {
        var code = await _deliveryAddressService.AddAsync(request, CurrentContext());
        return OkResponse(new { code }, $"Delivery Address \"{code}\" created successfully.");
    }

    [HttpPut("delivery-address/{slCode}/{delCode}")]
    public async Task<IActionResult> UpdateDeliveryAddress(string slCode, string delCode, [FromBody] UpdateDeliveryAddressRequest request)
    {
        await _deliveryAddressService.UpdateAsync(slCode, delCode, request, CurrentContext());
        return OkResponse("Delivery Address updated successfully.");
    }

    [HttpDelete("delivery-address/{slCode}/{delCode}")]
    public async Task<IActionResult> DeleteDeliveryAddress(string slCode, string delCode)
    {
        await _deliveryAddressService.DeleteAsync(slCode, delCode);
        return OkResponse("Delivery Address deleted successfully.");
    }

    // ───────────── HSN (mnu_hsn, dbo.ig_hsncode, VB6 HSN.frm) ─────────────

    [HttpGet("hsn")]
    public async Task<IActionResult> GetHsns() =>
        OkResponse(await _hsnService.GetListAsync());

    [HttpPost("hsn/export")]
    public async Task<IActionResult> ExportHsns([FromBody] ExportRequest request)
    {
        var items = Pick(await _hsnService.GetListAsync(), request, r => r.Code);
        var bytes = SetupExcelDocument.Generate(
            "HSN",
            new[] { "HSN ID", "HSN Description", "Active" },
            items.Select(r => new object?[] { r.Code, r.Description, r.IsActive ? "Yes" : "No" }));
        return File(bytes, ExcelType, "HSN.xlsx");
    }

    [HttpGet("hsn/{code}")]
    public async Task<IActionResult> GetHsn(string code)
    {
        var row = await _hsnService.GetByCodeAsync(code);
        return row is null ? NotFoundResponse("HSN not found.") : OkResponse(row);
    }

    [HttpPost("hsn")]
    public async Task<IActionResult> AddHsn([FromBody] CreateHsnRequest request)
    {
        await _hsnService.AddAsync(request, CurrentContext());
        return OkResponse($"HSN \"{Key(request.Code)}\" created successfully.");
    }

    [HttpPut("hsn/{code}")]
    public async Task<IActionResult> UpdateHsn(string code, [FromBody] UpdateHsnRequest request)
    {
        await _hsnService.UpdateAsync(code, request, CurrentContext());
        return OkResponse("HSN updated successfully.");
    }

    [HttpDelete("hsn/{code}")]
    public async Task<IActionResult> DeleteHsn(string code)
    {
        await _hsnService.DeleteAsync(code, CurrentContext());
        return OkResponse("HSN deleted successfully.");
    }

    // ───────────── helpers ─────────────

    private static string Key(string? code) => (code ?? string.Empty).Trim().ToUpperInvariant();

    private static string YesNo(string? flag) => string.Equals(flag, "Y", StringComparison.OrdinalIgnoreCase) ? "Yes" : "No";

    private static string? Date(DateTime? value) => value?.ToString("dd-MMM-yyyy");

    private static string? YearMon(int? value) => value is null or 0 ? null : value.ToString();
}
