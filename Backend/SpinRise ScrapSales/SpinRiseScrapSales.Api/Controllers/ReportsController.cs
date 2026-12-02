using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Application.Interfaces.Reports;
using SpinRiseScrapSales.Application.Interfaces.Setup;
using SpinRiseScrapSales.Domain.Entities.Reports;
using SpinRiseScrapSales.Infrastructure.Reports;

namespace SpinRiseScrapSales.Api.Controllers;

// Scrap Sales > Reports menu (ModuleMenu group "Reports": Plain Print, Pre Print, Delivery Challan,
// Covering Letter, Sales Day Book, Datewise, Departmentwise, Stock Statement, Stock on Date,
// Sales Rate). One Reports screen serves them all; this controller gives its filter lists.
// The reports are rendered by the Crystal Report Service through POST api/v1/reports/render
// (Areas/Common/Controllers/CrystalReportController), with the .rpt files in
// CrystalReportService\Reports\ScrapSales\Reports.
// Its DTOs, services and repositories live in the "Reports" folder of each project.
[Route("api/v1/scrap-sales/reports")]
public class ReportsController : BaseApiController
{
    private readonly IReportLookupService _lookupService;
    private readonly IScrapTypeService _scrapTypeService;

    private readonly ISalesSummaryService _summaryService;

    public ReportsController(IReportLookupService lookupService, IScrapTypeService scrapTypeService, ISalesSummaryService summaryService)
    {
        _summaryService = summaryService;
        _lookupService = lookupService;
        _scrapTypeService = scrapTypeService;
    }

    [HttpGet("lookups/invoice-types")]
    public async Task<IActionResult> GetInvoiceTypes([FromQuery] DateTime fromDate, [FromQuery] DateTime toDate) =>
        OkResponse(await _lookupService.GetInvoiceTypesAsync(CurrentDivCode(), fromDate, toDate));

    [HttpGet("lookups/invoices")]
    public async Task<IActionResult> GetInvoices([FromQuery] string invType, [FromQuery] DateTime fromDate, [FromQuery] DateTime toDate) =>
        OkResponse(await _lookupService.GetInvoiceNumbersAsync(CurrentDivCode(), invType, fromDate, toDate));

    [HttpGet("lookups/print-types")]
    public async Task<IActionResult> GetPrintTypes() =>
        OkResponse(await _lookupService.GetPrintTypesAsync(CurrentDivCode()));

    [HttpGet("lookups/parties")]
    public async Task<IActionResult> GetParties([FromQuery] DateTime fromDate, [FromQuery] DateTime toDate) =>
        OkResponse(await _lookupService.GetPartiesAsync(CurrentDivCode(), fromDate, toDate));

    [HttpGet("lookups/departments")]
    public async Task<IActionResult> GetDepartments() =>
        OkResponse(await _lookupService.GetDepartmentsAsync(CurrentDivCode()));

    // Division print name + unit name for the report headings (formulas div / UNIT).
    [HttpGet("lookups/division-header")]
    public async Task<IActionResult> GetDivisionHeader() =>
        OkResponse(await _lookupService.GetDivisionHeaderAsync(CurrentDivCode()));

    // Scrap types of the division (Stock Statement, Stock on Date, Sales Rate ranges).
    [HttpGet("lookups/scrap-types")]
    public async Task<IActionResult> GetScrapTypes() =>
        OkResponse(await _scrapTypeService.GetLookupAsync(CurrentDivCode()));

    // ───────────── Sales Summary: Party-wise / Scrap Type-wise / Tax-HSN (screen + Excel) ─────────────

    [HttpGet("sales-summary")]
    public async Task<IActionResult> GetSalesSummary([FromQuery] DateTime fromDate, [FromQuery] DateTime toDate,
        [FromQuery] string? groupBy, [FromQuery] string? status = "A") =>
        OkResponse(await _summaryService.GetAsync(CurrentDivCode(), fromDate, toDate, groupBy, status));

    [HttpGet("sales-summary/export")]
    public async Task<IActionResult> ExportSalesSummary([FromQuery] DateTime fromDate, [FromQuery] DateTime toDate,
        [FromQuery] string? groupBy, [FromQuery] string? status = "A")
    {
        var rows = (await _summaryService.GetAsync(CurrentDivCode(), fromDate, toDate, groupBy, status)).ToList();
        var group = (groupBy ?? string.Empty).Trim().ToUpperInvariant();
        var (title, headings) = group switch
        {
            "PARTY" => ("Party-wise Summary", new[] { "Party ID", "Party Name", "GST Number" }),
            "SCRAP" => ("Scrap Type-wise Summary", new[] { "Scrap Type ID", "Scrap Name", "UOM" }),
            _ => ("Tax HSN Summary", new[] { "HSN ID", "HSN Description", "UOM", "GST %" })
        };

        // One quantity column for each unit: quantities of different units are never added.
        var units = rows.SelectMany(r => r.Quantities).Select(q => q.Uom).Distinct().OrderBy(u => u).ToList();
        object? Quantity(IEnumerable<SalesSummaryQuantity> from, string unit)
        {
            var found = from.Where(q => q.Uom == unit).ToList();
            return found.Count == 0 ? null : found.Sum(q => q.Qty);
        }

        var columns = headings.Concat(new[] { "Invoices" })
            .Concat(units.Select(u => u.Length == 0 ? "Quantity (no UOM)" : $"Quantity {u}"))
            .Concat(new[] { "Taxable Value", "CGST", "SGST", "IGST", "TCS", "Others", "Total" });
        if (group == "PARTY") columns = columns.Append("Invoice Amount");

        object?[] Line(SalesSummaryRow r)
        {
            var cells = new List<object?> { r.Code, r.Name, r.Extra };
            if (group == "TAX") cells.Add(r.GstPer);
            cells.Add(r.Invoices);
            cells.AddRange(units.Select(u => Quantity(r.Quantities, u)));
            cells.AddRange(new object?[] { r.Taxable, r.Cgst, r.Sgst, r.Igst, r.Tcs, r.Others, r.Total });
            if (group == "PARTY") cells.Add(r.InvoiceAmount);
            return cells.ToArray();
        }

        // Total row. Invoices are not added: one invoice can appear under several scrap types / HSNs.
        var total = new SalesSummaryRow
        {
            Name = "TOTAL",
            Quantities = rows.SelectMany(r => r.Quantities).ToList(), Taxable = rows.Sum(r => r.Taxable), Cgst = rows.Sum(r => r.Cgst),
            Sgst = rows.Sum(r => r.Sgst), Igst = rows.Sum(r => r.Igst), Tcs = rows.Sum(r => r.Tcs),
            Others = rows.Sum(r => r.Others), Total = rows.Sum(r => r.Total), InvoiceAmount = rows.Sum(r => r.InvoiceAmount)
        };
        var totalCells = Line(total);
        totalCells[headings.Length] = group == "PARTY" ? rows.Sum(r => r.Invoices) : null;

        var bytes = SetupExcelDocument.Generate(title, columns.ToArray(),
            rows.Select(Line).Append(totalCells));
        var name = $"{title.Replace(" ", "")}_{fromDate:yyyyMMdd}_{toDate:yyyyMMdd}.xlsx";
        return File(bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", name);
    }

    // The logged-in division, sent in X-Div-Code (same as SetupController);
    // inside Spinrise this becomes User.FindFirstValue(SpinriseClaims.DivCode).
    private string CurrentDivCode() =>
        Request.Headers["X-Div-Code"].FirstOrDefault()?.Trim() ?? string.Empty;
}
