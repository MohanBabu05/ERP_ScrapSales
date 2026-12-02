using System.Globalization;
using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.Interfaces.Queries;
using SpinRiseScrapSales.Application.Interfaces.Reports;
using SpinRiseScrapSales.Domain.Entities.Queries;
using SpinRiseScrapSales.Infrastructure.Reports;

namespace SpinRiseScrapSales.Api.Controllers;

// Scrap Sales > Queries menu (ModuleMenu group "Queries": Invoice Details, Sales Transaction).
// Every Queries screen's actions go in this controller; its DTOs, services and
// repositories live in the "Queries" folder of each project.
[Route("api/v1/scrap-sales/queries")]
public class QueriesController : ScrapScreenController
{
    private readonly IQueriesService _service;
    private readonly IReportLookupService _lookups;

    public QueriesController(IQueriesService service, IReportLookupService lookups)
    {
        _service = service;
        _lookups = lookups;
    }

    // ------------- Invoice Details (mnu_queries_invoicedet) -------------

    // fromDate / toDate are the login financial year: invoice numbers restart every year, so the
    // lists and the invoices are limited to it.

    [HttpGet("invoice-details/lookups/invoice-types")]
    public async Task<IActionResult> GetInvoiceTypes([FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate) =>
        OkResponse(await _lookups.GetInvoiceTypesAsync(CurrentDivCode(), Year(fromDate), Year(toDate)));

    [HttpGet("invoice-details/lookups/invoices")]
    public async Task<IActionResult> GetInvoiceNumbers([FromQuery] string? invType, [FromQuery] DateTime? fromDate,
        [FromQuery] DateTime? toDate) =>
        OkResponse(await _lookups.GetInvoiceNumbersAsync(CurrentDivCode(), invType ?? string.Empty, Year(fromDate), Year(toDate)));

    [HttpGet("invoice-details/lookups/parties")]
    public async Task<IActionResult> GetParties([FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate) =>
        OkResponse(await _lookups.GetPartiesAsync(CurrentDivCode(), Year(fromDate), Year(toDate)));

    [HttpGet("invoice-details")]
    public async Task<IActionResult> GetInvoices([FromQuery] string? invType, [FromQuery] string? fromInvNo,
        [FromQuery] string? toInvNo, [FromQuery] string? fromParty, [FromQuery] string? toParty,
        [FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate) =>
        OkResponse(await _service.GetInvoicesAsync(CurrentDivCode(), invType, fromInvNo, toInvNo, fromParty, toParty,
            fromDate, toDate));

    [HttpGet("invoice-details/lines")]
    public async Task<IActionResult> GetInvoiceLines([FromQuery] string? invType, [FromQuery] string? invNo) =>
        OkResponse(await _service.GetInvoiceLinesAsync(CurrentDivCode(), invType, invNo));

    [HttpGet("invoice-details/export")]
    public async Task<IActionResult> ExportInvoices([FromQuery] string? invType, [FromQuery] string? fromInvNo,
        [FromQuery] string? toInvNo, [FromQuery] string? fromParty, [FromQuery] string? toParty,
        [FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate)
    {
        var rows = (await _service.GetInvoicesAsync(CurrentDivCode(), invType, fromInvNo, toInvNo, fromParty, toParty,
            fromDate, toDate)).ToList();
        var live = rows.Where(r => !r.Cancelled).ToList();
        // One quantity column for each unit: quantities of different units are never added.
        var units = rows.SelectMany(r => r.Quantities).Select(q => q.Uom).Distinct().OrderBy(u => u).ToList();
        object? Quantity(IEnumerable<InvoiceQueryRow> from, string unit)
        {
            var found = from.SelectMany(r => r.Quantities).Where(q => q.Uom == unit).ToList();
            return found.Count == 0 ? null : found.Sum(q => q.Qty);
        }
        object?[] Line(object?[] start, IReadOnlyCollection<InvoiceQueryRow> from, object?[] end) =>
            start.Concat(units.Select(u => Quantity(from, u))).Concat(end).ToArray();

        var lines = rows.Select(r => Line(
            new object?[] { r.PrintedNo, r.InvNo, Day(r.InvDate), r.InvType, r.PartyCode, r.PartyName },
            new[] { r },
            new object?[] { r.TotalAmount, r.Cancelled ? "Yes" : "No" })).ToList();
        lines.Add(Line(new object?[] { null, null, null, null, null, "TOTAL (cancelled not included)" }, live,
            new object?[] { live.Sum(r => r.TotalAmount), null }));

        var bytes = SetupExcelDocument.Generate(
            "Invoice Details",
            new[] { "Invoice Serial", "Invoice No", "Invoice Date", "Invoice Type", "Customer ID", "Customer Name" }
                .Concat(units.Select(u => u.Length == 0 ? "Quantity (no UOM)" : $"Quantity {u}"))
                .Concat(new[] { "Invoice Amount", "Cancelled" }).ToArray(),
            lines);
        return File(bytes, ExcelType, "InvoiceDetails.xlsx");
    }

    // ------------- Sales Transaction (mnu_SalesTRansactionPivot) -------------

    [HttpGet("sales-transaction")]
    public async Task<IActionResult> GetSalesTransactions([FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate,
        [FromQuery] string? status) =>
        OkResponse(await _service.GetSalesTransactionsAsync(CurrentDivCode(), fromDate, toDate, status));

    // The same grouping as the screen: the rows of each group, its total line, then the grand total.
    [HttpGet("sales-transaction/export")]
    public async Task<IActionResult> ExportSalesTransactions([FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate,
        [FromQuery] string? status, [FromQuery] string? groupBy)
    {
        Func<SalesTransactionRow, string> key = (groupBy ?? "INVOICE").Trim().ToUpperInvariant() switch
        {
            "INVOICE" => r => $"{r.InvNo} ({r.InvType})",
            "CUSTOMER" => r => $"{r.PartyCode} - {r.PartyName}",
            "SCRAP" => r => $"{r.ScrapCode} - {r.ScrapName}",
            _ => throw new BusinessRuleException("Select the grouping.")
        };
        var rows = (await _service.GetSalesTransactionsAsync(CurrentDivCode(), fromDate, toDate, status)).ToList();

        var onlyCancelled = string.Equals(status?.Trim(), "Y", StringComparison.OrdinalIgnoreCase);
        var lines = new List<object?[]>();
        foreach (var part in rows.GroupBy(key).OrderBy(g => g.Key, StringComparer.OrdinalIgnoreCase))
        {
            var items = part.ToList();
            lines.AddRange(items.Select(r => new object?[]
            {
                r.InvNo, Day(r.InvDate), r.InvType, r.PartyCode, r.PartyName, r.ScrapName, r.Uom, r.Rate, r.Qty,
                r.TotalAmount, r.Cancelled ? "Yes" : "No"
            }));
            lines.Add(Total($"Total of {part.Key}", items, onlyCancelled));
        }
        if (rows.Count > 0) lines.Add(Total("GRAND TOTAL", rows, onlyCancelled));

        var bytes = SetupExcelDocument.Generate(
            "Sales Transaction",
            new[]
            {
                "Invoice No", "Invoice Date", "Invoice Type", "Customer ID", "Customer Name", "Scrap Name", "UOM",
                "Rate", "Quantity", "Total Amount", "Cancelled"
            },
            lines);
        return File(bytes, ExcelType, "SalesTransaction.xlsx");
    }

    // A total line of the export, as on screen: cancelled invoices are added only when only they are
    // listed, and quantities of different units are not added.
    private static object?[] Total(string label, IReadOnlyCollection<SalesTransactionRow> items, bool onlyCancelled)
    {
        var added = items.Where(r => onlyCancelled || !r.Cancelled).ToList();
        var units = added.Select(r => r.Uom.ToUpperInvariant()).Distinct().Count();
        if (added.Count < items.Count) label += " (cancelled not included)";
        return new object?[]
        {
            null, null, null, null, null, label, null, null, units > 1 ? null : added.Sum(r => r.Qty),
            added.Sum(r => r.TotalAmount), null
        };
    }

    private static DateTime Year(DateTime? date) =>
        date ?? throw new BusinessRuleException("Financial year is required.");

    private static string Day(DateTime date) => date.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);
}
