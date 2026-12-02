using System.Globalization;
using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Application.DTOs.Transactions;
using SpinRiseScrapSales.Application.Interfaces.Transactions;
using SpinRiseScrapSales.Infrastructure.Reports;

namespace SpinRiseScrapSales.Api.Controllers;

// Scrap Sales > Transactions menu (ModuleMenu group "Transactions": Scrap Invoice, Scrap OutPass).
// Every Transactions screen's actions go in this controller; its DTOs, services and
// repositories live in the "Transactions" folder of each project.
// fromDate / toDate of the lists are the login financial year.
[Route("api/v1/scrap-sales/transactions")]
public class TransactionsController : ScrapScreenController
{
    private readonly ITransactionsService _service;

    public TransactionsController(ITransactionsService service)
    {
        _service = service;
    }

    // ------------- Scrap Invoice (scinvoice) -------------

    [HttpGet("invoice/setup")]
    public async Task<IActionResult> GetInvoiceSetup([FromQuery] DateTime? date) =>
        OkResponse(await _service.GetInvoiceSetupAsync(CurrentDivCode(), date));

    [HttpGet("invoice/delivery-addresses")]
    public async Task<IActionResult> GetDeliveryAddresses([FromQuery] string? slCode) =>
        OkResponse(await _service.GetDeliveryAddressesAsync(slCode));

    [HttpGet("invoice/next-number")]
    public async Task<IActionResult> GetNextInvoiceNo([FromQuery] string? invType, [FromQuery] DateTime? date) =>
        OkResponse<object>(new { invNo = await _service.GetNextInvoiceNoAsync(CurrentDivCode(), invType, date) });

    [HttpGet("invoice")]
    public async Task<IActionResult> GetInvoices([FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate) =>
        OkResponse(await _service.GetInvoicesAsync(CurrentDivCode(), fromDate, toDate));

    [HttpGet("invoice/{invType}/{invNo}")]
    public async Task<IActionResult> GetInvoice(string invType, string invNo) =>
        OkResponse(await _service.GetInvoiceAsync(CurrentDivCode(), invType, invNo));

    // The figures the screen shows are the ones Save stores: the same procedure, writing nothing.
    [HttpPost("invoice/calculate")]
    public async Task<IActionResult> CalculateInvoice([FromBody] InvoiceSaveRequest request) =>
        OkResponse(await _service.CalculateInvoiceAsync(request, CurrentContext()));

    [HttpPost("invoice")]
    public async Task<IActionResult> AddInvoice([FromBody] InvoiceSaveRequest request) =>
        OkResponse(await _service.AddInvoiceAsync(request, CurrentContext()));

    [HttpPut("invoice/{invType}/{invNo}")]
    public async Task<IActionResult> UpdateInvoice(string invType, string invNo, [FromBody] InvoiceSaveRequest request) =>
        OkResponse(await _service.UpdateInvoiceAsync(invType, invNo, request, CurrentContext()));

    [HttpDelete("invoice/{invType}/{invNo}")]
    public async Task<IActionResult> DeleteInvoice(string invType, string invNo)
    {
        await _service.DeleteInvoiceAsync(invType, invNo, CurrentContext());
        return OkResponse<object>(new { invNo });
    }

    [HttpPost("invoice/{invType}/{invNo}/cancel")]
    public async Task<IActionResult> CancelInvoice(string invType, string invNo, [FromBody] InvoiceCancelRequest request)
    {
        await _service.CancelInvoiceAsync(invType, invNo, request, CurrentContext());
        return OkResponse<object>(new { invNo });
    }

    // Called after the invoice is printed (Transactions or Reports): a printed invoice cannot be deleted.
    [HttpPost("invoice/{invType}/{invNo}/printed")]
    public async Task<IActionResult> MarkInvoicePrinted(string invType, string invNo, [FromQuery] string? toInvNo)
    {
        await _service.MarkInvoicePrintedAsync(CurrentDivCode(), invType, invNo, toInvNo);
        return OkResponse<object>(new { invNo });
    }

    // The list as the screen shows it (its search applied), keyed "type/number".
    [HttpPost("invoice/export")]
    public async Task<IActionResult> ExportInvoices([FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate,
        [FromBody] ExportRequest request)
    {
        var rows = Pick(await _service.GetInvoicesAsync(CurrentDivCode(), fromDate, toDate), request,
            r => $"{r.InvType}/{r.InvNo}");
        var bytes = SetupExcelDocument.Generate(
            "Scrap Invoice",
            new[] { "Invoice Serial", "Invoice No", "Invoice Date", "Invoice Type", "Customer ID", "Customer Name", "Invoice Amount", "Status" },
            rows.Select(r => new object?[]
            {
                r.PrintedNo, r.InvNo, Day(r.InvDate), r.InvType, r.PartyCode, r.PartyName, r.TotalAmount,
                r.IsCancelled ? "Cancelled" : r.IsApproved ? "Approved" : r.HasIrn ? "E-Invoiced" : r.HasOutpass ? "OutPass" : "Open"
            }));
        return File(bytes, ExcelType, "ScrapInvoice.xlsx");
    }

    // ------------- Scrap OutPass (mnuoutpass) -------------

    [HttpGet("outpass/setup")]
    public async Task<IActionResult> GetOutpassSetup() => OkResponse(await _service.GetOutpassSetupAsync(CurrentDivCode()));

    [HttpGet("outpass/invoices")]
    public async Task<IActionResult> GetOutpassInvoices([FromQuery] DateTime? invDate, [FromQuery] string? docNo,
        [FromQuery] DateTime? docDate) =>
        OkResponse(await _service.GetOutpassInvoicesAsync(CurrentDivCode(), invDate, docNo, docDate));

    [HttpGet("outpass")]
    public async Task<IActionResult> GetOutpasses([FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate) =>
        OkResponse(await _service.GetOutpassesAsync(CurrentDivCode(), fromDate, toDate));

    // An OutPass is identified by its number and date (the number restarts every year).
    [HttpGet("outpass/{docNo}/{docDate}")]
    public async Task<IActionResult> GetOutpass(string docNo, DateTime docDate) =>
        OkResponse(await _service.GetOutpassAsync(CurrentDivCode(), docNo, docDate));

    [HttpPost("outpass")]
    public async Task<IActionResult> AddOutpass([FromBody] OutpassSaveRequest request) =>
        OkResponse<object>(new { docNo = await _service.AddOutpassAsync(request, CurrentContext()) });

    [HttpPut("outpass/{docNo}/{docDate}")]
    public async Task<IActionResult> UpdateOutpass(string docNo, DateTime docDate, [FromBody] OutpassSaveRequest request)
    {
        await _service.UpdateOutpassAsync(docNo, docDate, request, CurrentContext());
        return OkResponse<object>(new { docNo });
    }

    [HttpDelete("outpass/{docNo}/{docDate}")]
    public async Task<IActionResult> DeleteOutpass(string docNo, DateTime docDate)
    {
        await _service.DeleteOutpassAsync(CurrentDivCode(), docNo, docDate);
        return OkResponse<object>(new { docNo });
    }

    // The list as the screen shows it, keyed "number/yyyy-MM-dd".
    [HttpPost("outpass/export")]
    public async Task<IActionResult> ExportOutpasses([FromQuery] DateTime? fromDate, [FromQuery] DateTime? toDate,
        [FromBody] ExportRequest request)
    {
        var rows = Pick(await _service.GetOutpassesAsync(CurrentDivCode(), fromDate, toDate), request,
            r => $"{r.DocNo}/{r.DocDate:yyyy-MM-dd}");
        var bytes = SetupExcelDocument.Generate(
            "Scrap OutPass",
            new[] { "OutPass No", "OutPass Date", "Invoice Date", "Invoices", "Destination", "Vehicle No", "Carrier", "Quantity" },
            rows.Select(r => new object?[]
            {
                r.DocNo, Day(r.DocDate), r.InvDate is { } d ? Day(d) : null, r.Invoices, r.Destination, r.VehicleNo,
                r.CarrierName, r.Quantity
            }));
        return File(bytes, ExcelType, "ScrapOutPass.xlsx");
    }

    private static string Day(DateTime date) => date.ToString("dd-MMM-yyyy", CultureInfo.InvariantCulture);
}
