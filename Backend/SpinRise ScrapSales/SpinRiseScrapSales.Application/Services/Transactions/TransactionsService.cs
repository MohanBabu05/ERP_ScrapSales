using System.Globalization;
using System.Xml.Linq;
using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.DTOs.Transactions;
using SpinRiseScrapSales.Application.Interfaces.Transactions;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Entities.Transactions;
using SpinRiseScrapSales.Domain.Interfaces.Transactions;

namespace SpinRiseScrapSales.Application.Services.Transactions
{
    // Scrap Sales > Transactions (Scrap Invoice, Scrap OutPass). The business rules, the calculation
    // and the accounts posting are in the KSP_SpinRiseScrapSales_Invoice_* / _Outpass_* procedures;
    // here a value that a procedure parameter would silently cut or round is refused.
    public class TransactionsService : ITransactionsService
    {
        private const decimal MaxAmount = 99999999.99m;
        private readonly ITransactionsRepository _repository;

        public TransactionsService(ITransactionsRepository repository)
        {
            _repository = repository;
        }

        // ------------- Scrap Invoice -------------

        public Task<InvoiceSetup> GetInvoiceSetupAsync(string divCode, DateTime? invDate) =>
            _repository.GetInvoiceSetupAsync(Division(divCode), Required(invDate, "Invoice Date"));

        public Task<IEnumerable<InvoiceDeliveryAddress>> GetDeliveryAddressesAsync(string? slCode) =>
            _repository.GetDeliveryAddressesAsync(Key(slCode, "Customer", 7));

        public Task<string> GetNextInvoiceNoAsync(string divCode, string? invType, DateTime? invDate) =>
            _repository.GetNextInvoiceNoAsync(Division(divCode), Key(invType, "Invoice Type", 2), Required(invDate, "Invoice Date"));

        public Task<IEnumerable<InvoiceListRow>> GetInvoicesAsync(string divCode, DateTime? fromDate, DateTime? toDate) =>
            _repository.GetInvoicesAsync(Division(divCode), Required(fromDate, "Financial year"), Required(toDate, "Financial year"));

        public async Task<InvoiceRecord> GetInvoiceAsync(string divCode, string invType, string invNo) =>
            await _repository.GetInvoiceAsync(Division(divCode), Key(invType, "Invoice Type", 2), Key(invNo, "Invoice No", 8))
            ?? throw new NotFoundException("Invoice not found.");

        public Task<InvoiceCalculation> CalculateInvoiceAsync(InvoiceSaveRequest request, SetupContext ctx) =>
            SaveAsync("CALC", request, ctx);

        public Task<InvoiceCalculation> AddInvoiceAsync(InvoiceSaveRequest request, SetupContext ctx) =>
            SaveAsync("ADD", request, ctx);

        public Task<InvoiceCalculation> UpdateInvoiceAsync(string invType, string invNo, InvoiceSaveRequest request, SetupContext ctx)
        {
            request.InvType = Key(invType, "Invoice Type", 2);
            request.InvNo = Key(invNo, "Invoice No", 8);
            return SaveAsync("EDIT", request, ctx);
        }

        public Task DeleteInvoiceAsync(string invType, string invNo, SetupContext ctx)
        {
            Division(ctx.DivCode);
            return _repository.DeleteInvoiceAsync(Key(invType, "Invoice Type", 2), Key(invNo, "Invoice No", 8), ctx);
        }

        public Task CancelInvoiceAsync(string invType, string invNo, InvoiceCancelRequest request, SetupContext ctx)
        {
            Division(ctx.DivCode);
            return _repository.CancelInvoiceAsync(Key(invType, "Invoice Type", 2), Key(invNo, "Invoice No", 8),
                request.Remarks.Trim(), ctx);
        }

        public Task MarkInvoicePrintedAsync(string divCode, string invType, string invNo, string? toInvNo)
        {
            if (string.IsNullOrWhiteSpace(invType) || invType.Trim().Length > 2 || string.IsNullOrWhiteSpace(invNo)
                || invNo.Trim().Length > 8 || (toInvNo?.Trim().Length ?? 0) > 8)
                throw new BusinessRuleException("Invalid invoice.");
            return _repository.MarkInvoicesPrintedAsync(Division(divCode), invType.Trim().ToUpperInvariant(), invNo.Trim(),
                toInvNo?.Trim());
        }

        private Task<InvoiceCalculation> SaveAsync(string action, InvoiceSaveRequest r, SetupContext ctx)
        {
            Division(ctx.DivCode);
            r.InvType = Short(r.InvType, "Invoice Type", 2);
            r.InvNo = Short(r.InvNo, "Invoice No", 8);
            r.PartyCode = Short(r.PartyCode, "Customer", 7);
            r.DelCode = Short(r.DelCode, "Delivery Address", 12);
            r.AreaCode = Short(r.AreaCode, "Despatch To", 4);
            r.PayMode = Short(r.PayMode, "Payment Mode", 1);
            r.BankCode = Short(r.BankCode, "Bank", 4);
            r.CarrierCode = Short(r.CarrierCode, "Carrier", 3);
            r.Rcm = Short(r.Rcm, "Reverse Charge", 1);
            r.ServiceInvoice = Short(r.ServiceInvoice, "Service Invoice", 1);
            r.VehicleNo = Text(r.VehicleNo, "Vehicle No", 15);
            r.LrNo = Text(r.LrNo, "LR No", 20);
            r.PrepTime = Text(r.PrepTime, "Preparation Time", 8);
            r.RemTime = Text(r.RemTime, "Removal Time", 8);
            r.ConsAdd1 = Text(r.ConsAdd1, "Consignee Address 1", 30);
            r.ConsAdd2 = Text(r.ConsAdd2, "Consignee Address 2", 30);
            r.ConsAdd3 = Text(r.ConsAdd3, "Consignee City", 30);
            r.ConsAdd4 = Text(r.ConsAdd4, "Consignee Address 3", 30);
            r.BagsDetails = Text(r.BagsDetails, "Bags Details", 25);
            r.Remarks = Text(r.Remarks, "Remarks", 50);
            Number(r.PackCharge, "Packing Charges", 2, 9999999.99m);

            var lines = new XElement("Lines", (r.Lines ?? new()).Select((line, i) =>
            {
                var at = $"Line {i + 1}: ";
                var element = new XElement("L", new XAttribute("S", i + 1),
                    new XAttribute("Code", Short(line.ScrapCode, at + "Scrap Type", 6)),
                    new XAttribute("GstId", Short(line.GstId, at + "GST ID", 3)));
                Add(element, "Qty", line.Qty, at + "Quantity", 3, 999999999.999m);
                Add(element, "Rate", line.Rate, at + "Rate", 3, 9999999.999m);
                Add(element, "Others", line.Others, at + "Others", 2, 9999999.99m);
                return element;
            }));

            return _repository.SaveInvoiceAsync(action, r, lines.ToString(SaveOptions.DisableFormatting), ctx);
        }

        // ------------- Scrap OutPass -------------

        public Task<OutpassSetup> GetOutpassSetupAsync(string divCode) => _repository.GetOutpassSetupAsync(Division(divCode));

        public Task<IEnumerable<OutpassInvoice>> GetOutpassInvoicesAsync(string divCode, DateTime? invDate, string? docNo,
            DateTime? docDate) =>
            _repository.GetOutpassInvoicesAsync(Division(divCode), Required(invDate, "Invoice Date"),
                string.IsNullOrWhiteSpace(docNo) ? null : Key(docNo, "OutPass No", 8), docDate);

        public Task<IEnumerable<OutpassListRow>> GetOutpassesAsync(string divCode, DateTime? fromDate, DateTime? toDate) =>
            _repository.GetOutpassesAsync(Division(divCode), Required(fromDate, "Financial year"), Required(toDate, "Financial year"));

        public async Task<OutpassRecord> GetOutpassAsync(string divCode, string docNo, DateTime? docDate) =>
            await _repository.GetOutpassAsync(Division(divCode), Key(docNo, "OutPass No", 8), Required(docDate, "OutPass Date"))
            ?? throw new NotFoundException("OutPass not found.");

        public Task<string> AddOutpassAsync(OutpassSaveRequest request, SetupContext ctx)
        {
            request.DocNo = string.Empty;
            return SaveOutpassAsync(true, request, ctx);
        }

        public Task UpdateOutpassAsync(string docNo, DateTime? docDate, OutpassSaveRequest request, SetupContext ctx)
        {
            request.DocNo = Key(docNo, "OutPass No", 8);
            request.DocDate = Required(docDate, "OutPass Date");
            return SaveOutpassAsync(false, request, ctx);
        }

        public Task DeleteOutpassAsync(string divCode, string docNo, DateTime? docDate) =>
            _repository.DeleteOutpassAsync(Division(divCode), Key(docNo, "OutPass No", 8), Required(docDate, "OutPass Date"));

        private Task<string> SaveOutpassAsync(bool isNew, OutpassSaveRequest r, SetupContext ctx)
        {
            Division(ctx.DivCode);
            r.AreaCode = Short(r.AreaCode, "Area", 4);
            r.CarrierCode = Short(r.CarrierCode, "Carrier", 3);
            r.VehicleNo = Text(r.VehicleNo, "Vehicle No", 15);
            r.RemovalTime = Text(r.RemovalTime, "Removal Time", 5);
            r.DriverName = Text(r.DriverName, "Driver Name", 50);
            r.PhoneNo = Text(r.PhoneNo, "Phone No", 15);
            if (r.WbNetWt is { } weight) Number(weight, "Weighbridge Net Weight", 3, 999999.999m);

            var invoices = new XElement("Invoices", (r.Invoices ?? new()).Select(i => new XElement("I",
                new XAttribute("Type", Key(i.InvType, "Invoice Type", 2)),
                new XAttribute("No", Key(i.InvNo, "Invoice No", 8)))));

            return _repository.SaveOutpassAsync(isNew, r, invoices.ToString(SaveOptions.DisableFormatting), ctx);
        }

        // ------------- Checks -------------

        // An over-long code would be cut to another record's inside a procedure.
        private static string Short(string? value, string label, int length)
        {
            var text = (value ?? string.Empty).Trim().ToUpperInvariant();
            if (text.Length > length) throw new BusinessRuleException($"Invalid {label}.");
            return text;
        }

        private static string Key(string? value, string label, int length)
        {
            var text = Short(value, label, length);
            if (text.Length == 0) throw new BusinessRuleException($"{label} is required.");
            return text;
        }

        private static string Text(string? value, string label, int length)
        {
            var text = (value ?? string.Empty).Trim();
            if (text.Length > length) throw new BusinessRuleException($"{label} cannot exceed {length} characters.");
            return text;
        }

        private static void Number(decimal value, string label, int decimals, decimal max = MaxAmount)
        {
            if (value < 0) throw new BusinessRuleException($"{label} cannot be negative.");
            if (value > max) throw new BusinessRuleException($"{label} is too large.");
            if (Math.Round(value, decimals) != value)
                throw new BusinessRuleException($"{label} can have up to {decimals} decimals.");
        }

        private static void Add(XElement element, string name, decimal? value, string label, int decimals, decimal max)
        {
            if (value is not { } number) return;
            Number(number, label, decimals, max);
            element.Add(new XAttribute(name, number.ToString(CultureInfo.InvariantCulture)));
        }

        private static DateTime Required(DateTime? date, string label) =>
            date?.Date ?? throw new BusinessRuleException($"{label} is required.");

        private static string Division(string divCode) => Key(divCode, "Division", 2);
    }
}
