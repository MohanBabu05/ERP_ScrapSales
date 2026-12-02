using System.ComponentModel.DataAnnotations;
using SpinRiseScrapSales.Domain.Entities.Transactions;

namespace SpinRiseScrapSales.Application.DTOs.Transactions
{
    // What the Transactions screens send. The business rules are checked by the
    // KSP_SpinRiseScrapSales_Invoice_* / _Outpass_* procedures.

    /// <summary>A scrap line as typed on the entry screen.</summary>
    public class InvoiceLineRequest
    {
        public string? ScrapCode { get; set; }
        public decimal? Qty { get; set; }
        public decimal? Rate { get; set; }
        public decimal? Others { get; set; }
        /// <summary>Used when the Scrap Rate gives no GST ID.</summary>
        public string? GstId { get; set; }
    }

    public class InvoiceSaveRequest : InvoiceInput
    {
        [MaxLength(200, ErrorMessage = "An invoice can have 200 lines at most.")]
        public List<InvoiceLineRequest> Lines { get; set; } = new();
    }

    public class InvoiceCancelRequest
    {
        [Required(ErrorMessage = "Cancellation Remarks are required.")]
        [MaxLength(100, ErrorMessage = "Cancellation Remarks cannot exceed 100 characters.")]
        public string Remarks { get; set; } = string.Empty;
    }

    public class OutpassInvoiceKey
    {
        public string InvType { get; set; } = string.Empty;
        public string InvNo { get; set; } = string.Empty;
    }

    public class OutpassSaveRequest : OutpassInput
    {
        [MaxLength(500, ErrorMessage = "Too many invoices for one OutPass.")]
        public List<OutpassInvoiceKey> Invoices { get; set; } = new();
    }
}
