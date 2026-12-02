using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.HouseKeeping
{
    // What the Parameter screen sends on Add and Modify. The same rules are checked again by
    // KSP_SpinRiseScrapSales_Parameter_Save.
    public class ParameterRequest
    {
        private const string Flag = "^[YyNn]$";
        private const string Rounding = "Rounding must be 0, 1 or 2 decimal places.";

        [Required(ErrorMessage = "Select Yes or No for Invoice No Editable.")]
        [RegularExpression(Flag, ErrorMessage = "Select Yes or No for Invoice No Editable.")]
        public string InvNoEdit { get; set; } = string.Empty;

        [Required(ErrorMessage = Rounding), Range(0, 2, ErrorMessage = Rounding)] public int? AssessableRound { get; set; }
        [Required(ErrorMessage = Rounding), Range(0, 2, ErrorMessage = Rounding)] public int? TaxRound { get; set; }
        [Required(ErrorMessage = Rounding), Range(0, 2, ErrorMessage = Rounding)] public int? CgstRound { get; set; }
        [Required(ErrorMessage = Rounding), Range(0, 2, ErrorMessage = Rounding)] public int? SgstRound { get; set; }
        [Required(ErrorMessage = Rounding), Range(0, 2, ErrorMessage = Rounding)] public int? IgstRound { get; set; }
        [Required(ErrorMessage = Rounding), Range(0, 2, ErrorMessage = Rounding)] public int? TcsRound { get; set; }
        [Required(ErrorMessage = Rounding), Range(0, 2, ErrorMessage = Rounding)] public int? InvoiceTotalRound { get; set; }

        [Required(ErrorMessage = "Select Yes or No for Tax Amount to be Added for TCS.")]
        [RegularExpression(Flag, ErrorMessage = "Select Yes or No for Tax Amount to be Added for TCS.")]
        public string TaxAddForTcs { get; set; } = string.Empty;

        [Required(ErrorMessage = "Select Yes or No for Tax Amount Includes TCS Amount.")]
        [RegularExpression(Flag, ErrorMessage = "Select Yes or No for Tax Amount Includes TCS Amount.")]
        public string TaxIncludesTcs { get; set; } = string.Empty;

        [Required(ErrorMessage = "Select Yes or No for Packing Charges Added for Tax.")]
        [RegularExpression(Flag, ErrorMessage = "Select Yes or No for Packing Charges Added for Tax.")]
        public string PackingForTax { get; set; } = string.Empty;

        [Required(ErrorMessage = "Select Yes or No for Packing Charges Added for TCS.")]
        [RegularExpression(Flag, ErrorMessage = "Select Yes or No for Packing Charges Added for TCS.")]
        public string PackingForTcs { get; set; } = string.Empty;

        [Required(ErrorMessage = "Select Yes or No for E-Invoice.")]
        [RegularExpression(Flag, ErrorMessage = "Select Yes or No for E-Invoice.")]
        public string EInvoice { get; set; } = string.Empty;

        // Spaces around the address do not count towards its length.
        [MaxLength(100, ErrorMessage = "E-Invoice URL cannot exceed 100 characters.")]
        public string? EInvoiceUrl { get => _eInvoiceUrl; set => _eInvoiceUrl = value?.Trim(); }

        private string? _eInvoiceUrl;

        [Range(0, 100, ErrorMessage = "TCS % for a buyer without PAN must be between 0 and 100.")]
        public decimal? TcsPerNoPan { get; set; }

        // Blank = leave the stored value.
        [RegularExpression(Flag, ErrorMessage = "Select Yes or No for Others Added for Tax.")]
        public string? OthersForTax { get; set; }

        [RegularExpression(Flag, ErrorMessage = "Select Yes or No for Check Scrap Stock.")]
        public string? StockCheck { get; set; }

        [Range(0, 100, ErrorMessage = "Weighbridge Tolerance % must be between 0 and 100.")]
        public decimal? WbTolerancePer { get; set; }
    }
}
