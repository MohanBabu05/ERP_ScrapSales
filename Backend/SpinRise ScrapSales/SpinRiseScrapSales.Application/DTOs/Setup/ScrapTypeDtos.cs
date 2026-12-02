using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.Setup
{
    // Scrap Sales > Setup > Scrap Type — dbo.ig_scraptype (business logic from VB6 State.frm).
    // The Scrap Type ID is generated on Add (S + 5 digits per division), so there is no Create-only field.
    public class ScrapTypeDto
    {
        public string Code { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string Uom { get; set; } = string.Empty;
        public string UomName { get; set; } = string.Empty;
        public decimal Rate { get; set; }
        public string TaxCode { get; set; } = string.Empty;
        public string TaxName { get; set; } = string.Empty;
        public int? FromYearMon { get; set; }
        public int? ToYearMon { get; set; }
        public string Hsn { get; set; } = string.Empty;
        public string HsnName { get; set; } = string.Empty;
    }

    public class SaveScrapTypeRequest
    {
        [Required(ErrorMessage = "Scrap Name is required.")]
        [MaxLength(50, ErrorMessage = "Scrap Name cannot exceed 50 characters.")]
        public string Description { get; set; } = string.Empty;

        [Required(ErrorMessage = "UOM is required.")]
        [MaxLength(5)]
        public string Uom { get; set; } = string.Empty;

        [Range(0, 99999999999.99, ErrorMessage = "Rate cannot be negative.")]
        public decimal Rate { get; set; }

        [MaxLength(3)]
        public string? TaxCode { get; set; }

        [Range(0, 299912, ErrorMessage = "From Year-Month must be in YYYYMM format.")]
        public int? FromYearMon { get; set; }

        [Range(0, 299912, ErrorMessage = "To Year-Month must be in YYYYMM format.")]
        public int? ToYearMon { get; set; }

        [Required(ErrorMessage = "HSN ID is required.")]
        [RegularExpression(@"^\s*(\d{6}|\d{8})\s*$", ErrorMessage = "HSN ID should be 6 or 8 digits.")]
        public string Hsn { get; set; } = string.Empty;
    }
}
