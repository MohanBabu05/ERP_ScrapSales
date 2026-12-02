using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.Setup
{
    // Scrap Sales > Setup > Tax — dbo.ig_tax (business logic from VB6 Taxcode.frm; the procedures are
    // Spinrise PO's Tax Master ones). Fields, widths and messages follow Spinrise's PO Setup > Tax screen.
    public class TaxDto
    {
        public string Code { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;   // Tax Name
        public string Abbreviation { get; set; } = string.Empty;
        public string StatusOfTaxPer { get; set; } = "Y";         // Y / N
        public decimal TaxPer { get; set; }
        public decimal? Itc { get; set; }
        public string ItcExclude { get; set; } = "N";             // Y / N
        public decimal? SurchargePer { get; set; }
        public string? ItcGlCode { get; set; }
        public string? CgstGlCode { get; set; }
        public string? SgstGlCode { get; set; }
        public string? IgstGlCode { get; set; }
        public DateTime? EffFromDate { get; set; }
        public DateTime? EffToDate { get; set; }
        public string? RcmCgstGlCode { get; set; }
        public string? RcmSgstGlCode { get; set; }
        public string? RcmIgstGlCode { get; set; }
        public bool IsActive { get; set; }
    }

    /// <summary>Fields saved on Add and on Modify (the Tax ID is locked on Modify).</summary>
    public class UpdateTaxRequest
    {
        [Required(ErrorMessage = "Tax Name is required.")]
        [MaxLength(25, ErrorMessage = "Tax Name cannot exceed 25 characters.")]
        public string Description { get; set; } = string.Empty;

        [Required(ErrorMessage = "Abbreviation is required.")]
        [MaxLength(5, ErrorMessage = "Abbreviation cannot exceed 5 characters.")]
        public string Abbreviation { get; set; } = string.Empty;

        [RegularExpression("^[YNyn]$", ErrorMessage = "Status of Tax % is required.")]
        public string StatusOfTaxPer { get; set; } = "Y";

        [Range(0, 999.99, ErrorMessage = "Tax % must be between 0 and 999.99.")]
        public decimal TaxPer { get; set; }

        [Range(0, 999.99, ErrorMessage = "ITC must be between 0 and 999.99.")]
        public decimal? Itc { get; set; }

        [RegularExpression("^[YNyn]$", ErrorMessage = "ITC Exclude is required.")]
        public string ItcExclude { get; set; } = "N";

        [Range(0, 999.99, ErrorMessage = "Surcharge % must be between 0 and 999.99.")]
        public decimal? SurchargePer { get; set; }

        [MaxLength(6)] public string? ItcGlCode { get; set; }
        [MaxLength(6)] public string? CgstGlCode { get; set; }
        [MaxLength(6)] public string? SgstGlCode { get; set; }
        [MaxLength(6)] public string? IgstGlCode { get; set; }

        [Required(ErrorMessage = "Effective From Date is required.")]
        public DateTime? EffFromDate { get; set; }

        public DateTime? EffToDate { get; set; }

        [MaxLength(15)] public string? RcmCgstGlCode { get; set; }
        [MaxLength(15)] public string? RcmSgstGlCode { get; set; }
        [MaxLength(15)] public string? RcmIgstGlCode { get; set; }

        public bool IsActive { get; set; } = true;
    }

    public class CreateTaxRequest : UpdateTaxRequest
    {
        [Required(ErrorMessage = "Tax ID is required.")]
        [MaxLength(3, ErrorMessage = "Tax ID cannot exceed 3 characters.")]
        public string Code { get; set; } = string.Empty;
    }

    /// <summary>A Tax dropdown option with its GST % (Scrap Rate copies it into GST %).</summary>
    public class TaxLookupDto : LookupOptionDto
    {
        public decimal TaxPer { get; set; }
    }
}
