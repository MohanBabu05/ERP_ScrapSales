using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.Setup
{
    // Scrap Sales > Setup > Scrap Rate — dbo.IG_SCRAPRATE (business logic from VB6 srate.frm).
    // Key: Scrap Type + From Year-Month + To Year-Month (locked on Modify; in the route on Modify / Delete).
    // GST % (st_per) is not sent: the procedure copies it from the chosen GST ID, as the VB did.
    public class ScrapRateDto : UpdateScrapRateRequest
    {
        /// <summary>Row label: "S00001 (202704-202803)".</summary>
        public string Code { get; set; } = string.Empty;
        public string ScrapType { get; set; } = string.Empty;
        public string ScrapName { get; set; } = string.Empty;
        public string Uom { get; set; } = string.Empty;
        public int FromYearMon { get; set; }
        public int ToYearMon { get; set; }
        public string GstName { get; set; } = string.Empty;
        public decimal StPer { get; set; }
    }

    public class UpdateScrapRateRequest
    {
        [Range(0.01, 999999999.99, ErrorMessage = "Rate is required.")]
        public decimal Rate { get; set; }

        // Required by the procedure, except on Modify of an old rate saved without a GST ID.
        [MaxLength(3)]
        public string GstId { get; set; } = string.Empty;

        [RegularExpression("^[YNyn]$", ErrorMessage = "Tax Inclusive is required.")]
        public string TaxIncl { get; set; } = "N";

        [Range(0, 999.99, ErrorMessage = "TCS % must be between 0 and 999.99.")]
        public decimal TcsPer { get; set; }

        // The pre-GST levies of the VB grid (SC, BED, IT, IT SC, Edu. Cess, Cess, HS Cess, EC / HS on TCS)
        // are not on the screen: the customer does not use them (27-Nov-2026). Add saves them as 0;
        // Modify keeps the stored values (ScrapRateService.UpdateAsync).
    }

    public class CreateScrapRateRequest : UpdateScrapRateRequest
    {
        [Required(ErrorMessage = "Scrap Type is required.")]
        [MaxLength(10)]
        public string ScrapType { get; set; } = string.Empty;

        [Range(190001, 299912, ErrorMessage = "From Year-Month must be in YYYYMM format.")]
        public int FromYearMon { get; set; }

        [Range(190001, 299912, ErrorMessage = "To Year-Month must be in YYYYMM format.")]
        public int ToYearMon { get; set; }
    }
}
