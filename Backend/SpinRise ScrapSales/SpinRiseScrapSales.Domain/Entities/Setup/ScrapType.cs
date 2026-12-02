namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Scrap Sales > Setup > Scrap Type — one row of dbo.ig_scraptype (legacy VB6 State.frm), per division.
    public class ScrapType
    {
        public string Code { get; set; } = string.Empty;         // scrtyp VARCHAR(10): S + 5 digits, generated
        public string Description { get; set; } = string.Empty;  // scrdesc VARCHAR(50)
        public string Uom { get; set; } = string.Empty;          // uom -> IN_UNIT.UNITCODE
        public string UomName { get; set; } = string.Empty;
        public decimal Rate { get; set; }                        // scrate DECIMAL(13,2)
        public string TaxCode { get; set; } = string.Empty;      // tax -> ig_tax.TAX_CODE ('0' = none)
        public string TaxName { get; set; } = string.Empty;
        public int? FromYearMon { get; set; }                    // from_yearmon YYYYMM (blank = none)
        public int? ToYearMon { get; set; }                      // to_yearmon   YYYYMM (blank = none)
        public string Hsn { get; set; } = string.Empty;          // HSN -> ig_hsncode.code
        public string HsnName { get; set; } = string.Empty;
    }
}
