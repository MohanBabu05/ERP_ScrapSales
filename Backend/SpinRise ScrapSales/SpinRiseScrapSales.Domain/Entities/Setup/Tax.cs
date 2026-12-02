namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Scrap Sales > Setup > Tax — one row of dbo.ig_tax (legacy VB6 Taxcode.frm), as returned by
    // Spinrise's ksp_PO_GetTaxMasterList (the PO Tax Master procedures are reused as they are).
    public class Tax
    {
        public string TaxCode { get; set; } = string.Empty;          // TAX_CODE VARCHAR(3)
        public string TaxName { get; set; } = string.Empty;          // DESCRIPTION VARCHAR(25)
        public string Abbreviation { get; set; } = string.Empty;     // ABBR VARCHAR(5)
        public bool StatusOfTaxPercent { get; set; }                 // TAXSTATUS Y / N
        public decimal TaxPercent { get; set; }                      // ST_PER DECIMAL(5,2)
        public decimal? Itc { get; set; }                            // ITCPER
        public bool ItcExclude { get; set; }                         // ITCTAXSTATUS = 'N'
        public decimal? SurchargePercent { get; set; }               // SC_PER
        public string? ItcGlCode { get; set; }
        public string? CgstGlCode { get; set; }
        public string? SgstGlCode { get; set; }
        public string? IgstGlCode { get; set; }
        public DateTime? EffectiveFromDate { get; set; }             // efffromdt
        public DateTime? EffectiveToDate { get; set; }               // efftodate
        public string? RcmCgstGlCode { get; set; }
        public string? RcmSgstGlCode { get; set; }
        public string? RcmIgstGlCode { get; set; }
        public bool IsActive { get; set; }                           // active Y / N
    }

    // One GL account (fa_glmas) for the account dropdowns — ksp_PO_GetGLCodeLookup.
    public class GlLookupItem
    {
        public string GlCode { get; set; } = string.Empty;
        public string GlHead { get; set; } = string.Empty;
    }
}
