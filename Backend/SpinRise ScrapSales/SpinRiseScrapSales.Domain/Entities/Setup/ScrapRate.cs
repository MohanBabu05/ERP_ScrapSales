namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Scrap Sales > Setup > Scrap Rate — one row of dbo.IG_SCRAPRATE (legacy VB6 srate.frm), per division.
    // Key: divcode + ScrapType + FromYearMon + ToYearMon.
    public class ScrapRate
    {
        public string ScrapType { get; set; } = string.Empty;    // scrtyp -> ig_scraptype
        public string ScrapName { get; set; } = string.Empty;    // ig_scraptype.scrdesc
        public string Uom { get; set; } = string.Empty;          // ig_scraptype.uom
        public int FromYearMon { get; set; }                     // from_yearmon DECIMAL(6,0) YYYYMM
        public int ToYearMon { get; set; }                       // to_yearmon   DECIMAL(6,0) YYYYMM
        public decimal Rate { get; set; }                        // rate DECIMAL(11,2)
        public string GstId { get; set; } = string.Empty;        // Gst_ID -> ig_tax.TAX_CODE
        public string GstName { get; set; } = string.Empty;
        public decimal StPer { get; set; }                       // st_per (GST %, from the GST ID)
        public string TaxIncl { get; set; } = "N";               // tax_incl Y / N
        public decimal ScPer { get; set; }
        public decimal BedPer { get; set; }
        public decimal ItPer { get; set; }
        public decimal ItscPer { get; set; }
        public decimal EduCessPer { get; set; }
        public decimal CessPer { get; set; }                     // cess_per DECIMAL(5,0)
        public decimal HscCessPer { get; set; }
        public decimal TcsPer { get; set; }
        public decimal EConTcsPer { get; set; }
        public decimal HsOnTcsPer { get; set; }
    }
}
