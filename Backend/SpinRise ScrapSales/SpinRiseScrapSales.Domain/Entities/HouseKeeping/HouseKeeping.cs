namespace SpinRiseScrapSales.Domain.Entities.HouseKeeping
{
    // Scrap Sales > House Keeping > Parameter — the division's row of dbo.ig_wparam.
    // Property names are the columns of KSP_SpinRiseScrapSales_Parameter_Get / parameters of _Save.
    public class ScrapParameter
    {
        public string InvNoEdit { get; set; } = "N";
        public int AssessableRound { get; set; }
        public int TaxRound { get; set; }
        public int CgstRound { get; set; }
        public int SgstRound { get; set; }
        public int IgstRound { get; set; }
        public int TcsRound { get; set; }
        public int InvoiceTotalRound { get; set; }
        public string TaxAddForTcs { get; set; } = "N";
        public string TaxIncludesTcs { get; set; } = "N";
        public string PackingForTax { get; set; } = "N";
        public string PackingForTcs { get; set; } = "N";
        public string EInvoice { get; set; } = "N";
        public string EInvoiceUrl { get; set; } = string.Empty;
        /// <summary>TCS % for a buyer without PAN; blank = 5.</summary>
        public decimal? TcsPerNoPan { get; set; }
        public string OthersForTax { get; set; } = "N";
        public string StockCheck { get; set; } = "N";
        /// <summary>Weighbridge difference allowed without a warning, %; blank = 1.</summary>
        public decimal? WbTolerancePer { get; set; }
    }

    // House Keeping > Processing Date — a checked date and its financial year.
    public class ProcessingDateInfo
    {
        public DateTime ProcessingDate { get; set; }
        public DateTime YearFrom { get; set; }
        public DateTime YearTo { get; set; }
    }
}
