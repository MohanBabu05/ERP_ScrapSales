namespace SpinRiseScrapSales.Domain.Entities.Reports
{
    /// <summary>One row of the Sales Summary (KSP_SpinRiseScrapSales_Report_SalesSummary).</summary>
    public class SalesSummaryRow
    {
        public string Code { get; set; } = string.Empty;    // Party / Scrap Type / HSN ID
        public string Name { get; set; } = string.Empty;
        public string Extra { get; set; } = string.Empty;   // Party: GST Number; else UOM
        public decimal? GstPer { get; set; }                // Tax / HSN only
        public int Invoices { get; set; }
        public decimal Qty { get; set; }
        /// <summary>Qty by unit: quantities of different units are never added.</summary>
        public List<SalesSummaryQuantity> Quantities { get; set; } = new();
        public decimal Taxable { get; set; }
        public decimal Cgst { get; set; }
        public decimal Sgst { get; set; }
        public decimal Igst { get; set; }
        public decimal Tcs { get; set; }
        public decimal Others { get; set; }
        public decimal Total { get; set; }
        public decimal? InvoiceAmount { get; set; }         // Party only: includes round-off
    }

    /// <summary>The quantity of a summary row in one unit (second result set).</summary>
    public class SalesSummaryQuantity
    {
        public string Code { get; set; } = string.Empty;
        public string Extra { get; set; } = string.Empty;
        public decimal? GstPer { get; set; }
        public string Uom { get; set; } = string.Empty;
        public decimal Qty { get; set; }
    }
}
