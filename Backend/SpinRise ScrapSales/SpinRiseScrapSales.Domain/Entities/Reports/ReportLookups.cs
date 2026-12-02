namespace SpinRiseScrapSales.Domain.Entities.Reports
{
    // Filter-list rows of the Scrap Sales > Reports screen (KSP_SpinRiseScrapSales_Report_*).

    /// <summary>A code + name dropdown row (invoice type, party, department, scrap type).</summary>
    public class ReportLookupItem
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
    }

    /// <summary>Division print name and unit name for report headings.</summary>
    public class ReportDivisionHeader
    {
        public string PrintName { get; set; } = string.Empty;
        public string UnitName { get; set; } = string.Empty;
    }

    /// <summary>An invoice of one invoice type (Scrap Invoice, Delivery Challan, Covering Letter).</summary>
    public class ReportInvoiceItem
    {
        public string InvNo { get; set; } = string.Empty;
        public string PrintedNo { get; set; } = string.Empty;
        public DateTime InvDate { get; set; }
        public string? PartyCode { get; set; }
        public string? PartyName { get; set; }
        public decimal? TotalAmount { get; set; }
        public string Cancelled { get; set; } = "N";
    }
}
