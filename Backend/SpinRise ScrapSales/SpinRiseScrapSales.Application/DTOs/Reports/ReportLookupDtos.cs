namespace SpinRiseScrapSales.Application.DTOs.Reports
{
    /// <summary>A code + name dropdown option of the Reports screen.</summary>
    public class ReportOptionDto
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
    }

    /// <summary>Division print name and unit name (report headings).</summary>
    public class ReportDivisionHeaderDto
    {
        public string PrintName { get; set; } = string.Empty;
        public string UnitName { get; set; } = string.Empty;
    }

    /// <summary>An invoice option (invoice number dropdowns).</summary>
    public class ReportInvoiceDto
    {
        public string InvNo { get; set; } = string.Empty;
        public string PrintedNo { get; set; } = string.Empty;
        public DateTime InvDate { get; set; }
        public string? PartyCode { get; set; }
        public string? PartyName { get; set; }
        public decimal? TotalAmount { get; set; }
        public bool Cancelled { get; set; }
    }
}
