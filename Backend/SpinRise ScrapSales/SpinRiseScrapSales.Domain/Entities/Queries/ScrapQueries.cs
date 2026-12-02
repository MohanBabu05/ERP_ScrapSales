namespace SpinRiseScrapSales.Domain.Entities.Queries
{
    // Rows of the Scrap Sales > Queries screens (KSP_SpinRiseScrapSales_Query_*).

    /// <summary>An invoice of Queries > Invoice Details.</summary>
    public class InvoiceQueryRow
    {
        public string InvNo { get; set; } = string.Empty;
        public string InvType { get; set; } = string.Empty;
        /// <summary>The serial as printed, e.g. SS/00051/25-26.</summary>
        public string PrintedNo { get; set; } = string.Empty;
        public DateTime InvDate { get; set; }
        public string PartyCode { get; set; } = string.Empty;
        public string PartyName { get; set; } = string.Empty;
        public List<UomQuantity> Quantities { get; set; } = new();
        public decimal TotalAmount { get; set; }
        public bool Cancelled { get; set; }
    }

    /// <summary>The quantity of an invoice in one unit.</summary>
    public class UomQuantity
    {
        public string InvNo { get; set; } = string.Empty;
        public string Uom { get; set; } = string.Empty;
        public decimal Qty { get; set; }
    }

    /// <summary>A scrap line of the selected invoice.</summary>
    public class InvoiceQueryLine
    {
        public string ScrapCode { get; set; } = string.Empty;
        public string ScrapName { get; set; } = string.Empty;
        public string Uom { get; set; } = string.Empty;
        public string Hsn { get; set; } = string.Empty;
        public decimal Qty { get; set; }
        public decimal Rate { get; set; }
        public decimal Amount { get; set; }              // material value
        public decimal PackingCharges { get; set; }
        public decimal Others { get; set; }
        public decimal CgstPer { get; set; }
        public decimal CgstAmount { get; set; }
        public decimal SgstPer { get; set; }
        public decimal SgstAmount { get; set; }
        public decimal IgstPer { get; set; }
        public decimal IgstAmount { get; set; }
        public decimal TaxableValue { get; set; }
        public decimal TcsAmount { get; set; }
        public decimal RoundOff { get; set; }
        public decimal TotalAmount { get; set; }
    }

    /// <summary>Invoice + scrap type + rate of Queries > Sales Transaction.</summary>
    public class SalesTransactionRow
    {
        public string InvType { get; set; } = string.Empty;
        public string InvNo { get; set; } = string.Empty;
        public DateTime InvDate { get; set; }
        public string PartyCode { get; set; } = string.Empty;
        public string PartyName { get; set; } = string.Empty;
        public string ScrapCode { get; set; } = string.Empty;
        public string ScrapName { get; set; } = string.Empty;
        public string Uom { get; set; } = string.Empty;
        public decimal Rate { get; set; }
        public decimal Qty { get; set; }
        public decimal TotalAmount { get; set; }
        public bool Cancelled { get; set; }
    }
}
