namespace SpinRiseScrapSales.Domain.Entities.Transactions
{
    // Scrap Sales > Transactions > Scrap Invoice (IG_WINVHD / IG_WINVDT). Property names are the
    // columns of the KSP_SpinRiseScrapSales_Invoice_* result sets.

    /// <summary>Parameter values the entry screen follows.</summary>
    public class InvoiceParameter
    {
        public bool Defined { get; set; }
        public bool InvNoEditable { get; set; }
        public bool EInvoice { get; set; }
        public string DivisionGstState { get; set; } = string.Empty;
    }

    public class CodeName
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
    }

    /// <summary>A scrap type with the Scrap Rate of the invoice month.</summary>
    public class InvoiceScrapType : CodeName
    {
        public string Uom { get; set; } = string.Empty;
        public string Hsn { get; set; } = string.Empty;
        public bool HasRate { get; set; }
        public decimal Rate { get; set; }
        public string GstId { get; set; } = string.Empty;
        public bool TaxInclusive { get; set; }
        public decimal TcsPer { get; set; }
        /// <summary>The scrap type's GST % on the invoice date; null when neither rate nor tax gives one.</summary>
        public decimal? GstPer { get; set; }
    }

    /// <summary>An invoice type with the one GST % it bills (null = not restricted).</summary>
    public class InvoiceTypeOption : CodeName
    {
        public decimal? GstRate { get; set; }
        public decimal? IgstRate { get; set; }
    }

    public class GstOption : CodeName
    {
        public decimal Per { get; set; }
    }

    public class InvoiceCustomer : CodeName
    {
        public string GstinNo { get; set; } = string.Empty;
        public string GstStateCode { get; set; } = string.Empty;
        public string SuppType { get; set; } = "R";
        public string Pan { get; set; } = string.Empty;
        public string AreaCode { get; set; } = string.Empty;
        public string CarrierCode { get; set; } = string.Empty;
    }

    public class InvoiceDeliveryAddress
    {
        public string DelCode { get; set; } = string.Empty;
        public string CompanyName { get; set; } = string.Empty;
        public string Add1 { get; set; } = string.Empty;
        public string Add2 { get; set; } = string.Empty;
        public string Add3 { get; set; } = string.Empty;
        public string City { get; set; } = string.Empty;
        public string GstStateCode { get; set; } = string.Empty;
        public string GstinNo { get; set; } = string.Empty;
    }

    /// <summary>Everything the entry screen picks from.</summary>
    public class InvoiceSetup
    {
        public InvoiceParameter Parameter { get; set; } = new();
        public List<InvoiceTypeOption> InvoiceTypes { get; set; } = new();
        public List<CodeName> Areas { get; set; } = new();
        public List<CodeName> Carriers { get; set; } = new();
        public List<CodeName> Banks { get; set; } = new();
        public List<InvoiceScrapType> ScrapTypes { get; set; } = new();
        public List<GstOption> GstIds { get; set; } = new();
        public List<InvoiceCustomer> Customers { get; set; } = new();
    }

    public class InvoiceListRow
    {
        public string InvType { get; set; } = string.Empty;
        public string InvNo { get; set; } = string.Empty;
        /// <summary>The serial as printed, e.g. SS/00051/25-26.</summary>
        public string PrintedNo { get; set; } = string.Empty;
        public DateTime InvDate { get; set; }
        public string PartyCode { get; set; } = string.Empty;
        public string PartyName { get; set; } = string.Empty;
        public decimal TotalAmount { get; set; }
        public bool IsCancelled { get; set; }
        public bool IsApproved { get; set; }
        public bool HasOutpass { get; set; }
        public bool HasIrn { get; set; }
        public bool IsPrinted { get; set; }
    }

    /// <summary>The entry fields the user sends (Add, Modify and the calculation).</summary>
    public class InvoiceInput
    {
        public string InvType { get; set; } = string.Empty;
        public string InvNo { get; set; } = string.Empty;
        public DateTime? InvDate { get; set; }
        public string PartyCode { get; set; } = string.Empty;
        public string DelCode { get; set; } = string.Empty;
        public string AreaCode { get; set; } = string.Empty;
        public string PayMode { get; set; } = string.Empty;
        public string BankCode { get; set; } = string.Empty;
        public string CarrierCode { get; set; } = string.Empty;
        public string VehicleNo { get; set; } = string.Empty;
        public string LrNo { get; set; } = string.Empty;
        public DateTime? LrDate { get; set; }
        public DateTime? DelDate { get; set; }
        public DateTime? PoDate { get; set; }
        public string PrepTime { get; set; } = string.Empty;
        public string RemTime { get; set; } = string.Empty;
        public string ConsAdd1 { get; set; } = string.Empty;
        public string ConsAdd2 { get; set; } = string.Empty;
        public string ConsAdd3 { get; set; } = string.Empty;
        public string ConsAdd4 { get; set; } = string.Empty;
        public string BagsDetails { get; set; } = string.Empty;
        public string Remarks { get; set; } = string.Empty;
        public string Rcm { get; set; } = "N";
        public string ServiceInvoice { get; set; } = "N";
        public decimal PackCharge { get; set; }
    }

    /// <summary>A stored invoice with its state.</summary>
    public class InvoiceRecord : InvoiceInput
    {
        public string PrintedNo { get; set; } = string.Empty;
        public string PartyName { get; set; } = string.Empty;
        public string GstinNo { get; set; } = string.Empty;
        public string AreaName { get; set; } = string.Empty;
        public bool IsPrinted { get; set; }
        /// <summary>The invoice is of the current GST month.</summary>
        public bool SameMonth { get; set; }
        public bool CanDelete { get; set; }
        public decimal MaterialValue { get; set; }
        public decimal TaxableValue { get; set; }
        public decimal Cgst { get; set; }
        public decimal Sgst { get; set; }
        public decimal Igst { get; set; }
        public decimal Tax { get; set; }
        public decimal Tcs { get; set; }
        public decimal Others { get; set; }
        public decimal RoundOff { get; set; }
        public decimal TotalAmount { get; set; }
        public string IrnNo { get; set; } = string.Empty;
        public string CancelRemarks { get; set; } = string.Empty;
        public DateTime? CancelDate { get; set; }
        public bool IsCancelled { get; set; }
        public bool IsApproved { get; set; }
        public bool HasOutpass { get; set; }
        public bool HasIrn { get; set; }
        public bool CanModify { get; set; }
        public bool CanCancel { get; set; }
        public List<InvoiceLine> Lines { get; set; } = new();
    }

    public class InvoiceLine
    {
        public int Sno { get; set; }
        public string ScrapCode { get; set; } = string.Empty;
        public string ScrapName { get; set; } = string.Empty;
        public string Uom { get; set; } = string.Empty;
        public string Hsn { get; set; } = string.Empty;
        public decimal Qty { get; set; }
        /// <summary>The rate as entered (with tax for a Tax Inclusive rate).</summary>
        public decimal Rate { get; set; }
        public decimal StoredRate { get; set; }
        public bool TaxInclusive { get; set; }
        public bool HasRate { get; set; }
        public string GstId { get; set; } = string.Empty;
        public decimal GstPer { get; set; }
        public decimal MaterialValue { get; set; }
        public decimal PackingCharges { get; set; }
        public decimal Others { get; set; }
        public decimal TaxableValue { get; set; }
        public decimal CgstPer { get; set; }
        public decimal Cgst { get; set; }
        public decimal SgstPer { get; set; }
        public decimal Sgst { get; set; }
        public decimal IgstPer { get; set; }
        public decimal Igst { get; set; }
        public decimal TcsPer { get; set; }
        public decimal Tcs { get; set; }
        public decimal TotalAmount { get; set; }
        /// <summary>Why the line cannot be saved; blank when it can.</summary>
        public string Problem { get; set; } = string.Empty;
    }

    /// <summary>Totals and lines of a calculation or a save.</summary>
    public class InvoiceCalculation
    {
        /// <summary>The stored values of an unchanged invoice are shown, not a recalculation.</summary>
        public bool StoredValues { get; set; }
        public string InvNo { get; set; } = string.Empty;
        public string InvType { get; set; } = string.Empty;
        public DateTime InvDate { get; set; }
        public bool InterState { get; set; }
        public string SupplyState { get; set; } = string.Empty;
        public string EInvoiceCategory { get; set; } = string.Empty;
        public decimal MaterialValue { get; set; }
        public decimal PackingCharges { get; set; }
        public decimal TaxableValue { get; set; }
        public decimal Cgst { get; set; }
        public decimal Sgst { get; set; }
        public decimal Igst { get; set; }
        public decimal Tax { get; set; }
        public decimal Tcs { get; set; }
        public decimal Others { get; set; }
        public decimal RoundOff { get; set; }
        public decimal TotalAmount { get; set; }
        public List<InvoiceLine> Lines { get; set; } = new();
    }
}
