namespace SpinRiseScrapSales.Domain.Entities.Master
{
    // Scrap Sales > Masters > Customer — one sub-ledger of dbo.FA_SLMAS (shared with Financial
    // Accounting) whose ID starts with a scrap party type (MasterLen.PTYPE_SCRAP). Key: SlCode.
    // Property names are the columns KSP_SpinRiseScrapSales_CustomerMaster_GetList returns.
    public class Customer
    {
        public string SlCode { get; set; } = string.Empty;         // slcode: party type + letter + 4 digits
        public string PartyTypeCode { get; set; } = string.Empty;  // prtytyp
        public string PartyTypeName { get; set; } = string.Empty;
        public string CustomerName { get; set; } = string.Empty;   // slname
        public string Abbr { get; set; } = string.Empty;
        public string CustomerType { get; set; } = string.Empty;   // PARTY_TYPE -> IG_CUSTTYPE
        public string CustomerTypeName { get; set; } = string.Empty;
        public string SupplierType { get; set; } = string.Empty;   // supptype: R / U
        public string Pan { get; set; } = string.Empty;
        public string GstinNo { get; set; } = string.Empty;
        public string GstStateCode { get; set; } = string.Empty;   // from the City's State
        public bool Active { get; set; } = true;                   // ISACTIVE

        public string Add1 { get; set; } = string.Empty;
        public string Add2 { get; set; } = string.Empty;
        public string Add3 { get; set; } = string.Empty;
        public string AreaCode { get; set; } = string.Empty;       // areacode -> IG_AREA ("City ID")
        public string City { get; set; } = string.Empty;
        public string StateName { get; set; } = string.Empty;
        public string CountryName { get; set; } = string.Empty;
        public string Pin { get; set; } = string.Empty;

        public string Phone1 { get; set; } = string.Empty;
        public string Phone2 { get; set; } = string.Empty;
        public string Email { get; set; } = string.Empty;
        public string Email2 { get; set; } = string.Empty;
        public string WebSite { get; set; } = string.Empty;
        public string Telegram { get; set; } = string.Empty;
        public string ContactPerson { get; set; } = string.Empty;
        public string Designation { get; set; } = string.Empty;
        public string ContactPhone { get; set; } = string.Empty;
        public string Fax { get; set; } = string.Empty;

        public string Agent1 { get; set; } = string.Empty;         // BRCODE
        public string Agent1Name { get; set; } = string.Empty;
        public string Agent2 { get; set; } = string.Empty;         // AGENT_CODE
        public string Agent2Name { get; set; } = string.Empty;
        public string CarrierCode { get; set; } = string.Empty;
        public string CarrierName { get; set; } = string.Empty;
        public string PaymentTerms { get; set; } = string.Empty;
        public int? CreditDays { get; set; }
        public decimal? CreditLimit { get; set; }                  // set by Financial Accounting; shown only

        // Shown in the Excel export only.
        public string UamNo { get; set; } = string.Empty;
        public string EnterpriseType { get; set; } = string.Empty;
        public string GroupCode { get; set; } = string.Empty;

        /// <summary>True when sales, stores or account records use the customer (the name is then locked).</summary>
        public bool HasTransactions { get; set; }
    }

    /// <summary>A dropdown row of the Customer screen; the City list also carries State, Country and GST State ID.</summary>
    public class CustomerLookupItem
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string? StateName { get; set; }
        public string? CountryName { get; set; }
        public string? GstStateCode { get; set; }
    }
}
