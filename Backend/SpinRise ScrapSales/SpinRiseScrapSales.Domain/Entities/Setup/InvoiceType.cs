namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Scrap Sales > Setup > Invoice Type — one row of dbo.IG_INVTYPE (legacy VB6 InvType.frm), per division.
    // Property names are the KSP_SpinRiseScrapSales_InvoiceType_* parameter / column alias names.
    public class InvoiceType
    {
        // Invoice Specifications
        public string Code { get; set; } = string.Empty;          // INV_TYPE VARCHAR(2)
        public string Description { get; set; } = string.Empty;   // DESCRIPTION VARCHAR(50)
        public string InvCat { get; set; } = string.Empty;        // INV_CAT: D / E / C / T / P / J
        public string CexRefCy { get; set; } = string.Empty;      // -> IG_CEXINVTYPE
        public string CexRefCsy { get; set; } = string.Empty;
        public string CexRefNcsy { get; set; } = string.Empty;
        public int? DocNoGrp { get; set; }
        public int? CexNoGrp { get; set; }
        public string DivGrp { get; set; } = string.Empty;
        public int TcCode { get; set; }                           // TC_CODE DECIMAL(2,0) -> fa_tcmas
        public string TcName { get; set; } = string.Empty;
        public string Declaration { get; set; } = string.Empty;   // VARCHAR(300)

        // Yes / No choices
        public string FinalInvoice { get; set; } = "N";
        public string FaTransfer { get; set; } = "N";
        public string Duty { get; set; } = "N";
        public string Cess { get; set; } = "N";
        public string Tax { get; set; } = "N";
        public string Charity { get; set; } = "N";
        public string EduCess { get; set; } = "N";
        public string HsCess { get; set; } = "N";
        public string HandlingCharges { get; set; } = "N";
        public string ZeroAcceptFlg { get; set; } = "N";

        // FA Related Details — GL accounts (fa_glmas)
        public string SaleAcL { get; set; } = string.Empty;
        public string SaleAcIs { get; set; } = string.Empty;
        public string CgstAc { get; set; } = string.Empty;
        public string SgstAc { get; set; } = string.Empty;
        public string IgstAc { get; set; } = string.Empty;
        public string TcsAc { get; set; } = string.Empty;
        public string EConTcsAc { get; set; } = string.Empty;
        public string HsOnTcsAc { get; set; } = string.Empty;
        public string PackingChargesAc { get; set; } = string.Empty;
        public string HandAc { get; set; } = string.Empty;
        public string AdjustmentAc { get; set; } = string.Empty;
        public string ItAc { get; set; } = string.Empty;
        public string ItscAc { get; set; } = string.Empty;
        public string FreightAc { get; set; } = string.Empty;
        public string InsAc { get; set; } = string.Empty;
        public string RndoffAc { get; set; } = string.Empty;
        public string OthersAc { get; set; } = string.Empty;
        public string TaxAc { get; set; } = string.Empty;
        public string LscAc { get; set; } = string.Empty;
        public string CstAc { get; set; } = string.Empty;
        public string CessAcL { get; set; } = string.Empty;
        public string CessAcIs { get; set; } = string.Empty;
        public string EduCessAc { get; set; } = string.Empty;
        public string HsCessAc { get; set; } = string.Empty;
        public string BedAcL { get; set; } = string.Empty;
        public string BedAcIs { get; set; } = string.Empty;
        public string AedAcL { get; set; } = string.Empty;
        public string AedAcIs { get; set; } = string.Empty;
        public string CharityAcL { get; set; } = string.Empty;
        public string CharityAcIs { get; set; } = string.Empty;
        public string Are1Ac { get; set; } = string.Empty;
        public string Are1RgAc { get; set; } = string.Empty;

        public string UserId { get; set; } = string.Empty;
        public DateTime? EntDate { get; set; }
    }
}
