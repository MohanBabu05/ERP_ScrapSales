using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.Setup
{
    // Scrap Sales > Setup > Invoice Type — dbo.IG_INVTYPE (business logic from VB6 InvType.frm).
    // The required-field rules of the VB Save are checked here for the common cases and in full by
    // KSP_SpinRiseScrapSales_InvoiceType_Add / _Update (account existence, IG_PARAM division group).
    public class InvoiceTypeDto : UpdateInvoiceTypeRequest
    {
        public string Code { get; set; } = string.Empty;
        public string TcName { get; set; } = string.Empty;
        public string UserId { get; set; } = string.Empty;
        public DateTime? EntDate { get; set; }
    }

    /// <summary>Every field except the Invoice Type ID (locked on Modify).</summary>
    public class UpdateInvoiceTypeRequest
    {
        // Invoice Specifications
        [Required(ErrorMessage = "Invoice Type Name is required.")]
        [MaxLength(50, ErrorMessage = "Invoice Type Name cannot exceed 50 characters.")]
        public string Description { get; set; } = string.Empty;

        [Required(ErrorMessage = "Invoice Category is required.")]
        [RegularExpression("^[DECTPJdectpj]$", ErrorMessage = "Invoice Category is required.")]
        public string InvCat { get; set; } = string.Empty;

        [MaxLength(2)] public string CexRefCy { get; set; } = string.Empty;
        [MaxLength(2)] public string CexRefCsy { get; set; } = string.Empty;
        [MaxLength(2)] public string CexRefNcsy { get; set; } = string.Empty;

        [Required(ErrorMessage = "Document No. Group is required.")]
        public int? DocNoGrp { get; set; }

        [Required(ErrorMessage = "CEX Document No. Group is required.")]
        public int? CexNoGrp { get; set; }

        [MaxLength(2, ErrorMessage = "Division Document No. Group cannot exceed 2 characters.")]
        public string DivGrp { get; set; } = string.Empty;

        [Range(0, 99, ErrorMessage = "Transaction ID must be between 0 and 99.")]
        public int TcCode { get; set; }

        [MaxLength(300, ErrorMessage = "Declaration cannot exceed 300 characters.")]
        public string Declaration { get; set; } = string.Empty;

        // Yes / No choices (VB combos)
        [RegularExpression("^[YNyn]$", ErrorMessage = "Final Invoice is required.")] public string FinalInvoice { get; set; } = "N";
        [RegularExpression("^[YNyn]$", ErrorMessage = "FA Transfer is required.")] public string FaTransfer { get; set; } = "N";
        [RegularExpression("^[YNyn]$", ErrorMessage = "Duty is required.")] public string Duty { get; set; } = "N";
        [RegularExpression("^[YNyn]$", ErrorMessage = "Cess is required.")] public string Cess { get; set; } = "N";
        [RegularExpression("^[YNyn]$", ErrorMessage = "Tax is required.")] public string Tax { get; set; } = "N";
        [RegularExpression("^[YNyn]$", ErrorMessage = "Charity is required.")] public string Charity { get; set; } = "N";
        [RegularExpression("^[YNyn]$", ErrorMessage = "Edu. Cess is required.")] public string EduCess { get; set; } = "N";
        [RegularExpression("^[YNyn]$", ErrorMessage = "HS Cess is required.")] public string HsCess { get; set; } = "N";
        [RegularExpression("^[YNyn]$", ErrorMessage = "Handling Charges is required.")] public string HandlingCharges { get; set; } = "N";
        [RegularExpression("^[YNyn]$", ErrorMessage = "Zero Value allowed for Invoice is required.")] public string ZeroAcceptFlg { get; set; } = "N";

        // FA Related Details — GL accounts (fa_glmas.glcode)
        [MaxLength(10)] public string SaleAcL { get; set; } = string.Empty;
        [MaxLength(10)] public string SaleAcIs { get; set; } = string.Empty;
        [Required(ErrorMessage = "CGST A/c is required.")][MaxLength(10)] public string CgstAc { get; set; } = string.Empty;
        [Required(ErrorMessage = "SGST A/c is required.")][MaxLength(10)] public string SgstAc { get; set; } = string.Empty;
        [Required(ErrorMessage = "IGST A/c is required.")][MaxLength(10)] public string IgstAc { get; set; } = string.Empty;
        [MaxLength(10)] public string TcsAc { get; set; } = string.Empty;
        [MaxLength(10)] public string EConTcsAc { get; set; } = string.Empty;
        [MaxLength(10)] public string HsOnTcsAc { get; set; } = string.Empty;
        [MaxLength(10)] public string PackingChargesAc { get; set; } = string.Empty;
        [MaxLength(10)] public string HandAc { get; set; } = string.Empty;
        [MaxLength(10)] public string AdjustmentAc { get; set; } = string.Empty;
        [MaxLength(10)] public string ItAc { get; set; } = string.Empty;
        [MaxLength(10)] public string ItscAc { get; set; } = string.Empty;
        [MaxLength(6)] public string FreightAc { get; set; } = string.Empty;
        [MaxLength(6)] public string InsAc { get; set; } = string.Empty;
        [MaxLength(6)] public string RndoffAc { get; set; } = string.Empty;
        [MaxLength(6)] public string OthersAc { get; set; } = string.Empty;
        [MaxLength(6)] public string TaxAc { get; set; } = string.Empty;
        [MaxLength(6)] public string LscAc { get; set; } = string.Empty;
        [MaxLength(6)] public string CstAc { get; set; } = string.Empty;
        [MaxLength(6)] public string CessAcL { get; set; } = string.Empty;
        [MaxLength(6)] public string CessAcIs { get; set; } = string.Empty;
        [MaxLength(10)] public string EduCessAc { get; set; } = string.Empty;
        [MaxLength(10)] public string HsCessAc { get; set; } = string.Empty;
        [MaxLength(6)] public string BedAcL { get; set; } = string.Empty;
        [MaxLength(6)] public string BedAcIs { get; set; } = string.Empty;
        [MaxLength(6)] public string AedAcL { get; set; } = string.Empty;
        [MaxLength(6)] public string AedAcIs { get; set; } = string.Empty;
        [MaxLength(6)] public string CharityAcL { get; set; } = string.Empty;
        [MaxLength(6)] public string CharityAcIs { get; set; } = string.Empty;
        [MaxLength(6)] public string Are1Ac { get; set; } = string.Empty;
        [MaxLength(6)] public string Are1RgAc { get; set; } = string.Empty;
    }

    public class CreateInvoiceTypeRequest : UpdateInvoiceTypeRequest
    {
        [Required(ErrorMessage = "Invoice Type ID is required.")]
        [MaxLength(2, ErrorMessage = "Invoice Type ID cannot exceed 2 characters.")]
        public string Code { get; set; } = string.Empty;
    }
}
