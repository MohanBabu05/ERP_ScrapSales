using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.Setup
{
    // Scrap Sales > Setup > Invoice Group — dbo.IG_CEXINVTYPE (business logic from VB6 cexInvType.frm).
    // CEX_INVTYPE VARCHAR(2), DESCRIPTION VARCHAR(50), PRODUCT_CAT C / N / S / A (the VB combo).
    public class InvoiceGroupDto
    {
        public string Code { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string ProductCat { get; set; } = string.Empty;
        public string UserId { get; set; } = string.Empty;
        public DateTime? EntDate { get; set; }
    }

    public class UpdateInvoiceGroupRequest
    {
        [Required(ErrorMessage = "Invoice Group Name is required.")]
        [MaxLength(50, ErrorMessage = "Invoice Group Name cannot exceed 50 characters.")]
        public string Description { get; set; } = string.Empty;

        [Required(ErrorMessage = "Product Category is required.")]
        [RegularExpression("^[CNSAcnsa]$", ErrorMessage = "Product Category is required.")]
        public string ProductCat { get; set; } = string.Empty;
    }

    public class CreateInvoiceGroupRequest : UpdateInvoiceGroupRequest
    {
        [Required(ErrorMessage = "Invoice Group ID is required.")]
        [MaxLength(2, ErrorMessage = "Invoice Group ID cannot exceed 2 characters.")]
        public string Code { get; set; } = string.Empty;
    }
}
