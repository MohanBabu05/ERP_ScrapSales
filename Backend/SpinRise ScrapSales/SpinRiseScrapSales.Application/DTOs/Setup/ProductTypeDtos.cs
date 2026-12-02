using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.Setup
{
    // Scrap Sales > Setup > Product Type — dbo.ig_producttype (business logic from VB6 Producttype.frm).
    // Lengths are the live JAT column widths: PRODUCT_TYPE VARCHAR(2), DESCRIPTION VARCHAR(45),
    // NOTIFY_CODE VARCHAR(2), TCS_PER DECIMAL(5,0). Category C/N/S and Blended Y/N are the VB combo lists.
    // Validation and messages follow Spinrise's Setup screens.
    public class ProductTypeDto
    {
        public string Code { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string ProductCat { get; set; } = string.Empty;
        public string Blended { get; set; } = string.Empty;
        public string NotifyCode { get; set; } = string.Empty;
        public string NotifyName { get; set; } = string.Empty;
        public int TcsPer { get; set; }
        public string UserId { get; set; } = string.Empty;
        public DateTime? EntDate { get; set; }
    }

    public class CreateProductTypeRequest
    {
        [Required(ErrorMessage = "Product Type ID is required.")]
        [MaxLength(2, ErrorMessage = "Product Type ID cannot exceed 2 characters.")]
        public string Code { get; set; } = string.Empty;

        [Required(ErrorMessage = "Product Type Name is required.")]
        [MaxLength(45, ErrorMessage = "Product Type Name cannot exceed 45 characters.")]
        public string Description { get; set; } = string.Empty;

        [Required(ErrorMessage = "Product Category is required.")]
        [RegularExpression("^[CNScns]$", ErrorMessage = "Product Category is required.")]
        public string ProductCat { get; set; } = string.Empty;

        [Required(ErrorMessage = "Blended is required.")]
        [RegularExpression("^[YNyn]$", ErrorMessage = "Blended is required.")]
        public string Blended { get; set; } = string.Empty;

        [Required(ErrorMessage = "Notify is required.")]
        [MaxLength(2, ErrorMessage = "Notify is required.")]
        public string NotifyCode { get; set; } = string.Empty;

        [Range(0, 99, ErrorMessage = "TCS % must be less than 100.")]
        public int TcsPer { get; set; }
    }

    // Code and Description are absent: VB locks both on Modify.
    public class UpdateProductTypeRequest
    {
        [Required(ErrorMessage = "Product Category is required.")]
        [RegularExpression("^[CNScns]$", ErrorMessage = "Product Category is required.")]
        public string ProductCat { get; set; } = string.Empty;

        [Required(ErrorMessage = "Blended is required.")]
        [RegularExpression("^[YNyn]$", ErrorMessage = "Blended is required.")]
        public string Blended { get; set; } = string.Empty;

        [Required(ErrorMessage = "Notify is required.")]
        [MaxLength(2, ErrorMessage = "Notify is required.")]
        public string NotifyCode { get; set; } = string.Empty;

        [Range(0, 99, ErrorMessage = "TCS % must be less than 100.")]
        public int TcsPer { get; set; }
    }

    /// <summary>One dropdown option (Code / Name).</summary>
    public class LookupOptionDto
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        /// <summary>Customer lists only: R = Registered, U = Unregistered.</summary>
        public string? SuppType { get; set; }
    }
}
