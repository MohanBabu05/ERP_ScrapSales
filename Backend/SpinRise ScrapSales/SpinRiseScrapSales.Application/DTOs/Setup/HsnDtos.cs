using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.Setup
{
    // Scrap Sales > Setup > HSN — dbo.ig_hsncode (business logic from VB6 HSN.frm).
    // code VARCHAR(8): 6 or 8 digits; description VARCHAR(50).
    public class HsnDto
    {
        public string Code { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public bool IsActive { get; set; }
    }

    public class UpdateHsnRequest
    {
        [Required(ErrorMessage = "HSN Description is required.")]
        [MaxLength(50, ErrorMessage = "HSN Description cannot exceed 50 characters.")]
        public string Description { get; set; } = string.Empty;

        public bool IsActive { get; set; } = true;
    }

    public class CreateHsnRequest : UpdateHsnRequest
    {
        [Required(ErrorMessage = "HSN ID is required.")]
        [RegularExpression(@"^\s*(\d{6}|\d{8})\s*$", ErrorMessage = "HSN ID should be 6 or 8 digits.")]
        public string Code { get; set; } = string.Empty;
    }
}
