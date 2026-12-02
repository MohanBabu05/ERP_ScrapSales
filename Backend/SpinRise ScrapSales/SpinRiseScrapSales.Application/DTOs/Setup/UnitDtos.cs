using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.Setup
{
    // Scrap Sales > Setup > Unit — dbo.ig_PackType (business logic from VB6 Unit.frm).
    // Lengths are the live JAT column widths: PACK_TYPE CHAR(1), DESCRIPTION VARCHAR(25).
    // Validation and messages follow Spinrise's Stores Inventory Setup > Unit (StoreUnitDtos.cs).
    public class UnitDto
    {
        public string Code { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string UserId { get; set; } = string.Empty;
        public DateTime? EntDate { get; set; }
    }

    public class CreateUnitRequest
    {
        [Required(ErrorMessage = "Unit ID is required.")]
        [MaxLength(1, ErrorMessage = "Unit ID cannot exceed 1 character.")]
        public string Code { get; set; } = string.Empty;

        [Required(ErrorMessage = "Unit Name is required.")]
        [MaxLength(25, ErrorMessage = "Unit Name cannot exceed 25 characters.")]
        public string Description { get; set; } = string.Empty;
    }

    // Code is absent: it is the natural key and immutable.
    public class UpdateUnitRequest
    {
        [Required(ErrorMessage = "Unit Name is required.")]
        [MaxLength(25, ErrorMessage = "Unit Name cannot exceed 25 characters.")]
        public string Description { get; set; } = string.Empty;
    }
}
