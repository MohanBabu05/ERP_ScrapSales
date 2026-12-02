namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Scrap Sales > Setup > HSN — one row of dbo.ig_hsncode (legacy VB6 HSN.frm).
    // The list comes from Spinrise's ksp_invy_Setup_HsnCode_GetList (same table, same columns).
    public class Hsn
    {
        public string Code { get; set; } = string.Empty;         // code VARCHAR(8): 6 or 8 digits
        public string Description { get; set; } = string.Empty;  // description VARCHAR(50)
        public bool IsActive { get; set; }                       // Active / ActiveFlag Y / N
    }
}
