namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Scrap Sales > Setup > Unit — one row of dbo.ig_PackType (legacy VB6 Unit.frm).
    public class Unit
    {
        public string Code { get; set; } = string.Empty;          // PACK_TYPE  CHAR(1)
        public string Description { get; set; } = string.Empty;   // DESCRIPTION VARCHAR(25)
        public string UserId { get; set; } = string.Empty;        // USER_ID    VARCHAR(5)
        public DateTime? EntDate { get; set; }                    // ENTDATE
    }

    // Result row of KSP_SpinRiseScrapSales_Unit_Delete: DELETED / NOTFOUND / BLOCKED.
    public class UnitDeleteResult
    {
        public string Status { get; set; } = string.Empty;
        public string? Message { get; set; }
    }
}
