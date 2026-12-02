namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Scrap Sales > Setup > Product Type — one row of dbo.ig_producttype (legacy VB6 Producttype.frm).
    public class ProductType
    {
        public string Code { get; set; } = string.Empty;          // PRODUCT_TYPE VARCHAR(2)
        public string Description { get; set; } = string.Empty;   // DESCRIPTION  VARCHAR(45)
        public string ProductCat { get; set; } = string.Empty;    // PRODUCT_CAT  CHAR(1): C / N / S
        public string Blended { get; set; } = string.Empty;       // BLENDED      CHAR(1): Y / N
        public string NotifyCode { get; set; } = string.Empty;    // NOTIFY_CODE  VARCHAR(2) -> ig_notify
        public string NotifyName { get; set; } = string.Empty;    // ig_notify.DESCRIPTION
        public int TcsPer { get; set; }                           // TCS_PER      DECIMAL(5,0)
        public string UserId { get; set; } = string.Empty;
        public DateTime? EntDate { get; set; }
    }

    // Result row of KSP_SpinRiseScrapSales_ProductType_Delete: DELETED / NOTFOUND / BLOCKED.
    public class ProductTypeDeleteResult
    {
        public string Status { get; set; } = string.Empty;
        public string? Message { get; set; }
    }

    // One dropdown row (Code / Name) returned by the Scrap Sales lookup procedures.
    public class LookupItem
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        /// <summary>Customer lists only: R = Registered, U = Unregistered.</summary>
        public string? SuppType { get; set; }
    }
}
