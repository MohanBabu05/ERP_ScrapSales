namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Scrap Sales > Setup > Invoice Group — one row of dbo.IG_CEXINVTYPE (legacy VB6 cexInvType.frm), per division.
    public class InvoiceGroup
    {
        public string Code { get; set; } = string.Empty;         // CEX_INVTYPE VARCHAR(2)
        public string Description { get; set; } = string.Empty;  // DESCRIPTION VARCHAR(50)
        public string ProductCat { get; set; } = string.Empty;   // PRODUCT_CAT CHAR(1): C / N / S / A
        public string UserId { get; set; } = string.Empty;
        public DateTime? EntDate { get; set; }
    }
}
