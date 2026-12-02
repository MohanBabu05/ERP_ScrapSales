namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Pieces every Scrap Sales Setup master shares.

    /// <summary>Who is saving and from where: written to the audit / USER_ID columns the procedures fill.</summary>
    public class SetupContext
    {
        public string UserId { get; set; } = string.Empty;   // VB usrid
        public string DivCode { get; set; } = string.Empty;  // VB divcode
        public string? Ip { get; set; }                      // VB IPAddress
        public string? Host { get; set; }                    // VB iphost
    }

    /// <summary>Result row of every KSP_SpinRiseScrapSales_*_Delete: DELETED / NOTFOUND / BLOCKED (+ Message).</summary>
    public class SetupDeleteResult
    {
        public string Status { get; set; } = string.Empty;
        public string? Message { get; set; }
    }

    /// <summary>A dropdown row that also carries a percentage (Tax lookup: ST_PER).</summary>
    public class TaxLookupItem
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public decimal TaxPer { get; set; }
    }
}
