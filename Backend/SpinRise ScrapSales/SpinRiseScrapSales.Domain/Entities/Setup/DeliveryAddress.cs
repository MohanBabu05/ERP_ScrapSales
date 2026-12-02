namespace SpinRiseScrapSales.Domain.Entities.Setup
{
    // Scrap Sales > Setup > Delivery Address — one row of dbo.ig_deladd (legacy VB6 Deladd.frm).
    // Shared by every division. Key: SlCode + DelCode.
    public class DeliveryAddress
    {
        public string SlCode { get; set; } = string.Empty;        // slcode -> fa_slmas (customer)
        public string SlName { get; set; } = string.Empty;        // slname (copied from fa_slmas)
        public string DelCode { get; set; } = string.Empty;       // delcode: DA + number, generated
        public string CompanyName { get; set; } = string.Empty;   // cname VARCHAR(70)
        public string Add1 { get; set; } = string.Empty;          // add1-3 VARCHAR(70)
        public string Add2 { get; set; } = string.Empty;
        public string Add3 { get; set; } = string.Empty;
        public string City { get; set; } = string.Empty;          // city VARCHAR(30)
        public string Pin { get; set; } = string.Empty;           // pin "641 663"
        public string Phone { get; set; } = string.Empty;         // Phone VARCHAR(15)
        public string GstStateCode { get; set; } = string.Empty;  // gststatecode -> IG_STATE.gststatecode
        public string GstStateName { get; set; } = string.Empty;
        public string GstinNo { get; set; } = string.Empty;       // gstinno VARCHAR(15)
        public string Pan { get; set; } = string.Empty;           // Pan VARCHAR(10)
    }
}
