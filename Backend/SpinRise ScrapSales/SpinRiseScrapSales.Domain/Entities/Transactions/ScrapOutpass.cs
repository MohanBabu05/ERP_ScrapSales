namespace SpinRiseScrapSales.Domain.Entities.Transactions
{
    // Scrap Sales > Transactions > Scrap OutPass (ig_woutpasshd / ig_woutpassdt). Property names are
    // the columns of the KSP_SpinRiseScrapSales_Outpass_* result sets.

    public class OutpassSetup
    {
        public List<CodeName> Areas { get; set; } = new();
        public List<CodeName> Carriers { get; set; } = new();
        /// <summary>Weighbridge difference allowed without a warning, % of the weighbridge weight.</summary>
        public decimal WbTolerancePer { get; set; } = 1;
    }

    /// <summary>A quantity of one scrap type of an invoice.</summary>
    public class OutpassLine
    {
        public int Sno { get; set; }
        public string InvType { get; set; } = string.Empty;
        public string InvNo { get; set; } = string.Empty;
        public string PrintedNo { get; set; } = string.Empty;
        public string PartyName { get; set; } = string.Empty;
        public string ScrapCode { get; set; } = string.Empty;
        public string ScrapName { get; set; } = string.Empty;
        public string Uom { get; set; } = string.Empty;
        public decimal Qty { get; set; }
    }

    /// <summary>An invoice that can go on an OutPass, with its lines.</summary>
    public class OutpassInvoice
    {
        public string InvType { get; set; } = string.Empty;
        public string InvNo { get; set; } = string.Empty;
        public string PrintedNo { get; set; } = string.Empty;
        public string PartyName { get; set; } = string.Empty;
        public string AreaCode { get; set; } = string.Empty;
        public string CarrierCode { get; set; } = string.Empty;
        public string VehicleNo { get; set; } = string.Empty;
        public List<OutpassLine> Lines { get; set; } = new();
    }

    public class OutpassListRow
    {
        public string DocNo { get; set; } = string.Empty;
        public DateTime DocDate { get; set; }
        public DateTime? InvDate { get; set; }
        public string Destination { get; set; } = string.Empty;
        public string VehicleNo { get; set; } = string.Empty;
        public string CarrierName { get; set; } = string.Empty;
        /// <summary>The quantities per unit, e.g. "351.700 KGS, 31.600 NOS".</summary>
        public string Quantity { get; set; } = string.Empty;
        public string Invoices { get; set; } = string.Empty;
    }

    public class OutpassInput
    {
        public string DocNo { get; set; } = string.Empty;
        public DateTime? DocDate { get; set; }
        public DateTime? InvDate { get; set; }
        public string AreaCode { get; set; } = string.Empty;
        public string CarrierCode { get; set; } = string.Empty;
        public string VehicleNo { get; set; } = string.Empty;
        /// <summary>HH:mm</summary>
        public string RemovalTime { get; set; } = string.Empty;
        public string DriverName { get; set; } = string.Empty;
        public string PhoneNo { get; set; } = string.Empty;
        public decimal? WbNetWt { get; set; }
    }

    public class OutpassRecord : OutpassInput
    {
        public string Destination { get; set; } = string.Empty;
        public List<OutpassLine> Lines { get; set; } = new();
    }
}
