using System.ComponentModel.DataAnnotations;
using SpinRiseScrapSales.Domain.Entities.Master;

namespace SpinRiseScrapSales.Application.DTOs.Master
{
    // Scrap Sales > Masters > Customer.
    public class CustomerDto : Customer
    {
        /// <summary>Customer ID (row label).</summary>
        public string Code { get; set; } = string.Empty;
        /// <summary>Customer Name (search / delete prompt).</summary>
        public string Description { get; set; } = string.Empty;
    }

    // What the screen sends on Modify. Required fields and lengths are checked here; the rules that
    // need the database (City, GST Number against State and PAN, repeats, locks) are in
    // KSP_SpinRiseScrapSales_CustomerMaster_Save. State, Country and GST State ID come from the City.
    public class UpdateCustomerRequest
    {
        [Required(ErrorMessage = "Customer Name is required.")]
        [MaxLength(60, ErrorMessage = "Customer Name cannot exceed 60 characters.")]
        public string CustomerName { get; set; } = string.Empty;

        [MaxLength(15, ErrorMessage = "Abbreviation cannot exceed 5 characters.")]
        public string? Abbr { get; set; }

        [MaxLength(2, ErrorMessage = "Invalid Customer Type.")]
        public string? CustomerType { get; set; }

        [Required(ErrorMessage = "Supplier Type is required (Registered or Unregistered).")]
        [RegularExpression("^[RrUu]$", ErrorMessage = "Supplier Type is required (Registered or Unregistered).")]
        public string SupplierType { get; set; } = string.Empty;

        [MaxLength(10, ErrorMessage = "PAN should be 10 characters: 5 letters, 4 digits and 1 letter.")]
        public string? Pan { get; set; }

        [MaxLength(15, ErrorMessage = "GST Number should be 15 characters.")]
        public string? GstinNo { get; set; }

        public bool Active { get; set; } = true;

        [Required(ErrorMessage = "Address 1 is required.")]
        [MaxLength(50, ErrorMessage = "Address lines cannot exceed 50 characters.")]
        public string Add1 { get; set; } = string.Empty;

        [MaxLength(50, ErrorMessage = "Address lines cannot exceed 50 characters.")]
        public string? Add2 { get; set; }

        [MaxLength(50, ErrorMessage = "Address lines cannot exceed 50 characters.")]
        public string? Add3 { get; set; }

        [Required(ErrorMessage = "City is required.")]
        [MaxLength(4, ErrorMessage = "Invalid City.")]
        public string AreaCode { get; set; } = string.Empty;

        [MaxLength(13, ErrorMessage = "Please enter a valid PIN Code.")]
        public string? Pin { get; set; }

        [MaxLength(15, ErrorMessage = "Please enter a valid Phone 1 (6 to 15 digits).")]
        public string? Phone1 { get; set; }

        [MaxLength(20, ErrorMessage = "Please enter a valid Phone 2 (6 to 20 digits).")]
        public string? Phone2 { get; set; }

        [MaxLength(50, ErrorMessage = "Please enter a valid E-Mail 1.")]
        public string? Email { get; set; }

        [MaxLength(50, ErrorMessage = "Please enter a valid E-Mail 2.")]
        public string? Email2 { get; set; }

        [MaxLength(40, ErrorMessage = "Please enter a valid Web Site.")]
        public string? WebSite { get; set; }

        [MaxLength(30)] public string? Telegram { get; set; }
        [MaxLength(30, ErrorMessage = "Contact Person cannot exceed 30 characters.")]
        public string? ContactPerson { get; set; }
        [MaxLength(30, ErrorMessage = "Designation cannot exceed 30 characters.")]
        public string? Designation { get; set; }
        [MaxLength(13, ErrorMessage = "Please enter a valid Contact Phone (6 to 13 digits).")]
        public string? ContactPhone { get; set; }
        [MaxLength(20, ErrorMessage = "Please enter a valid Fax.")]
        public string? Fax { get; set; }

        [MaxLength(7, ErrorMessage = "Invalid Agent 1.")] public string? Agent1 { get; set; }
        [MaxLength(7, ErrorMessage = "Invalid Agent 2.")] public string? Agent2 { get; set; }
        [MaxLength(4, ErrorMessage = "Invalid Carrier.")] public string? CarrierCode { get; set; }

        [MaxLength(70, ErrorMessage = "Payment Terms cannot exceed 70 characters.")]
        public string? PaymentTerms { get; set; }

        [Range(0, 999, ErrorMessage = "Credit Days must be between 0 and 999.")]
        public int? CreditDays { get; set; }
    }

    public class CreateCustomerRequest : UpdateCustomerRequest
    {
        [Required(ErrorMessage = "Party Type is required.")]
        [MaxLength(2, ErrorMessage = "Invalid Party Type.")]
        public string PartyTypeCode { get; set; } = string.Empty;
    }
}
