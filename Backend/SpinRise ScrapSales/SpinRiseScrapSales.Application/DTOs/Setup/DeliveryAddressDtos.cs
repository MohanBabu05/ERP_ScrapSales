using System.ComponentModel.DataAnnotations;

namespace SpinRiseScrapSales.Application.DTOs.Setup
{
    // Scrap Sales > Setup > Delivery Address — dbo.ig_deladd (business logic from VB6 Deladd.frm).
    // Key: Customer (slcode) + Delivery ID (delcode, generated on Add as DA + number).
    public class DeliveryAddressDto : UpdateDeliveryAddressRequest
    {
        /// <summary>Delivery ID (row label).</summary>
        public string Code { get; set; } = string.Empty;
        /// <summary>Company Name (search / delete prompt).</summary>
        public string Description { get; set; } = string.Empty;
        public string SlCode { get; set; } = string.Empty;
        public string SlName { get; set; } = string.Empty;
        public string DelCode { get; set; } = string.Empty;
        public string GstStateName { get; set; } = string.Empty;
    }

    public class UpdateDeliveryAddressRequest
    {
        [Required(ErrorMessage = "Company Name is required.")]
        [MaxLength(70, ErrorMessage = "Company Name cannot exceed 70 characters.")]
        public string CompanyName { get; set; } = string.Empty;

        [MaxLength(70)] public string Add1 { get; set; } = string.Empty;
        [MaxLength(70)] public string Add2 { get; set; } = string.Empty;
        [MaxLength(70)] public string Add3 { get; set; } = string.Empty;
        [MaxLength(30)] public string City { get; set; } = string.Empty;

        [RegularExpression(@"^\s*(\d{6}|\d{3} \d{3})?\s*$", ErrorMessage = "Please enter a valid PIN Code.")]
        public string Pin { get; set; } = string.Empty;

        [MaxLength(15)] public string Phone { get; set; } = string.Empty;

        [Required(ErrorMessage = "GST State is required.")]
        [MaxLength(2)]
        public string GstStateCode { get; set; } = string.Empty;

        // Required for a Registered customer only (checked by the procedure).
        [RegularExpression(@"^\s*[0-9]{2}[A-Za-z]{5}[0-9]{4}[A-Za-z][0-9A-Za-z]{3}\s*$",
            ErrorMessage = "GST Number should be 15 characters: 2 digits, 5 letters, 4 digits, 1 letter and 3 more.")]
        public string GstinNo { get; set; } = string.Empty;

        [RegularExpression(@"^\s*[A-Za-z]{5}[0-9]{4}[A-Za-z]\s*$", ErrorMessage = "PAN should be 10 characters: 5 letters, 4 digits and 1 letter.")]
        public string Pan { get; set; } = string.Empty;
    }

    public class CreateDeliveryAddressRequest : UpdateDeliveryAddressRequest
    {
        [Required(ErrorMessage = "Customer is required.")]
        [MaxLength(7)]
        public string SlCode { get; set; } = string.Empty;
    }
}
