namespace SpinRiseScrapSales.Application.DTOs
{
    public class PasswordValidationRequestDto
    {
        public string DivCode { get; set; } = string.Empty;
        public string UserId { get; set; } = string.Empty;
        public string ALevel { get; set; } = string.Empty;
        public string Password { get; set; } = string.Empty;
    }
}
