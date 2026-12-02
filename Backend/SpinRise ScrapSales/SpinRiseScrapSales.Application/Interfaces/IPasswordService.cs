using SpinRiseScrapSales.Application.DTOs;

namespace SpinRiseScrapSales.Application.Interfaces
{
    public interface IPasswordService
    {
        Task<bool> ValidateAsync(PasswordValidationRequestDto request);
    }
}
