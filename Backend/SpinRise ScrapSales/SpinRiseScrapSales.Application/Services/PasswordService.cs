using SpinRiseScrapSales.Application.DTOs;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Application.Services
{
    public class PasswordService : IPasswordService
    {
        private readonly IPasswordRepository _passwordRepository;

        public PasswordService(IPasswordRepository passwordRepository)
        {
            _passwordRepository = passwordRepository;
        }

        public Task<bool> ValidateAsync(PasswordValidationRequestDto request)
        {
            return _passwordRepository.ValidateAsync(request.DivCode, request.UserId, request.ALevel, request.Password);
        }
    }
}
