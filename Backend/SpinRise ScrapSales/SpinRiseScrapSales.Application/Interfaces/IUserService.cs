using SpinRiseScrapSales.Application.DTOs;

namespace SpinRiseScrapSales.Application.Interfaces
{
    public interface IUserService
    {
        Task<UserDto?> GetUserAsync(string divCode, string userName);
    }
}
