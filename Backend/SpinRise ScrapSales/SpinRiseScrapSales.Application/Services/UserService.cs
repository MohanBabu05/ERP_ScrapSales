using SpinRiseScrapSales.Application.DTOs;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Application.Services
{
    public class UserService : IUserService
    {
        private readonly IUserRepository _userRepository;

        public UserService(IUserRepository userRepository)
        {
            _userRepository = userRepository;
        }

        public async Task<UserDto?> GetUserAsync(string divCode, string userName)
        {
            var user = await _userRepository.GetUserAsync(divCode, userName);
            if (user is null)
            {
                return null;
            }

            return new UserDto
            {
                UserName = user.UserName,
                ALevel = user.ALevel,
                UserId = user.UserId
            };
        }
    }
}
