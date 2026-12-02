using SpinRiseScrapSales.Domain.Entities;

namespace SpinRiseScrapSales.Domain.Interfaces
{
    public interface IUserRepository
    {
        Task<UserAccount?> GetUserAsync(string divCode, string userName);
    }
}
