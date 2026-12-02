namespace SpinRiseScrapSales.Domain.Interfaces
{
    public interface IPasswordRepository
    {
        Task<bool> ValidateAsync(string divCode, string userId, string aLevel, string password);
    }
}
