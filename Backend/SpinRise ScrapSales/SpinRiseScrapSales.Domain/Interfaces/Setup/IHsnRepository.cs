using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Domain.Interfaces.Setup
{
    public interface IHsnRepository
    {
        Task<IEnumerable<Hsn>> GetListAsync();
        Task<Hsn?> GetByCodeAsync(string code);
        Task AddAsync(Hsn hsn, SetupContext ctx);
        Task UpdateAsync(Hsn hsn, SetupContext ctx);
        Task<SetupDeleteResult> DeleteAsync(string code, SetupContext ctx);
    }
}
