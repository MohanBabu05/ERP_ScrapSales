using SpinRiseScrapSales.Application.DTOs;

namespace SpinRiseScrapSales.Application.Interfaces
{
    public interface ICompanyService
    {
        Task<IEnumerable<CompanyDto>> GetCompaniesAsync();
    }
}
