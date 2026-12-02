using SpinRiseScrapSales.Application.DTOs;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Application.Services
{
    public class CompanyService : ICompanyService
    {
        private readonly ICompanyRepository _companyRepository;

        public CompanyService(ICompanyRepository companyRepository)
        {
            _companyRepository = companyRepository;
        }

        public async Task<IEnumerable<CompanyDto>> GetCompaniesAsync()
        {
            var companies = await _companyRepository.GetAllAsync();

            return companies.Select(c => new CompanyDto
            {
                DatabaseNo = c.DatabaseNo,
                DatabaseName = c.DatabaseName
            });
        }
    }
}
