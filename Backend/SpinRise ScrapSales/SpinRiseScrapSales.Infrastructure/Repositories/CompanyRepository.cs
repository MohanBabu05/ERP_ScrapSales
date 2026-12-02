using System.Data;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Infrastructure.Repositories
{
    public class CompanyRepository : ICompanyRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public CompanyRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<Company>> GetAllAsync()
        {
            var companies = new List<Company>();

            using var connection = (SqlConnection)_connectionFactory.CreateConnection();
            // Existing Invy procedure, reused as-is: it does not filter by module.
            using var command = new SqlCommand("KSP_SpinRiseInvy_Company", connection)
            {
                CommandType = CommandType.StoredProcedure
            };

            await connection.OpenAsync();
            using var reader = await command.ExecuteReaderAsync();

            while (await reader.ReadAsync())
            {
                companies.Add(new Company
                {
                    DatabaseNo = reader["Database_No"]?.ToString() ?? string.Empty,
                    DatabaseName = reader["Database_Name"]?.ToString() ?? string.Empty
                });
            }

            return companies;
        }
    }
}
