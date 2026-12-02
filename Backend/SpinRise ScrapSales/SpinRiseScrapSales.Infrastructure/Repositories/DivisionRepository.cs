using System.Data;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Infrastructure.Repositories
{
    public class DivisionRepository : IDivisionRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public DivisionRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<Division>> GetAllAsync()
        {
            var divisions = new List<Division>();

            using var connection = (SqlConnection)_connectionFactory.CreateConnection();
            // Existing Invy procedure, reused as-is: it does not filter by module.
            using var command = new SqlCommand("KSP_SpinRiseInvy_Division", connection)
            {
                CommandType = CommandType.StoredProcedure
            };

            await connection.OpenAsync();
            using var reader = await command.ExecuteReaderAsync();

            while (await reader.ReadAsync())
            {
                divisions.Add(new Division
                {
                    DivCode = reader["Divcode"]?.ToString() ?? string.Empty,
                    DivName = reader["Divname"]?.ToString() ?? string.Empty
                });
            }

            return divisions;
        }
    }
}
