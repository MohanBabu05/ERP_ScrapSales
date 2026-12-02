using System.Data;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Infrastructure.Repositories
{
    public class FinYearRepository : IFinYearRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public FinYearRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<DateOnly?> GetYearEndAsync(DateOnly selectedDate)
        {
            using var connection = (SqlConnection)_connectionFactory.CreateConnection();
            // Existing Invy procedure, reused as-is: it does not filter by module.
            using var command = new SqlCommand("KSP_SpinRiseInvy_FinYear", connection)
            {
                CommandType = CommandType.StoredProcedure
            };

            command.Parameters.Add("@SelectedDate", SqlDbType.Date).Value = selectedDate.ToDateTime(TimeOnly.MinValue);

            await connection.OpenAsync();
            using var reader = await command.ExecuteReaderAsync();

            if (await reader.ReadAsync())
            {
                return DateOnly.FromDateTime(reader.GetDateTime(reader.GetOrdinal("AYLDATE")));
            }

            return null;
        }
    }
}
