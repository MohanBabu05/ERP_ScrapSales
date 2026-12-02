using System.Data;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Infrastructure.Repositories
{
    public class PasswordRepository : IPasswordRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public PasswordRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<bool> ValidateAsync(string divCode, string userId, string aLevel, string password)
        {
            using var connection = (SqlConnection)_connectionFactory.CreateConnection();
            // Scrap Sales copy of KSP_SpinRiseInvy_Password with MODULE = 15. Script: "SQL Script" folder.
            using var command = new SqlCommand("KSP_SpinRiseScrapSales_Password", connection)
            {
                CommandType = CommandType.StoredProcedure
            };

            command.Parameters.Add("@Divcode", SqlDbType.VarChar, 5).Value = divCode;
            command.Parameters.Add("@userID", SqlDbType.VarChar, 50).Value = userId;
            command.Parameters.Add("@alevel", SqlDbType.VarChar, 5).Value = aLevel;
            command.Parameters.Add("@password", SqlDbType.VarChar, 50).Value = password;

            await connection.OpenAsync();
            using var reader = await command.ExecuteReaderAsync();

            if (await reader.ReadAsync())
            {
                return Convert.ToInt32(reader["IsValid"]) == 1;
            }

            return false;
        }
    }
}
