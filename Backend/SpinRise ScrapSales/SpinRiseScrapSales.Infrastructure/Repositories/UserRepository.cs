using System.Data;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities;
using SpinRiseScrapSales.Domain.Interfaces;

namespace SpinRiseScrapSales.Infrastructure.Repositories
{
    public class UserRepository : IUserRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public UserRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<UserAccount?> GetUserAsync(string divCode, string userName)
        {
            using var connection = (SqlConnection)_connectionFactory.CreateConnection();
            // Scrap Sales copy of KSP_SpinRiseInvy_UserName with MODULE = 15. Script: "SQL Script" folder.
            using var command = new SqlCommand("KSP_SpinRiseScrapSales_UserName", connection)
            {
                CommandType = CommandType.StoredProcedure
            };

            command.Parameters.Add("@Divcode", SqlDbType.VarChar, 5).Value = divCode;
            command.Parameters.Add("@username", SqlDbType.VarChar, 50).Value = userName;

            await connection.OpenAsync();
            using var reader = await command.ExecuteReaderAsync();

            if (await reader.ReadAsync())
            {
                return new UserAccount
                {
                    UserName = reader["USER_NAME"]?.ToString() ?? string.Empty,
                    ALevel = reader["ALEVEL"]?.ToString() ?? string.Empty,
                    UserId = reader["USER_ID"]?.ToString() ?? string.Empty
                };
            }

            return null;
        }
    }
}
