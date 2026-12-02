using System.Data;
using Dapper;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Scrap Sales > Setup > Unit — dbo.ig_PackType. Scripts for every procedure below
    // are in "SQL Script/Setup/Unit" (KSP_SpinRiseScrapSales_Unit_*.sql).
    public class UnitRepository : IUnitRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public UnitRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<Unit>> GetListAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<Unit>(
                "KSP_SpinRiseScrapSales_Unit_GetList",
                new { Code = (string?)null },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<Unit?> GetByCodeAsync(string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<Unit>(
                "KSP_SpinRiseScrapSales_Unit_GetList",
                new { Code = code },
                commandType: CommandType.StoredProcedure);
        }

        public async Task AddAsync(string code, string description, string userId)
        {
            using var connection = _connectionFactory.CreateConnection();
            await ExecuteRuleCheckedAsync(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_Unit_Add",
                new { Code = code, Description = description, UserId = userId },
                commandType: CommandType.StoredProcedure));
        }

        public async Task UpdateAsync(string code, string description, string userId)
        {
            using var connection = _connectionFactory.CreateConnection();
            await ExecuteRuleCheckedAsync(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_Unit_Update",
                new { Code = code, Description = description, UserId = userId },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<UnitDeleteResult> DeleteAsync(string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<UnitDeleteResult>(
                "KSP_SpinRiseScrapSales_Unit_Delete",
                new { Code = code },
                commandType: CommandType.StoredProcedure);
        }

        // RAISERROR(..., 16, 1) in the procedures arrives as SqlException number 50000;
        // its text is the rule message the user should see ("Unit Code cannot be repeated.").
        private static async Task ExecuteRuleCheckedAsync(Func<Task<int>> action)
        {
            try
            {
                await action();
            }
            catch (SqlException ex) when (ex.Number == 50000)
            {
                throw new BusinessRuleException(ex.Message);
            }
        }
    }
}
