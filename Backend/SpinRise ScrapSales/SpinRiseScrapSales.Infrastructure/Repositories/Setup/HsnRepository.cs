using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Scrap Sales > Setup > HSN — dbo.ig_hsncode. The list reuses Spinrise's ksp_invy_Setup_HsnCode_GetList;
    // Add / Modify / Delete scripts are in "SQL Script/Setup/HSN" (KSP_SpinRiseScrapSales_Hsn_*.sql).
    public class HsnRepository : IHsnRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public HsnRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<Hsn>> GetListAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<Hsn>(
                "ksp_invy_Setup_HsnCode_GetList",
                new { Code = (string?)null },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<Hsn?> GetByCodeAsync(string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<Hsn>(
                "ksp_invy_Setup_HsnCode_GetList",
                new { Code = code },
                commandType: CommandType.StoredProcedure);
        }

        public async Task AddAsync(Hsn hsn, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_Hsn_Add",
                new { hsn.Code, hsn.Description, hsn.IsActive, ctx.UserId, ctx.DivCode, ctx.Ip, ctx.Host },
                commandType: CommandType.StoredProcedure));
        }

        public async Task UpdateAsync(Hsn hsn, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_Hsn_Update",
                new { hsn.Code, hsn.Description, hsn.IsActive, ctx.UserId, ctx.DivCode, ctx.Ip, ctx.Host },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<SetupDeleteResult> DeleteAsync(string code, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<SetupDeleteResult>(
                "KSP_SpinRiseScrapSales_Hsn_Delete",
                new { Code = code, ctx.UserId, ctx.DivCode, ctx.Ip, ctx.Host },
                commandType: CommandType.StoredProcedure);
        }
    }
}
