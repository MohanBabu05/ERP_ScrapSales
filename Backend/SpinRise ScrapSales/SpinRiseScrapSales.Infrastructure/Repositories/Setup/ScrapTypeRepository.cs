using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Scrap Sales > Setup > Scrap Type — dbo.ig_scraptype. Scripts for every procedure below are in
    // "SQL Script/Setup/Scrap Type" (KSP_SpinRiseScrapSales_ScrapType_*.sql, _Uom_Lookup.sql).
    public class ScrapTypeRepository : IScrapTypeRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public ScrapTypeRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<ScrapType>> GetListAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<ScrapType>(
                "KSP_SpinRiseScrapSales_ScrapType_GetList",
                new { DivCode = divCode, Code = (string?)null },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<ScrapType?> GetByCodeAsync(string divCode, string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<ScrapType>(
                "KSP_SpinRiseScrapSales_ScrapType_GetList",
                new { DivCode = divCode, Code = code },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<string> AddAsync(ScrapType s, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await SetupDb.RuleChecked(() => connection.QuerySingleAsync<string>(
                "KSP_SpinRiseScrapSales_ScrapType_Add",
                new { ctx.DivCode, s.Description, s.Uom, s.Rate, s.TaxCode, s.FromYearMon, s.ToYearMon, s.Hsn, ctx.UserId },
                commandType: CommandType.StoredProcedure));
        }

        public async Task UpdateAsync(ScrapType s, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_ScrapType_Update",
                new { ctx.DivCode, s.Code, s.Description, s.Uom, s.Rate, s.TaxCode, s.FromYearMon, s.ToYearMon, s.Hsn, ctx.UserId },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<SetupDeleteResult> DeleteAsync(string divCode, string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<SetupDeleteResult>(
                "KSP_SpinRiseScrapSales_ScrapType_Delete",
                new { DivCode = divCode, Code = code },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<LookupItem>> GetUomLookupAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<LookupItem>(
                "KSP_SpinRiseScrapSales_Uom_Lookup",
                commandType: CommandType.StoredProcedure);
        }
    }
}
