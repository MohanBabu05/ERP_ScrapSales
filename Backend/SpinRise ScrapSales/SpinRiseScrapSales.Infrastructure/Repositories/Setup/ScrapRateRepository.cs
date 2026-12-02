using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Scrap Sales > Setup > Scrap Rate — dbo.IG_SCRAPRATE. Scripts for every procedure below are in
    // "SQL Script/Setup/Scrap Rate" (00_ig_scraprate_Add_Gst_ID.sql first, then KSP_SpinRiseScrapSales_ScrapRate_*.sql).
    public class ScrapRateRepository : IScrapRateRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public ScrapRateRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<ScrapRate>> GetListAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<ScrapRate>(
                "KSP_SpinRiseScrapSales_ScrapRate_GetList",
                new { DivCode = divCode },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<ScrapRate?> GetAsync(string divCode, string scrapType, int fromYearMon, int toYearMon)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<ScrapRate>(
                "KSP_SpinRiseScrapSales_ScrapRate_GetList",
                new { DivCode = divCode, ScrapType = scrapType, FromYearMon = fromYearMon, ToYearMon = toYearMon },
                commandType: CommandType.StoredProcedure);
        }

        public async Task SaveAsync(ScrapRate r, bool isNew, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_ScrapRate_Save",
                new
                {
                    IsNew = isNew, ctx.DivCode, r.ScrapType, r.FromYearMon, r.ToYearMon, r.Rate, r.GstId, r.TaxIncl,
                    r.ScPer, r.BedPer, r.ItPer, r.ItscPer, r.EduCessPer, r.CessPer, r.HscCessPer,
                    r.TcsPer, r.EConTcsPer, r.HsOnTcsPer, ctx.UserId
                },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<SetupDeleteResult> DeleteAsync(string divCode, string scrapType, int fromYearMon, int toYearMon)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<SetupDeleteResult>(
                "KSP_SpinRiseScrapSales_ScrapRate_Delete",
                new { DivCode = divCode, ScrapType = scrapType, FromYearMon = fromYearMon, ToYearMon = toYearMon },
                commandType: CommandType.StoredProcedure);
        }
    }
}
