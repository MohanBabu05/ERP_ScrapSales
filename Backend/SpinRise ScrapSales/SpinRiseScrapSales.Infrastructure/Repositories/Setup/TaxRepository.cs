using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Scrap Sales > Setup > Tax — dbo.ig_tax. List / Add / Modify / GL dropdown reuse Spinrise's
    // Purchase Order Tax Master procedures (ksp_PO_*); Delete and the Tax dropdown are Scrap Sales'
    // own, scripts in "SQL Script/Setup/Tax".
    public class TaxRepository : ITaxRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public TaxRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<Tax>> GetListAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<Tax>(
                "ksp_PO_GetTaxMasterList",
                new { Code = (string?)null },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<Tax?> GetByCodeAsync(string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<Tax>(
                "ksp_PO_GetTaxMasterList",
                new { Code = code },
                commandType: CommandType.StoredProcedure);
        }

        public async Task AddAsync(Tax tax, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "ksp_PO_AddTaxMaster", SaveParameters(tax, ctx),
                commandType: CommandType.StoredProcedure), IdWording);
        }

        public async Task UpdateAsync(Tax tax, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "ksp_PO_UpdateTaxMaster", SaveParameters(tax, ctx),
                commandType: CommandType.StoredProcedure), IdWording);
        }

        public async Task<SetupDeleteResult> DeleteAsync(string code, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<SetupDeleteResult>(
                "KSP_SpinRiseScrapSales_Tax_Delete",
                new { Code = code, ctx.UserId, ctx.DivCode, ctx.Ip, ctx.Host },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<GlLookupItem>> GetGlLookupAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<GlLookupItem>(
                "ksp_PO_GetGLCodeLookup",
                new { Search = (string?)null },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<TaxLookupItem>> GetTaxLookupAsync(bool activeOnly)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<TaxLookupItem>(
                "KSP_SpinRiseScrapSales_Tax_Lookup",
                new { ActiveOnly = activeOnly },
                commandType: CommandType.StoredProcedure);
        }

        // Parameters of ksp_PO_AddTaxMaster / ksp_PO_UpdateTaxMaster (Y / N flags, as the PO screen sends).
        private static object SaveParameters(Tax t, SetupContext ctx) => new
        {
            Code = t.TaxCode,
            t.TaxName,
            t.Abbreviation,
            StatusOfTaxPer = t.StatusOfTaxPercent ? "Y" : "N",
            TaxPer = t.TaxPercent,
            t.Itc,
            ItcExclude = t.ItcExclude ? "Y" : "N",
            SurchargePer = t.SurchargePercent,
            t.ItcGlCode,
            t.CgstGlCode,
            t.SgstGlCode,
            t.IgstGlCode,
            EffFromDt = t.EffectiveFromDate,
            EffToDt = t.EffectiveToDate,
            t.RcmCgstGlCode,
            t.RcmSgstGlCode,
            t.RcmIgstGlCode,
            Active = t.IsActive ? "Y" : "N",
            ctx.DivCode,
            ctx.UserId,
            ctx.Ip,
            ctx.Host
        };

        // The PO procedures say "Tax Code" / "GL Code"; Scrap Sales screens say "ID".
        private static string IdWording(string message) => message.Replace(" Code", " ID");
    }
}
