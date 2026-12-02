using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Scrap Sales > Setup > Invoice Type — dbo.IG_INVTYPE (+ IG_DOCCONTROL 'I'). Scripts for every
    // procedure below are in "SQL Script/Setup/Invoice Type" (KSP_SpinRiseScrapSales_InvoiceType_*.sql,
    // _TransactionCode_Lookup.sql). The entity's property names are the procedure parameter names.
    public class InvoiceTypeRepository : IInvoiceTypeRepository
    {
        // Entity values the Add / Update procedures do not take (they come from joins or the server).
        private static readonly string[] NotSaved = { nameof(InvoiceType.TcName), nameof(InvoiceType.UserId), nameof(InvoiceType.EntDate) };

        private readonly IDbConnectionFactory _connectionFactory;

        public InvoiceTypeRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<InvoiceType>> GetListAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<InvoiceType>(
                "KSP_SpinRiseScrapSales_InvoiceType_GetList",
                new { DivCode = divCode, Code = (string?)null },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<InvoiceType?> GetByCodeAsync(string divCode, string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<InvoiceType>(
                "KSP_SpinRiseScrapSales_InvoiceType_GetList",
                new { DivCode = divCode, Code = code },
                commandType: CommandType.StoredProcedure);
        }

        public async Task AddAsync(InvoiceType type, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_InvoiceType_Add",
                SetupDb.From(type, new { ctx.DivCode, ctx.UserId }, NotSaved),
                commandType: CommandType.StoredProcedure));
        }

        public async Task UpdateAsync(InvoiceType type, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_InvoiceType_Update",
                SetupDb.From(type, new { ctx.DivCode, ctx.UserId }, NotSaved),
                commandType: CommandType.StoredProcedure));
        }

        public async Task<SetupDeleteResult> DeleteAsync(string divCode, string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<SetupDeleteResult>(
                "KSP_SpinRiseScrapSales_InvoiceType_Delete",
                new { DivCode = divCode, Code = code },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<GlLookupItem>> GetTcsAccountLookupAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<GlLookupItem>(
                "KSP_SpinRiseScrapSales_TcsAccount_Lookup",
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<LookupItem>> GetTransactionCodeLookupAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<LookupItem>(
                "KSP_SpinRiseScrapSales_TransactionCode_Lookup",
                new { DivCode = divCode },
                commandType: CommandType.StoredProcedure);
        }
    }
}
