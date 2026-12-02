using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Scrap Sales > Setup > Invoice Group — dbo.IG_CEXINVTYPE (+ IG_DOCCONTROL 'E'). Scripts for every
    // procedure below are in "SQL Script/Setup/Invoice Group" (KSP_SpinRiseScrapSales_InvoiceGroup_*.sql).
    public class InvoiceGroupRepository : IInvoiceGroupRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public InvoiceGroupRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<InvoiceGroup>> GetListAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<InvoiceGroup>(
                "KSP_SpinRiseScrapSales_InvoiceGroup_GetList",
                new { DivCode = divCode, Code = (string?)null },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<InvoiceGroup?> GetByCodeAsync(string divCode, string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<InvoiceGroup>(
                "KSP_SpinRiseScrapSales_InvoiceGroup_GetList",
                new { DivCode = divCode, Code = code },
                commandType: CommandType.StoredProcedure);
        }

        public async Task AddAsync(InvoiceGroup group, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_InvoiceGroup_Add",
                new { ctx.DivCode, group.Code, group.Description, group.ProductCat, ctx.UserId },
                commandType: CommandType.StoredProcedure));
        }

        public async Task UpdateAsync(InvoiceGroup group, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_InvoiceGroup_Update",
                new { ctx.DivCode, group.Code, group.Description, group.ProductCat, ctx.UserId },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<SetupDeleteResult> DeleteAsync(string divCode, string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<SetupDeleteResult>(
                "KSP_SpinRiseScrapSales_InvoiceGroup_Delete",
                new { DivCode = divCode, Code = code },
                commandType: CommandType.StoredProcedure);
        }
    }
}
