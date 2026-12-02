using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.HouseKeeping;
using SpinRiseScrapSales.Domain.Interfaces.HouseKeeping;
using SpinRiseScrapSales.Infrastructure.Repositories.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.HouseKeeping
{
    // Scrap Sales > House Keeping. Scripts for the procedures below are in "SQL Script/HouseKeeping".
    public class HouseKeepingRepository : IHouseKeepingRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public HouseKeepingRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<ScrapParameter?> GetParameterAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<ScrapParameter>(
                "KSP_SpinRiseScrapSales_Parameter_Get",
                new { DivCode = divCode },
                commandType: CommandType.StoredProcedure);
        }

        public async Task SaveParameterAsync(string divCode, ScrapParameter p, bool isNew)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.QuerySingleAsync<string>(
                "KSP_SpinRiseScrapSales_Parameter_Save",
                new
                {
                    IsNew = isNew, DivCode = divCode, p.InvNoEdit, p.AssessableRound, p.TaxRound, p.CgstRound,
                    p.SgstRound, p.IgstRound, p.TcsRound, p.InvoiceTotalRound, p.TaxAddForTcs, p.TaxIncludesTcs,
                    p.PackingForTax, p.PackingForTcs, p.EInvoice, p.EInvoiceUrl, p.TcsPerNoPan,
                    p.OthersForTax, p.StockCheck, p.WbTolerancePer
                },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<ProcessingDateInfo> CheckProcessingDateAsync(DateTime? date)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await SetupDb.RuleChecked(() => connection.QuerySingleAsync<ProcessingDateInfo>(
                "KSP_SpinRiseScrapSales_ProcessingDate_Check",
                new { ProcessingDate = date?.Date },
                commandType: CommandType.StoredProcedure));
        }
    }
}
