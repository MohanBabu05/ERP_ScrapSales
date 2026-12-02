using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Queries;
using SpinRiseScrapSales.Domain.Interfaces.Queries;
using SpinRiseScrapSales.Infrastructure.Repositories.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Queries
{
    // Scrap Sales > Queries. Scripts for the procedures below are in "SQL Script/Queries".
    public class QueriesRepository : IQueriesRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public QueriesRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<InvoiceQueryRow>> GetInvoicesAsync(string divCode, string invType, string fromInvNo,
            string toInvNo, string fromParty, string toParty, DateTime fromDate, DateTime toDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await SetupDb.RuleChecked<IEnumerable<InvoiceQueryRow>>(async () =>
            {
                using var results = await connection.QueryMultipleAsync(
                    "KSP_SpinRiseScrapSales_Query_InvoiceDetails",
                    new
                    {
                        DivCode = divCode, InvType = invType, FromInvNo = fromInvNo, ToInvNo = toInvNo,
                        FromParty = fromParty, ToParty = toParty, FromDate = fromDate.Date, ToDate = toDate.Date
                    },
                    commandType: CommandType.StoredProcedure);
                var invoices = (await results.ReadAsync<InvoiceQueryRow>()).ToList();
                var quantities = (await results.ReadAsync<UomQuantity>()).ToLookup(q => q.InvNo);
                foreach (var invoice in invoices) invoice.Quantities = quantities[invoice.InvNo].ToList();
                return invoices;
            });
        }

        public async Task<IEnumerable<InvoiceQueryLine>> GetInvoiceLinesAsync(string divCode, string invType, string invNo)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<InvoiceQueryLine>(
                "KSP_SpinRiseScrapSales_Query_InvoiceLines",
                new { DivCode = divCode, InvType = invType, InvNo = invNo },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<SalesTransactionRow>> GetSalesTransactionsAsync(string divCode, DateTime? fromDate,
            DateTime? toDate, string status)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await SetupDb.RuleChecked(() => connection.QueryAsync<SalesTransactionRow>(
                "KSP_SpinRiseScrapSales_Query_SalesTransaction",
                new { DivCode = divCode, FromDate = fromDate?.Date, ToDate = toDate?.Date, Status = status },
                commandType: CommandType.StoredProcedure));
        }
    }
}
