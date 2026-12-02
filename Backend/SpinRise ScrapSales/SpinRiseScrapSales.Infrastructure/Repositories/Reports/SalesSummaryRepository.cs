using System.Data;
using Dapper;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Reports;
using SpinRiseScrapSales.Domain.Interfaces.Reports;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Reports
{
    // Scrap Sales > Reports > Sales Summary. Script:
    // "SQL Script/Reports/Sales Summary/KSP_SpinRiseScrapSales_Report_SalesSummary.sql".
    public class SalesSummaryRepository : ISalesSummaryRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public SalesSummaryRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<SalesSummaryRow>> GetAsync(string divCode, DateTime fromDate, DateTime toDate, string groupBy, string status)
        {
            using var connection = _connectionFactory.CreateConnection();
            try
            {
                using var results = await connection.QueryMultipleAsync(
                    "KSP_SpinRiseScrapSales_Report_SalesSummary",
                    new { DivCode = divCode, FromDate = fromDate.Date, ToDate = toDate.Date, GroupBy = groupBy, Status = status },
                    commandType: CommandType.StoredProcedure);
                var rows = (await results.ReadAsync<SalesSummaryRow>()).ToList();
                var quantities = (await results.ReadAsync<SalesSummaryQuantity>())
                    .ToLookup(q => (q.Code, q.Extra, q.GstPer));
                foreach (var row in rows) row.Quantities = quantities[(row.Code, row.Extra, row.GstPer)].ToList();
                return rows;
            }
            catch (SqlException ex) when (ex.Number == 50000)
            {
                throw new BusinessRuleException(ex.Message);
            }
        }
    }
}
