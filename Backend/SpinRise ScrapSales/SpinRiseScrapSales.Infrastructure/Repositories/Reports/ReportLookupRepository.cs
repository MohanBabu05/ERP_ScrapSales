using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Reports;
using SpinRiseScrapSales.Domain.Interfaces.Reports;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Reports
{
    // Scrap Sales > Reports — filter lists. Script for every procedure below:
    // "SQL Script/Reports/Common/KSP_SpinRiseScrapSales_Report_Lookups.sql".
    public class ReportLookupRepository : IReportLookupRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public ReportLookupRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<ReportLookupItem>> GetInvoiceTypesAsync(string divCode, DateTime fromDate, DateTime toDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<ReportLookupItem>(
                "KSP_SpinRiseScrapSales_Report_InvoiceTypes",
                new { DivCode = divCode, FromDate = fromDate.Date, ToDate = toDate.Date },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<ReportInvoiceItem>> GetInvoiceNumbersAsync(string divCode, string invType, DateTime fromDate, DateTime toDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<ReportInvoiceItem>(
                "KSP_SpinRiseScrapSales_Report_InvoiceNumbers",
                new { DivCode = divCode, InvType = invType, FromDate = fromDate.Date, ToDate = toDate.Date },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<string>> GetPrintTypesAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<string>(
                "KSP_SpinRiseScrapSales_Report_PrintTypes",
                new { DivCode = divCode },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<ReportLookupItem>> GetPartiesAsync(string divCode, DateTime fromDate, DateTime toDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<ReportLookupItem>(
                "KSP_SpinRiseScrapSales_Report_Parties",
                new { DivCode = divCode, FromDate = fromDate.Date, ToDate = toDate.Date },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<ReportLookupItem>> GetDepartmentsAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<ReportLookupItem>(
                "KSP_SpinRiseScrapSales_Report_Departments",
                new { DivCode = divCode },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<ReportDivisionHeader?> GetDivisionHeaderAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<ReportDivisionHeader>(
                "KSP_SpinRiseScrapSales_Report_DivisionHeader",
                new { DivCode = divCode },
                commandType: CommandType.StoredProcedure);
        }
    }
}
