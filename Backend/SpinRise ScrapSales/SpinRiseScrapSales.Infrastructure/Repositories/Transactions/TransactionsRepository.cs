using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Entities.Transactions;
using SpinRiseScrapSales.Domain.Interfaces.Transactions;
using SpinRiseScrapSales.Infrastructure.Repositories.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Transactions
{
    // Scrap Sales > Transactions. Scripts for the procedures below are in "SQL Script/Transactions".
    // A procedure's RAISERROR message reaches the user as it is (BusinessRuleException).
    public class TransactionsRepository : ITransactionsRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public TransactionsRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        // ------------- Scrap Invoice -------------

        public async Task<InvoiceSetup> GetInvoiceSetupAsync(string divCode, DateTime invDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            using var results = await connection.QueryMultipleAsync(
                "KSP_SpinRiseScrapSales_Invoice_Setup",
                new { DivCode = divCode, InvDate = invDate.Date },
                commandType: CommandType.StoredProcedure);
            return new InvoiceSetup
            {
                Parameter = await results.ReadFirstOrDefaultAsync<InvoiceParameter>() ?? new InvoiceParameter(),
                InvoiceTypes = (await results.ReadAsync<InvoiceTypeOption>()).ToList(),
                Areas = (await results.ReadAsync<CodeName>()).ToList(),
                Carriers = (await results.ReadAsync<CodeName>()).ToList(),
                Banks = (await results.ReadAsync<CodeName>()).ToList(),
                ScrapTypes = (await results.ReadAsync<InvoiceScrapType>()).ToList(),
                GstIds = (await results.ReadAsync<GstOption>()).ToList(),
                Customers = (await results.ReadAsync<InvoiceCustomer>()).ToList()
            };
        }

        public async Task<IEnumerable<InvoiceDeliveryAddress>> GetDeliveryAddressesAsync(string slCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<InvoiceDeliveryAddress>(
                "KSP_SpinRiseScrapSales_Invoice_DeliveryAddresses",
                new { SlCode = slCode },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<string> GetNextInvoiceNoAsync(string divCode, string invType, DateTime invDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await SetupDb.RuleChecked(() => connection.QuerySingleAsync<string>(
                "KSP_SpinRiseScrapSales_Invoice_NextNo",
                new { DivCode = divCode, InvType = invType, InvDate = invDate.Date },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<IEnumerable<InvoiceListRow>> GetInvoicesAsync(string divCode, DateTime fromDate, DateTime toDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<InvoiceListRow>(
                "KSP_SpinRiseScrapSales_Invoice_GetList",
                new { DivCode = divCode, FromDate = fromDate.Date, ToDate = toDate.Date },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<InvoiceRecord?> GetInvoiceAsync(string divCode, string invType, string invNo)
        {
            using var connection = _connectionFactory.CreateConnection();
            using var results = await connection.QueryMultipleAsync(
                "KSP_SpinRiseScrapSales_Invoice_Get",
                new { DivCode = divCode, InvType = invType, InvNo = invNo },
                commandType: CommandType.StoredProcedure);
            var invoice = await results.ReadFirstOrDefaultAsync<InvoiceRecord>();
            var lines = (await results.ReadAsync<InvoiceLine>()).ToList();
            if (invoice != null) invoice.Lines = lines;
            return invoice;
        }

        public async Task<InvoiceCalculation> SaveInvoiceAsync(string action, InvoiceInput i, string linesXml, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await SetupDb.RuleChecked(async () =>
            {
                using var results = await connection.QueryMultipleAsync(
                    "KSP_SpinRiseScrapSales_Invoice_Save",
                    new
                    {
                        Action = action, ctx.DivCode, i.InvType, i.InvNo, InvDate = i.InvDate?.Date, i.PartyCode, i.DelCode,
                        i.AreaCode, i.PayMode, i.BankCode, i.CarrierCode, i.VehicleNo, i.LrNo, LrDate = i.LrDate?.Date,
                        DelDate = i.DelDate?.Date, PoDate = i.PoDate?.Date, i.PrepTime, i.RemTime, i.ConsAdd1, i.ConsAdd2,
                        i.ConsAdd3, i.ConsAdd4, i.BagsDetails, i.Remarks, i.Rcm, i.ServiceInvoice, i.PackCharge,
                        Lines = new DbString { Value = linesXml, Length = -1 },
                        ctx.UserId, ctx.Ip, ctx.Host
                    },
                    commandType: CommandType.StoredProcedure);
                var calculation = await results.ReadSingleAsync<InvoiceCalculation>();
                calculation.Lines = (await results.ReadAsync<InvoiceLine>()).ToList();
                // Reads past the end so that an error raised after the results (at commit) is not lost.
                while (!results.IsConsumed) await results.ReadAsync();
                return calculation;
            });
        }

        public async Task DeleteInvoiceAsync(string invType, string invNo, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.QuerySingleAsync<string>(
                "KSP_SpinRiseScrapSales_Invoice_Delete",
                new { ctx.DivCode, InvType = invType, InvNo = invNo, ctx.UserId, ctx.Ip, ctx.Host },
                commandType: CommandType.StoredProcedure));
        }

        public async Task CancelInvoiceAsync(string invType, string invNo, string remarks, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.QuerySingleAsync<string>(
                "KSP_SpinRiseScrapSales_Invoice_Cancel",
                new { ctx.DivCode, InvType = invType, InvNo = invNo, Remarks = remarks, ctx.UserId, ctx.Ip, ctx.Host },
                commandType: CommandType.StoredProcedure));
        }

        public async Task MarkInvoicesPrintedAsync(string divCode, string invType, string invNo, string? toInvNo)
        {
            using var connection = _connectionFactory.CreateConnection();
            await connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_Invoice_MarkPrinted",
                new { DivCode = divCode, InvType = invType, InvNo = invNo, ToInvNo = toInvNo },
                commandType: CommandType.StoredProcedure);
        }

        // ------------- Scrap OutPass -------------

        public async Task<OutpassSetup> GetOutpassSetupAsync(string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            using var results = await connection.QueryMultipleAsync(
                "KSP_SpinRiseScrapSales_Outpass_Setup",
                new { DivCode = divCode },
                commandType: CommandType.StoredProcedure);
            return new OutpassSetup
            {
                Areas = (await results.ReadAsync<CodeName>()).ToList(),
                Carriers = (await results.ReadAsync<CodeName>()).ToList(),
                WbTolerancePer = await results.ReadSingleAsync<decimal>()
            };
        }

        public async Task<IEnumerable<OutpassInvoice>> GetOutpassInvoicesAsync(string divCode, DateTime invDate,
            string? docNo, DateTime? docDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            using var results = await connection.QueryMultipleAsync(
                "KSP_SpinRiseScrapSales_Outpass_Invoices",
                new { DivCode = divCode, InvDate = invDate.Date, DocNo = docNo, DocDate = docDate?.Date },
                commandType: CommandType.StoredProcedure);
            var invoices = (await results.ReadAsync<OutpassInvoice>()).ToList();
            var lines = (await results.ReadAsync<OutpassLine>()).ToLookup(l => (l.InvType, l.InvNo));
            foreach (var invoice in invoices) invoice.Lines = lines[(invoice.InvType, invoice.InvNo)].ToList();
            return invoices;
        }

        public async Task<IEnumerable<OutpassListRow>> GetOutpassesAsync(string divCode, DateTime fromDate, DateTime toDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<OutpassListRow>(
                "KSP_SpinRiseScrapSales_Outpass_GetList",
                new { DivCode = divCode, FromDate = fromDate.Date, ToDate = toDate.Date },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<OutpassRecord?> GetOutpassAsync(string divCode, string docNo, DateTime docDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            using var results = await connection.QueryMultipleAsync(
                "KSP_SpinRiseScrapSales_Outpass_Get",
                new { DivCode = divCode, DocNo = docNo, DocDate = docDate.Date },
                commandType: CommandType.StoredProcedure);
            var outpass = await results.ReadFirstOrDefaultAsync<OutpassRecord>();
            var lines = (await results.ReadAsync<OutpassLine>()).ToList();
            if (outpass != null) outpass.Lines = lines;
            return outpass;
        }

        public async Task<string> SaveOutpassAsync(bool isNew, OutpassInput o, string invoicesXml, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await SetupDb.RuleChecked(() => connection.QuerySingleAsync<string>(
                "KSP_SpinRiseScrapSales_Outpass_Save",
                new
                {
                    IsNew = isNew, ctx.DivCode, o.DocNo, DocDate = o.DocDate?.Date, InvDate = o.InvDate?.Date, o.AreaCode,
                    o.CarrierCode, o.VehicleNo, o.RemovalTime, o.DriverName, o.PhoneNo, o.WbNetWt,
                    Invoices = new DbString { Value = invoicesXml, Length = -1 }, ctx.UserId
                },
                commandType: CommandType.StoredProcedure));
        }

        public async Task DeleteOutpassAsync(string divCode, string docNo, DateTime docDate)
        {
            using var connection = _connectionFactory.CreateConnection();
            await SetupDb.RuleChecked(() => connection.QuerySingleAsync<string>(
                "KSP_SpinRiseScrapSales_Outpass_Delete",
                new { DivCode = divCode, DocNo = docNo, DocDate = docDate.Date },
                commandType: CommandType.StoredProcedure));
        }
    }
}
