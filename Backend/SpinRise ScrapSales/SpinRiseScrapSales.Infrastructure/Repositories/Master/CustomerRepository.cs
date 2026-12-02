using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Master;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Master;
using SpinRiseScrapSales.Infrastructure.Repositories.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Master
{
    // Scrap Sales > Masters > Customer — dbo.FA_SLMAS. Scripts for every procedure below are in
    // "SQL Script/Master/Customer" (KSP_SpinRiseScrapSales_CustomerMaster_*.sql).
    public class CustomerRepository : ICustomerRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public CustomerRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<Customer>> GetListAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<Customer>(
                "KSP_SpinRiseScrapSales_CustomerMaster_GetList",
                commandType: CommandType.StoredProcedure);
        }

        public async Task<Customer?> GetAsync(string slCode)
        {
            // An empty or over-long ID would mean "all" or be cut to another ID inside the procedure.
            if (string.IsNullOrWhiteSpace(slCode) || slCode.Length > 7) return null;
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<Customer>(
                "KSP_SpinRiseScrapSales_CustomerMaster_GetList",
                new { SlCode = slCode },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<string> SaveAsync(Customer c, bool isNew, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await SetupDb.RuleChecked(() => connection.QuerySingleAsync<string>(
                "KSP_SpinRiseScrapSales_CustomerMaster_Save",
                new
                {
                    IsNew = isNew, c.SlCode, c.PartyTypeCode, c.CustomerName, c.Abbr, c.CustomerType, c.SupplierType,
                    c.Pan, c.GstinNo, c.Active, c.Add1, c.Add2, c.Add3, c.AreaCode, c.Pin, c.Phone1, c.Phone2,
                    c.Email, c.Email2, c.WebSite, c.Telegram, c.ContactPerson, c.Designation, c.ContactPhone, c.Fax,
                    c.Agent1, c.Agent2, c.CarrierCode, c.PaymentTerms, c.CreditDays,
                    ctx.UserId, ctx.Ip, ctx.Host
                },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<SetupDeleteResult> DeleteAsync(string slCode, SetupContext ctx)
        {
            if (slCode.Length > 7) return new SetupDeleteResult { Status = "NOTFOUND" };
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<SetupDeleteResult>(
                "KSP_SpinRiseScrapSales_CustomerMaster_Delete",
                new { SlCode = slCode, ctx.UserId, ctx.Ip },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<CustomerLookupItem>> GetLookupAsync(string lookup)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<CustomerLookupItem>(
                "KSP_SpinRiseScrapSales_CustomerMaster_Lookup",
                new { Lookup = lookup },
                commandType: CommandType.StoredProcedure);
        }
    }
}
