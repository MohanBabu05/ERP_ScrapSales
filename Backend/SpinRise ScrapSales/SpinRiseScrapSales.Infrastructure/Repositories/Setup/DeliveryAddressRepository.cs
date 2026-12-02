using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Scrap Sales > Setup > Delivery Address — dbo.ig_deladd. Scripts for every procedure below are in
    // "SQL Script/Setup/Delivery Address" (KSP_SpinRiseScrapSales_DeliveryAddress_*.sql, _Customer_Lookup.sql,
    // _GstState_Lookup.sql).
    public class DeliveryAddressRepository : IDeliveryAddressRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public DeliveryAddressRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<DeliveryAddress>> GetListAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<DeliveryAddress>(
                "KSP_SpinRiseScrapSales_DeliveryAddress_GetList",
                commandType: CommandType.StoredProcedure);
        }

        public async Task<DeliveryAddress?> GetAsync(string slCode, string delCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<DeliveryAddress>(
                "KSP_SpinRiseScrapSales_DeliveryAddress_GetList",
                new { SlCode = slCode, DelCode = delCode },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<string> SaveAsync(DeliveryAddress a, bool isNew, SetupContext ctx)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await SetupDb.RuleChecked(() => connection.QuerySingleAsync<string>(
                "KSP_SpinRiseScrapSales_DeliveryAddress_Save",
                new
                {
                    IsNew = isNew, a.SlCode, a.DelCode, a.CompanyName, a.Add1, a.Add2, a.Add3, a.City, a.Pin,
                    a.Phone, a.GstStateCode, a.GstinNo, a.Pan, ctx.UserId
                },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<SetupDeleteResult> DeleteAsync(string slCode, string delCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<SetupDeleteResult>(
                "KSP_SpinRiseScrapSales_DeliveryAddress_Delete",
                new { SlCode = slCode, DelCode = delCode },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<LookupItem>> GetCustomerLookupAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<LookupItem>(
                "KSP_SpinRiseScrapSales_Customer_Lookup",
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<LookupItem>> GetGstStateLookupAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<LookupItem>(
                "KSP_SpinRiseScrapSales_GstState_Lookup",
                commandType: CommandType.StoredProcedure);
        }
    }
}
