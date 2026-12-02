using System.Data;
using Dapper;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Application.Common;
using SpinRiseScrapSales.Application.Interfaces;
using SpinRiseScrapSales.Domain.Entities.Setup;
using SpinRiseScrapSales.Domain.Interfaces.Setup;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Scrap Sales > Setup > Product Type — dbo.ig_producttype. Scripts for every procedure below
    // are in "SQL Script/Setup/Product Type" (KSP_SpinRiseScrapSales_ProductType_*.sql, _Notify_Lookup.sql).
    public class ProductTypeRepository : IProductTypeRepository
    {
        private readonly IDbConnectionFactory _connectionFactory;

        public ProductTypeRepository(IDbConnectionFactory connectionFactory)
        {
            _connectionFactory = connectionFactory;
        }

        public async Task<IEnumerable<ProductType>> GetListAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<ProductType>(
                "KSP_SpinRiseScrapSales_ProductType_GetList",
                new { Code = (string?)null },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<ProductType?> GetByCodeAsync(string code)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstOrDefaultAsync<ProductType>(
                "KSP_SpinRiseScrapSales_ProductType_GetList",
                new { Code = code },
                commandType: CommandType.StoredProcedure);
        }

        public async Task AddAsync(ProductType productType, string userId)
        {
            using var connection = _connectionFactory.CreateConnection();
            await ExecuteRuleCheckedAsync(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_ProductType_Add",
                new
                {
                    productType.Code,
                    productType.Description,
                    productType.ProductCat,
                    productType.Blended,
                    productType.NotifyCode,
                    productType.TcsPer,
                    UserId = userId
                },
                commandType: CommandType.StoredProcedure));
        }

        public async Task UpdateAsync(ProductType productType, string userId)
        {
            using var connection = _connectionFactory.CreateConnection();
            await ExecuteRuleCheckedAsync(() => connection.ExecuteAsync(
                "KSP_SpinRiseScrapSales_ProductType_Update",
                new
                {
                    productType.Code,
                    productType.ProductCat,
                    productType.Blended,
                    productType.NotifyCode,
                    productType.TcsPer,
                    UserId = userId
                },
                commandType: CommandType.StoredProcedure));
        }

        public async Task<ProductTypeDeleteResult> DeleteAsync(string code, string divCode)
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryFirstAsync<ProductTypeDeleteResult>(
                "KSP_SpinRiseScrapSales_ProductType_Delete",
                new { Code = code, DivCode = divCode },
                commandType: CommandType.StoredProcedure);
        }

        public async Task<IEnumerable<LookupItem>> GetNotifyLookupAsync()
        {
            using var connection = _connectionFactory.CreateConnection();
            return await connection.QueryAsync<LookupItem>(
                "KSP_SpinRiseScrapSales_Notify_Lookup",
                commandType: CommandType.StoredProcedure);
        }

        // RAISERROR(..., 16, 1) in the procedures arrives as SqlException number 50000;
        // its text is the rule message the user should see.
        private static async Task ExecuteRuleCheckedAsync(Func<Task<int>> action)
        {
            try
            {
                await action();
            }
            catch (SqlException ex) when (ex.Number == 50000)
            {
                throw new BusinessRuleException(ex.Message);
            }
        }
    }
}
