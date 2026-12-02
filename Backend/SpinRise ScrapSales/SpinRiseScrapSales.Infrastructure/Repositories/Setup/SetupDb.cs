using System.Reflection;
using Dapper;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Application.Common;

namespace SpinRiseScrapSales.Infrastructure.Repositories.Setup
{
    // Dapper helpers the Setup repositories share. The procedure names stay in each repository method.
    internal static class SetupDb
    {
        /// <summary>
        /// RAISERROR(..., 16, 1) in the procedures arrives as SqlException number 50000; its text is the
        /// rule message the user should see, so it becomes a BusinessRuleException (HTTP 400).
        /// <paramref name="rewrite"/> adjusts the text of procedures shared with other Spinrise modules.
        /// </summary>
        public static async Task<T> RuleChecked<T>(Func<Task<T>> action, Func<string, string>? rewrite = null)
        {
            try
            {
                return await action();
            }
            catch (SqlException ex) when (ex.Number == 50000)
            {
                throw new BusinessRuleException(rewrite is null ? ex.Message : rewrite(ex.Message));
            }
        }

        /// <summary>
        /// Procedure parameters from an entity's properties (minus <paramref name="skip"/>), plus the
        /// caller's extra values. Use when the entity's names are exactly the procedure's parameter names.
        /// </summary>
        public static DynamicParameters From(object entity, object? extra = null, params string[] skip)
        {
            var parameters = new DynamicParameters();
            foreach (var prop in entity.GetType().GetProperties(BindingFlags.Public | BindingFlags.Instance))
            {
                if (skip.Contains(prop.Name)) continue;
                parameters.Add(prop.Name, prop.GetValue(entity));
            }
            if (extra != null) parameters.AddDynamicParams(extra);
            return parameters;
        }
    }
}
