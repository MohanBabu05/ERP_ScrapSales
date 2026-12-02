using System.Data;
using Dapper;
using SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.DTOs;
using SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.Interfaces;
using SpinRiseScrapSales.Application.Interfaces;

namespace SpinRiseScrapSales.Infrastructure.Areas.Common.ModuleMenu;

// Dapper + stored procedure, as in Spinrise.Infrastructure/Areas/Common/ModuleMenu/ModuleMenuRepository.cs.
// Spinrise opens the connection through IUnitOfWork; standalone Scrap Sales uses IDbConnectionFactory.
// At merge time Spinrise's own repository is kept and this file is dropped.
public class ModuleMenuRepository : IModuleMenuRepository
{
    private readonly IDbConnectionFactory _connectionFactory;

    public ModuleMenuRepository(IDbConnectionFactory connectionFactory)
    {
        _connectionFactory = connectionFactory;
    }

    public async Task<IReadOnlyList<ModuleMenuItemDto>> GetModuleMenuAsync(int moduleNo)
    {
        using var connection = _connectionFactory.CreateConnection();

        var rows = await connection.QueryAsync<ModuleMenuItemDto>(
            "ksp_COMMON_GetModuleMenu", // Spinrise's own procedure, already on JAT
            new { ModuleNo = moduleNo },
            commandType: CommandType.StoredProcedure);

        return rows.ToList();
    }
}
