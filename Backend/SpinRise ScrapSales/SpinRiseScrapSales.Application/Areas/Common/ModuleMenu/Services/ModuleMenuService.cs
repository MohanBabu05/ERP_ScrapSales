using SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.DTOs;
using SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.Interfaces;

namespace SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.Services;

public class ModuleMenuService : IModuleMenuService
{
    private readonly IModuleMenuRepository _repo;

    public ModuleMenuService(IModuleMenuRepository repo)
    {
        _repo = repo;
    }

    public Task<IReadOnlyList<ModuleMenuItemDto>> GetModuleMenuAsync(int moduleNo) =>
        _repo.GetModuleMenuAsync(moduleNo);
}
