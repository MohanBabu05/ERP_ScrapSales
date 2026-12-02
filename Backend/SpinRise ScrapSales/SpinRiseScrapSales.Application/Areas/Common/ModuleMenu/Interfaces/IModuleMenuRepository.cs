using SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.DTOs;

namespace SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.Interfaces;

public interface IModuleMenuRepository
{
    Task<IReadOnlyList<ModuleMenuItemDto>> GetModuleMenuAsync(int moduleNo);
}
