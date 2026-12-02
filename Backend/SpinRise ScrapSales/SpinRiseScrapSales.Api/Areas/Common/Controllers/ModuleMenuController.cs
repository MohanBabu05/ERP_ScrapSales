using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Api.Controllers;
using SpinRiseScrapSales.Application.Areas.Common.ModuleMenu.Interfaces;

namespace SpinRiseScrapSales.Api.Areas.Common.Controllers;

// Per-module sidebar menu, read from the legacy ModuleMenu table through
// ksp_COMMON_GetModuleMenu. Same route, query and response as Spinrise's
// ModuleMenuController, so the sidebar code is identical on both sides.
// Spinrise marks it [Authorize]; standalone Scrap Sales has no JWT yet.
[Area("Common")]
[Route("api/v1/common/module-menu")]
public class ModuleMenuController : BaseApiController
{
    private readonly IModuleMenuService _service;

    public ModuleMenuController(IModuleMenuService service)
    {
        _service = service;
    }

    [HttpGet]
    public async Task<IActionResult> Get([FromQuery] int moduleNo)
    {
        var result = await _service.GetModuleMenuAsync(moduleNo);
        return OkResponse(result);
    }
}
