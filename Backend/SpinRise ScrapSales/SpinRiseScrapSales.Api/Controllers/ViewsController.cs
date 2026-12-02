using Microsoft.AspNetCore.Mvc;

namespace SpinRiseScrapSales.Api.Controllers;

// Scrap Sales > Views menu. Module 15 has no "Views" group in ModuleMenu on JAT (26-Nov-2026);
// kept so every menu area has its place. Its DTOs, services and repositories live in the
// "Views" folder of each project.
[Route("api/v1/scrap-sales/views")]
public class ViewsController : BaseApiController
{
}
