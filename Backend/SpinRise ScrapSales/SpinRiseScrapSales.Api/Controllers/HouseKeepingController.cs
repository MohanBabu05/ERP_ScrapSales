using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Application.DTOs.HouseKeeping;
using SpinRiseScrapSales.Application.Interfaces.HouseKeeping;

namespace SpinRiseScrapSales.Api.Controllers;

// Scrap Sales > House Keeping menu (ModuleMenu group "House Keeping": Parameter, Processing Date;
// Help is not part of the web application). Every House Keeping screen's actions go in this
// controller; its DTOs, services and repositories live in the "HouseKeeping" folder of each project.
// Errors are turned into ApiResponse by ExceptionHandlingMiddleware.
[Route("api/v1/scrap-sales/housekeeping")]
public class HouseKeepingController : ScrapScreenController
{
    private readonly IHouseKeepingService _service;

    public HouseKeepingController(IHouseKeepingService service)
    {
        _service = service;
    }

    // ------------- Parameter (mnuparameter, dbo.ig_wparam) -------------
    // One row for each division: data is null when the logged-in division has none yet.

    [HttpGet("parameter")]
    public async Task<IActionResult> GetParameter() =>
        OkResponse(await _service.GetParameterAsync(CurrentDivCode()));

    [HttpPost("parameter")]
    public async Task<IActionResult> AddParameter([FromBody] ParameterRequest request)
    {
        await _service.SaveParameterAsync(CurrentDivCode(), request, isNew: true);
        return OkResponse("Parameter saved successfully.");
    }

    [HttpPut("parameter")]
    public async Task<IActionResult> UpdateParameter([FromBody] ParameterRequest request)
    {
        await _service.SaveParameterAsync(CurrentDivCode(), request, isNew: false);
        return OkResponse("Parameter updated successfully.");
    }

    // ------------- Processing Date (mnupdt) -------------
    // Checks a new processing date and returns its financial year; the date itself belongs to the session.

    [HttpGet("processing-date/check")]
    public async Task<IActionResult> CheckProcessingDate([FromQuery] DateTime? date) =>
        OkResponse(await _service.CheckProcessingDateAsync(date));
}
