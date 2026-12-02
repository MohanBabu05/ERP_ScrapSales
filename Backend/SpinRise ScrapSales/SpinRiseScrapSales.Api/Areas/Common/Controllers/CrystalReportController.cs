using Microsoft.AspNetCore.Mvc;
using Microsoft.Data.SqlClient;
using SpinRiseScrapSales.Api.Controllers;
using SpinRiseScrapSales.Application.Areas.Common.Reporting.DTOs;
using SpinRiseScrapSales.Application.Areas.Common.Reporting.Interfaces;

namespace SpinRiseScrapSales.Api.Areas.Common.Controllers;

// Generic Crystal print gateway — same route and body as Spinrise's ReportsController
// (POST api/v1/reports/render), so the web helper (shared/api/crystalReportApi.ts) is identical on
// both sides. React posts { reportPath, parameters, exportFormat }; this forwards to the
// CrystalReportService (.NET Framework 4.8, Backend\SpinRise ScrapSales\CrystalReportService) and
// streams the PDF back. A new report needs no new endpoint: its .rpt goes under the service's
// Reports folder and the screen passes its ReportPath.
// Spinrise marks it [Authorize] + [ScreenRight] and takes the database from the token; standalone
// Scrap Sales has no JWT yet, so the database is the API's own connection string (JAT).
[Area("Common")]
[Route("api/v1/reports")]
public class CrystalReportController : BaseApiController
{
    private readonly ICrystalReportClient _client;
    private readonly IConfiguration _configuration;

    public CrystalReportController(ICrystalReportClient client, IConfiguration configuration)
    {
        _client = client;
        _configuration = configuration;
    }

    /// <summary>POST /api/v1/reports/render — returns the rendered document (PDF by default).</summary>
    [HttpPost("render")]
    public async Task<IActionResult> Render([FromBody] CrystalReportRequest request, CancellationToken cancellationToken)
    {
        if (request is null || string.IsNullOrWhiteSpace(request.ReportPath))
            return FailResponse("ReportPath is required.");

        // Isolation: never trust a database sent by the browser.
        request.Database = CurrentDatabase();

        var result = await _client.RenderAsync(request, cancellationToken);
        return File(result.Content, result.ContentType, result.FileName);
    }

    // Standalone: the database of the API's connection string. Inside Spinrise this becomes
    // HttpContext.Items[SpinriseClaims.DbName] (the logged-in company's database).
    private string? CurrentDatabase()
    {
        var connectionString = _configuration.GetConnectionString("DefaultConnection");
        if (string.IsNullOrWhiteSpace(connectionString)) return null;
        var database = new SqlConnectionStringBuilder(connectionString).InitialCatalog;
        return string.IsNullOrWhiteSpace(database) ? null : database;
    }
}
