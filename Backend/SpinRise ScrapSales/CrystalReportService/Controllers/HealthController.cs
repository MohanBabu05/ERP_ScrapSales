using System;
using System.Runtime.CompilerServices;
using System.Web.Http;
using CrystalDecisions.CrystalReports.Engine;

namespace CrystalReportService.Controllers
{
    /// <summary>
    /// Liveness/readiness probe. Confirms the Crystal runtime actually loads in-process
    /// (instantiating a ReportDocument) — so a broken runtime install is caught by
    /// monitoring, not by the first user.
    /// </summary>
    [RoutePrefix("api/health")]
    public sealed class HealthController : ApiController
    {
        [HttpGet]
        [Route("")]
        public IHttpActionResult Get()
        {
            try
            {
                var version = ProbeCrystalRuntime();
                return Ok(new { status = "healthy", crystalRuntime = "loaded", crystalVersion = version, timeUtc = DateTime.UtcNow });
            }
            catch (Exception ex)
            {
                return Content(System.Net.HttpStatusCode.ServiceUnavailable,
                    new { status = "unhealthy", crystalRuntime = "unavailable", error = ex.Message });
            }
        }

        // Kept out of Get() on purpose. The CrystalDecisions assemblies bind when the
        // method that references them is JIT-compiled, i.e. before its first line runs.
        // Inside Get() a missing runtime threw before the try block was entered, so the
        // probe surfaced as an opaque HTTP 500 from the global handler instead of this
        // 503 (seen 25-Sep-2026). NoInlining keeps the bind inside the try.
        [MethodImpl(MethodImplOptions.NoInlining)]
        private static string ProbeCrystalRuntime()
        {
            using (var probe = new ReportDocument())
            {
                // Touching a member forces the CrystalDecisions assemblies to load.
                var _ = probe.IsLoaded;
            }
            return typeof(ReportDocument).Assembly.GetName().Version.ToString();
        }
    }
}
