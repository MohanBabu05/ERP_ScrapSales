using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Web.Http;
using CrystalReportService.Models;
using CrystalReportService.Services;

namespace CrystalReportService.Controllers
{
    /// <summary>
    /// The one and only render endpoint. POST a RenderRequest, receive the exported
    /// document (PDF by default). Generic for every report in the ERP.
    /// </summary>
    [RoutePrefix("api/report")]
    public sealed class ReportController : ApiController
    {
        private readonly IReportEngine _engine;

        public ReportController(IReportEngine engine) => _engine = engine;

        /// <summary>POST /api/report/render</summary>
        [HttpPost]
        [Route("render")]
        public HttpResponseMessage Render([FromBody] RenderRequest request)
        {
            // Exceptions bubble to GlobalExceptionHandler, which maps them to
            // structured ApiError responses with the correct HTTP status.
            var result = _engine.Render(request);

            var response = new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new ByteArrayContent(result.Content)
            };
            response.Content.Headers.ContentType = new MediaTypeHeaderValue(result.ContentType);
            response.Content.Headers.ContentDisposition =
                new ContentDispositionHeaderValue("inline") { FileName = result.FileName };
            return response;
        }
    }
}
