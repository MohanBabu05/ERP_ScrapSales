using System.Net;
using System.Net.Http;
using System.Web.Http.ExceptionHandling;
using CrystalReportService.Models;
using CrystalReportService.Services.Exceptions;
using Serilog;

namespace CrystalReportService.Infrastructure
{
    /// <summary>
    /// Last-chance handler: turns any unhandled exception into a structured ApiError
    /// with the right HTTP status, and logs it. Sanitises — never returns a raw
    /// Crystal stack trace to the caller.
    /// </summary>
    public sealed class GlobalExceptionHandler : ExceptionHandler
    {
        private readonly ILogger _log = Log.ForContext<GlobalExceptionHandler>();

        public override void Handle(ExceptionHandlerContext context)
        {
            var request = context.Request;

            if (context.Exception is CrystalRenderException cre)
            {
                _log.Warning(cre, "Render failed [{Code}] -> {Status}", cre.Code, (int)cre.Status);
                context.Result = new ErrorResult(request, cre.Status, new ApiError(cre.Code, cre.Message));
                return;
            }

            _log.Error(context.Exception, "Unhandled exception in CrystalReportService.");
            context.Result = new ErrorResult(request, HttpStatusCode.InternalServerError,
                new ApiError("UNHANDLED", "An unexpected error occurred while rendering the report."));
        }

        private sealed class ErrorResult : System.Web.Http.IHttpActionResult
        {
            private readonly HttpRequestMessage _request;
            private readonly HttpStatusCode _status;
            private readonly ApiError _error;

            public ErrorResult(HttpRequestMessage request, HttpStatusCode status, ApiError error)
            {
                _request = request;
                _status = status;
                _error = error;
            }

            public System.Threading.Tasks.Task<HttpResponseMessage> ExecuteAsync(
                System.Threading.CancellationToken cancellationToken)
            {
                var response = _request.CreateResponse(_status, _error);
                return System.Threading.Tasks.Task.FromResult(response);
            }
        }
    }
}
