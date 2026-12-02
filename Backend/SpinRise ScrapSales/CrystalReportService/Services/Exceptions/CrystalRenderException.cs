using System;
using System.Net;

namespace CrystalReportService.Services.Exceptions
{
    /// <summary>
    /// Single typed exception for the whole render pipeline. Carries a stable error
    /// code and the HTTP status the API should return, so the controller maps errors
    /// declaratively instead of catching many exception types.
    /// </summary>
    public sealed class CrystalRenderException : Exception
    {
        public CrystalRenderException(string code, HttpStatusCode status, string message, Exception inner = null)
            : base(message, inner)
        {
            Code = code;
            Status = status;
        }

        public string Code { get; }

        public HttpStatusCode Status { get; }

        // ── Factory helpers — one per documented failure mode ────────────────────

        public static CrystalRenderException ReportNotFound(string reportPath) =>
            new CrystalRenderException("REPORT_NOT_FOUND", HttpStatusCode.NotFound,
                $"Report not found: '{reportPath}'.");

        public static CrystalRenderException InvalidReportPath(string reportPath) =>
            new CrystalRenderException("INVALID_REPORT_PATH", HttpStatusCode.BadRequest,
                $"Report path is invalid or escapes the reports root: '{reportPath}'.");

        public static CrystalRenderException MissingParameter(string name) =>
            new CrystalRenderException("MISSING_PARAMETER", HttpStatusCode.BadRequest,
                $"Required report parameter '{name}' was not supplied.");

        public static CrystalRenderException InvalidParameter(string name, string detail) =>
            new CrystalRenderException("INVALID_PARAMETER", HttpStatusCode.BadRequest,
                $"Parameter '{name}' is invalid: {detail}");

        public static CrystalRenderException DatabaseLoginFailed(Exception inner) =>
            new CrystalRenderException("DB_LOGIN_FAILED", HttpStatusCode.BadGateway,
                "Database logon failed while opening the report.", inner);

        public static CrystalRenderException ReportLoadFailed(string reportPath, Exception inner) =>
            new CrystalRenderException("REPORT_LOAD_FAILED", HttpStatusCode.InternalServerError,
                $"Failed to load report '{reportPath}'.", inner);

        /// <summary>
        /// Crystal's own ParameterFieldCurrentValueException ("Missing parameter values"),
        /// raised from inside ExportToStream. Deliberately classified as MISSING_PARAMETER/400
        /// rather than EXPORT_FAILED/500: it is a bad *request*, not a server or transient COM
        /// fault, so it must NOT enter CrystalReportEngine.IsTransient()'s retry loop -- confirmed
        /// 02-Sep-2026 that it never self-resolves (3 of 3 attempts failed identically on each of
        /// budgetitem.rpt, "RFQ List.rpt" and Servicepo_TRN_Print.rpt), so retrying only burned
        /// ~3s and 3 Crystal print jobs per doomed call.
        ///
        /// CrystalParameterBinder cannot pre-empt this: it skips any parameter the request omits
        /// when def.HasCurrentValue || def.DefaultValues.Count > 0, and that stays true for
        /// SP-bound parameters whose values VerifyDatabase() has already reset -- so the report
        /// looks satisfied at bind time and only fails at export.
        /// </summary>
        public static CrystalRenderException MissingParameterValues(string declaredParameters, Exception inner) =>
            new CrystalRenderException("MISSING_PARAMETER", HttpStatusCode.BadRequest,
                "The report requires parameter values that were not supplied. Declared parameters: "
                + declaredParameters + ".", inner);

        public static CrystalRenderException ExportFailed(Exception inner) =>
            new CrystalRenderException("EXPORT_FAILED", HttpStatusCode.InternalServerError,
                "Failed to export the report.", inner);

        public static CrystalRenderException Busy() =>
            new CrystalRenderException("SERVICE_BUSY", HttpStatusCode.ServiceUnavailable,
                "The report service is at capacity. Please retry shortly.");

        public static CrystalRenderException RuntimeFailure(Exception inner) =>
            new CrystalRenderException("CRYSTAL_RUNTIME_ERROR", HttpStatusCode.InternalServerError,
                "The Crystal Reports runtime raised an error.", inner);
    }
}
