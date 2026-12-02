namespace CrystalReportService.Models
{
    /// <summary>Uniform error body returned for every non-2xx response.</summary>
    public sealed class ApiError
    {
        public ApiError(string code, string message)
        {
            Code = code;
            Message = message;
        }

        /// <summary>Stable machine-readable code, e.g. "REPORT_NOT_FOUND".</summary>
        public string Code { get; }

        /// <summary>Human-readable, sanitised message (never a raw Crystal stack trace).</summary>
        public string Message { get; }
    }
}
