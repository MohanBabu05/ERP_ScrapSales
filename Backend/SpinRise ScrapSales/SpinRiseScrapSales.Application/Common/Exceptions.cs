namespace SpinRiseScrapSales.Application.Common
{
    // Errors a service raises on purpose. ExceptionHandlingMiddleware turns each into an
    // ApiResponse with the matching status code, so the screen shows the message as-is.

    /// <summary>A business rule failed (e.g. "Unit Code cannot be repeated.") — HTTP 400.</summary>
    public class BusinessRuleException : Exception
    {
        public BusinessRuleException(string message) : base(message) { }
    }

    /// <summary>The record does not exist — HTTP 404.</summary>
    public class NotFoundException : Exception
    {
        public NotFoundException(string message) : base(message) { }
    }

    /// <summary>The record is in use and cannot be changed or deleted — HTTP 409.</summary>
    public class ConflictException : Exception
    {
        public ConflictException(string message) : base(message) { }
    }
}
