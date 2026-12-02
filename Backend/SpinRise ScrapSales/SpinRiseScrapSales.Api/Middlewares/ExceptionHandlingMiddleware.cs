using System.Text.Json;
using SpinRiseScrapSales.Api.Models;
using SpinRiseScrapSales.Application.Common;

namespace SpinRiseScrapSales.Api.Middlewares;

// Turns the errors a service raises on purpose into the same ApiResponse envelope every
// endpoint returns, so the screen can show the message ("Unit Code cannot be repeated.").
// Anything unexpected is logged and returned as a plain 500 without the stack trace.
public class ExceptionHandlingMiddleware
{
    private static readonly JsonSerializerOptions JsonOptions = new(JsonSerializerDefaults.Web);

    private readonly RequestDelegate _next;
    private readonly ILogger<ExceptionHandlingMiddleware> _logger;

    public ExceptionHandlingMiddleware(RequestDelegate next, ILogger<ExceptionHandlingMiddleware> logger)
    {
        _next = next;
        _logger = logger;
    }

    public async Task InvokeAsync(HttpContext context)
    {
        try
        {
            await _next(context);
        }
        catch (Exception ex)
        {
            var (status, message) = ex switch
            {
                BusinessRuleException => (StatusCodes.Status400BadRequest, ex.Message),
                NotFoundException     => (StatusCodes.Status404NotFound, ex.Message),
                ConflictException     => (StatusCodes.Status409Conflict, ex.Message),
                _                     => (StatusCodes.Status500InternalServerError, "An unexpected error occurred. Please try again."),
            };

            if (status == StatusCodes.Status500InternalServerError)
                _logger.LogError(ex, "Unhandled error on {Method} {Path}", context.Request.Method, context.Request.Path);

            context.Response.StatusCode = status;
            context.Response.ContentType = "application/json";
            await context.Response.WriteAsync(JsonSerializer.Serialize(ApiResponse.Fail(message), JsonOptions));
        }
    }
}
