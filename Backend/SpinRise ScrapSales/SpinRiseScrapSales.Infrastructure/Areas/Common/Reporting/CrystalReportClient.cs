using System.Net.Http.Json;
using System.Text.Json;
using SpinRiseScrapSales.Application.Areas.Common.Reporting.DTOs;
using SpinRiseScrapSales.Application.Areas.Common.Reporting.Interfaces;
using SpinRiseScrapSales.Application.Common;

namespace SpinRiseScrapSales.Infrastructure.Areas.Common.Reporting;

/// <summary>
/// Typed HttpClient that forwards a render request to the CrystalReportService
/// (POST api/report/render) and returns the rendered document. Registered with AddHttpClient in
/// Program.cs (BaseAddress / timeout from appsettings "CrystalReportService"). A pure passthrough,
/// copied from Spinrise's CrystalReportClient; the only difference is that an upstream failure is
/// raised as BusinessRuleException so Scrap's ExceptionHandlingMiddleware shows its message (400)
/// instead of the generic 500 text.
/// </summary>
public sealed class CrystalReportClient : ICrystalReportClient
{
    private readonly HttpClient _http;

    public CrystalReportClient(HttpClient http)
    {
        _http = http;
    }

    public async Task<CrystalReportResult> RenderAsync(
        CrystalReportRequest request, CancellationToken cancellationToken = default)
    {
        HttpResponseMessage response;
        try
        {
            response = await _http.PostAsJsonAsync("api/report/render", request, cancellationToken);
        }
        catch (HttpRequestException ex)
        {
            throw new BusinessRuleException(
                $"Cannot reach the Crystal Report Service at {_http.BaseAddress}. Check that it is running. ({ex.Message})");
        }
        catch (TaskCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            throw new BusinessRuleException(
                $"The Crystal Report Service did not answer within {_http.Timeout.TotalSeconds:0} seconds.");
        }

        using (response)
        {
            if (!response.IsSuccessStatusCode)
            {
                var body = await response.Content.ReadAsStringAsync(cancellationToken);
                // The message carries the upstream status + code (REPORT_NOT_FOUND, MISSING_PARAMETER …).
                throw new BusinessRuleException(
                    $"Report render failed (upstream {(int)response.StatusCode}): {ExtractMessage(body)}");
            }

            var bytes = await response.Content.ReadAsByteArrayAsync(cancellationToken);
            var contentType = response.Content.Headers.ContentType?.MediaType ?? "application/pdf";
            var fileName = response.Content.Headers.ContentDisposition?.FileNameStar
                           ?? response.Content.Headers.ContentDisposition?.FileName?.Trim('"')
                           ?? "report.pdf";

            return new CrystalReportResult { Content = bytes, ContentType = contentType, FileName = fileName };
        }
    }

    /// <summary>Pulls the human message out of the service's { code, message } error body.</summary>
    private static string ExtractMessage(string body)
    {
        if (string.IsNullOrWhiteSpace(body)) return "no response body.";
        try
        {
            using var doc = JsonDocument.Parse(body);
            if (doc.RootElement.TryGetProperty("message", out var m) && m.ValueKind == JsonValueKind.String)
                return m.GetString() ?? body;
        }
        catch (JsonException) { /* not JSON — return raw */ }
        return body;
    }
}
