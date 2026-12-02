using Microsoft.AspNetCore.Mvc;
using SpinRiseScrapSales.Domain.Entities.Setup;

namespace SpinRiseScrapSales.Api.Controllers;

// What the Scrap Sales screen controllers (Masters, Setup) share on top of BaseApiController:
// the Excel export request and who is saving.
public abstract class ScrapScreenController : BaseApiController
{
    protected const string ExcelType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    /// <summary>The rows the screen shows (its search and sort applied), by row key.</summary>
    public class ExportRequest
    {
        public List<string> Keys { get; set; } = new();
    }

    // Excel export covers the whole filtered list, in the screen's order — not only the visible page.
    protected static IEnumerable<T> Pick<T>(IEnumerable<T> rows, ExportRequest request, Func<T, string> key)
    {
        var byKey = rows.GroupBy(r => key(r).Trim(), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(g => g.Key, g => new Queue<T>(g), StringComparer.OrdinalIgnoreCase);
        foreach (var wanted in request.Keys)
            if (byKey.TryGetValue(wanted.Trim(), out var matches) && matches.Count > 0)
                yield return matches.Dequeue();
    }

    // The logged-in user's USER_ID (VB: usrid). Standalone Scrap Sales has no JWT yet, so the front
    // end sends it in X-User-Id; inside Spinrise this becomes User.FindFirstValue(SpinriseClaims.UserId).
    protected string CurrentUserId() =>
        Request.Headers["X-User-Id"].FirstOrDefault()?.Trim() ?? string.Empty;

    // The logged-in division (VB: divcode), sent in X-Div-Code for the same reason;
    // inside Spinrise this becomes User.FindFirstValue(SpinriseClaims.DivCode).
    protected string CurrentDivCode() =>
        Request.Headers["X-Div-Code"].FirstOrDefault()?.Trim() ?? string.Empty;

    // User, division and client address for the procedures' USER_ID / audit columns (VB: usrid,
    // divcode, IPAddress, iphost). The browser's host name is not known, so Host is the address too.
    protected SetupContext CurrentContext()
    {
        var ip = HttpContext.Connection.RemoteIpAddress?.MapToIPv4().ToString();
        return new SetupContext { UserId = CurrentUserId(), DivCode = CurrentDivCode(), Ip = ip, Host = ip };
    }
}
