using CrystalReportService.Models;

namespace CrystalReportService.Services
{
    /// <summary>The generic rendering contract. One method renders any .rpt.</summary>
    public interface IReportEngine
    {
        RenderResult Render(RenderRequest request);
    }
}
