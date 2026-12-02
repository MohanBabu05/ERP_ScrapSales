using SpinRiseScrapSales.Application.DTOs.HouseKeeping;
using SpinRiseScrapSales.Domain.Entities.HouseKeeping;

namespace SpinRiseScrapSales.Application.Interfaces.HouseKeeping
{
    public interface IHouseKeepingService
    {
        Task<ScrapParameter?> GetParameterAsync(string divCode);
        Task SaveParameterAsync(string divCode, ParameterRequest request, bool isNew);
        Task<ProcessingDateInfo> CheckProcessingDateAsync(DateTime? date);
    }
}
