using SpinRiseScrapSales.Domain.Entities.HouseKeeping;

namespace SpinRiseScrapSales.Domain.Interfaces.HouseKeeping
{
    public interface IHouseKeepingRepository
    {
        Task<ScrapParameter?> GetParameterAsync(string divCode);
        Task SaveParameterAsync(string divCode, ScrapParameter parameter, bool isNew);
        Task<ProcessingDateInfo> CheckProcessingDateAsync(DateTime? date);
    }
}
