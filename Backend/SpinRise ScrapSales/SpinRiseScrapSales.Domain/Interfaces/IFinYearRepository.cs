namespace SpinRiseScrapSales.Domain.Interfaces
{
    public interface IFinYearRepository
    {
        Task<DateOnly?> GetYearEndAsync(DateOnly selectedDate);
    }
}
