using System.Data;

namespace SpinRiseScrapSales.Application.Interfaces
{
    public interface IDbConnectionFactory
    {
        IDbConnection CreateConnection();
    }
}
