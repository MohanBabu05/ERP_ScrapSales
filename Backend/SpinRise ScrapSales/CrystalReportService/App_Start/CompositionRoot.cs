using CrystalReportService.Config;
using CrystalReportService.Services;
using Microsoft.Extensions.DependencyInjection;

namespace CrystalReportService.App_Start
{
    /// <summary>
    /// The one place services are registered (SOLID: composition root). Uses
    /// Microsoft.Extensions.DependencyInjection so registrations read the same way
    /// as the .NET 8 side of Spinrise.
    /// </summary>
    public static class CompositionRoot
    {
        public static System.IServiceProvider Build()
        {
            var services = new ServiceCollection();

            // Options — loaded + validated once, shared as a singleton.
            var options = ConfigurationLoader.Load();
            services.AddSingleton(options);

            // Cross-cutting singletons.
            services.AddSingleton<IReportLocator, ReportLocator>();
            services.AddSingleton<IReportConcurrencyGate, ReportConcurrencyGate>();

            // The engine is stateless per call — safe as a singleton, it news up a
            // fresh ReportDocument every Render.
            services.AddSingleton<IReportEngine, CrystalReportEngine>();

            // Controllers must be registered so the resolver can construct them.
            services.AddTransient<Controllers.ReportController>();
            services.AddTransient<Controllers.HealthController>();

            return services.BuildServiceProvider();
        }
    }
}
