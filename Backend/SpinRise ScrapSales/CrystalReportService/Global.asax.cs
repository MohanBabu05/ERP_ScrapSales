using System;
using System.Web;
using System.Web.Http;
using CrystalReportService.App_Start;
using CrystalReportService.Infrastructure;
using Serilog;

namespace CrystalReportService
{
    /// <summary>
    /// Application entry point. Composes the DI container, configures logging and
    /// Web API routing/formatters, and guarantees Serilog is flushed on shutdown.
    /// </summary>
    public class WebApiApplication : HttpApplication
    {
        protected void Application_Start()
        {
            // First, before anything can touch a CrystalDecisions type: lets the service
            // run on whichever Crystal 13.x runtime this host has (see the class comment).
            CrystalAssemblyResolver.Register();

            SerilogConfigurator.Configure();
            Log.Information("CrystalReportService starting up.");

            // Build the DI container once; Web API resolves controllers from it.
            var provider = CompositionRoot.Build();
            GlobalConfiguration.Configure(config => WebApiConfig.Register(config, provider));

            Log.Information("CrystalReportService started.");
        }

        protected void Application_End()
        {
            Log.Information("CrystalReportService shutting down.");
            Log.CloseAndFlush();
        }
    }
}
