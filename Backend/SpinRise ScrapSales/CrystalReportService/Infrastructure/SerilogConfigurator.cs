using System;
using System.Configuration;
using System.IO;
using System.Web.Hosting;
using Serilog;

namespace CrystalReportService.Infrastructure
{
    /// <summary>Configures the global Serilog logger (console + rolling file).</summary>
    public static class SerilogConfigurator
    {
        public static void Configure()
        {
            var logFolder = ConfigurationManager.AppSettings["Crystal:LogFolder"] ?? "Logs";
            var basePath = HostingEnvironment.ApplicationPhysicalPath ?? AppDomain.CurrentDomain.BaseDirectory;
            var fullFolder = Path.IsPathRooted(logFolder) ? logFolder : Path.Combine(basePath, logFolder);
            Directory.CreateDirectory(fullFolder);

            Log.Logger = new LoggerConfiguration()
                .MinimumLevel.Information()
                .Enrich.FromLogContext()
                .WriteTo.Console(
                    outputTemplate: "{Timestamp:yyyy-MM-dd HH:mm:ss.fff} [{Level:u3}] {SourceContext} {Message:lj}{NewLine}{Exception}")
                .WriteTo.File(
                    path: Path.Combine(fullFolder, "crystal-report-service-.log"),
                    rollingInterval: RollingInterval.Day,
                    retainedFileCountLimit: 30,
                    outputTemplate: "{Timestamp:yyyy-MM-dd HH:mm:ss.fff zzz} [{Level:u3}] {SourceContext} {Message:lj}{NewLine}{Exception}")
                .CreateLogger();
        }
    }
}
