using System;
using System.Web.Http;
using System.Web.Http.ExceptionHandling;
using CrystalReportService.Infrastructure;
using Newtonsoft.Json;
using Newtonsoft.Json.Serialization;

namespace CrystalReportService.App_Start
{
    /// <summary>Web API routing, JSON formatting, DI resolver, and error handling.</summary>
    public static class WebApiConfig
    {
        public static void Register(HttpConfiguration config, IServiceProvider provider)
        {
            // Dependency injection.
            config.DependencyResolver = new ScopedDependencyResolver(provider);

            // Attribute routing ([Route(...)] on controllers).
            config.MapHttpAttributeRoutes();

            // JSON only, camelCase, ignore nulls.
            config.Formatters.Remove(config.Formatters.XmlFormatter);
            var json = config.Formatters.JsonFormatter;
            json.SerializerSettings.ContractResolver = new CamelCasePropertyNamesContractResolver();
            json.SerializerSettings.NullValueHandling = NullValueHandling.Ignore;
            json.SerializerSettings.Formatting = Formatting.None;

            // Structured error handling.
            config.Services.Replace(typeof(IExceptionHandler), new GlobalExceptionHandler());
        }
    }
}
