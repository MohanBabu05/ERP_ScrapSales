using System;
using System.Collections.Generic;
using System.Web.Http.Dependencies;
using Microsoft.Extensions.DependencyInjection;

namespace CrystalReportService.App_Start
{
    /// <summary>
    /// Adapts Microsoft.Extensions.DependencyInjection to Web API's IDependencyResolver,
    /// giving each request its own DI scope.
    /// </summary>
    public sealed class ScopedDependencyResolver : IDependencyResolver
    {
        private readonly IServiceProvider _root;

        public ScopedDependencyResolver(IServiceProvider root) => _root = root;

        public IDependencyScope BeginScope() => new Scope(_root.CreateScope());

        public object GetService(Type serviceType) => _root.GetService(serviceType);

        public IEnumerable<object> GetServices(Type serviceType) => _root.GetServices(serviceType);

        public void Dispose() { /* root provider lives for the app lifetime */ }

        private sealed class Scope : IDependencyScope
        {
            private readonly IServiceScope _scope;
            public Scope(IServiceScope scope) => _scope = scope;

            public object GetService(Type serviceType) => _scope.ServiceProvider.GetService(serviceType);

            public IEnumerable<object> GetServices(Type serviceType) => _scope.ServiceProvider.GetServices(serviceType);

            public void Dispose() => _scope.Dispose();
        }
    }
}
