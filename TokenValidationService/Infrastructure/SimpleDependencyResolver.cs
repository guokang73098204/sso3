using System;
using System.Collections.Generic;
using System.Web.Http.Dependencies;
using EvcOutlookWebAddInWeb.Repositories;
using EvcOutlookWebAddInWeb.Services;

namespace EvcOutlookWebAddInWeb.Infrastructure
{
    /// <summary>
    /// Dependency Injection container for Web API
    /// </summary>
    public class SimpleDependencyResolver : IDependencyResolver
    {
        private readonly Dictionary<Type, Func<object>> _registrations = new Dictionary<Type, Func<object>>();

        public SimpleDependencyResolver()
        {
            // Register dependencies using stored procedures (no EF)
            
            // Repositories - connection string comes from Web.config
            _registrations[typeof(IOktaConfigRepository)] = () => new OktaConfigRepository();

            // Services
            _registrations[typeof(IOktaConfigService)] = () => 
                new OktaConfigService(new OktaConfigRepository());
        }

        public object GetService(Type serviceType)
        {
            if (_registrations.ContainsKey(serviceType))
            {
                return _registrations[serviceType]();
            }

            return null;
        }

        public IEnumerable<object> GetServices(Type serviceType)
        {
            if (_registrations.ContainsKey(serviceType))
            {
                yield return _registrations[serviceType]();
            }
        }

        public IDependencyScope BeginScope()
        {
            return this;
        }

        public void Dispose()
        {
            // Cleanup if needed
        }
    }
}
