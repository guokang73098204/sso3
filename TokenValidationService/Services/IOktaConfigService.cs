using System;
using System.Threading.Tasks;
using EvcOutlookWebAddInWeb.Models;

namespace EvcOutlookWebAddInWeb.Services
{
    /// <summary>
    /// Service interface for OKTA Configuration business logic
    /// </summary>
    public interface IOktaConfigService
    {
        /// <summary>
        /// Get OKTA configuration for a specific customer
        /// </summary>
        /// <param name="cid">Customer Identifier (GUID)</param>
        /// <returns>OKTA configuration or null if not found</returns>
        Task<OktaConfigDto> GetConfigurationByCidAsync(Guid cid);
    }
}
