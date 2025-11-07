using System;
using System.Threading.Tasks;
using EvcOutlookWebAddInWeb.Models;

namespace EvcOutlookWebAddInWeb.Repositories
{
    /// <summary>
    /// Repository interface for OKTA Configuration data access using stored procedures
    /// </summary>
    public interface IOktaConfigRepository
    {
        /// <summary>
        /// Get OKTA configuration by Customer ID (CID)
        /// </summary>
        /// <param name="cid">Customer Identifier (GUID)</param>
        /// <returns>OKTA configuration or null if not found</returns>
        Task<OktaConfigDto> GetByCidAsync(Guid cid);
    }
}
