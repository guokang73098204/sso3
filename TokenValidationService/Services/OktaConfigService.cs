using System;
using System.Threading.Tasks;
using EvcOutlookWebAddInWeb.Models;
using EvcOutlookWebAddInWeb.Repositories;

namespace EvcOutlookWebAddInWeb.Services
{
    /// <summary>
    /// Service implementation for OKTA Configuration business logic
    /// </summary>
    public class OktaConfigService : IOktaConfigService
    {
        private readonly IOktaConfigRepository _repository;

        /// <summary>
        /// Constructor with dependency injection
        /// </summary>
        /// <param name="repository">OKTA configuration repository</param>
        public OktaConfigService(IOktaConfigRepository repository)
        {
            _repository = repository ?? throw new ArgumentNullException(nameof(repository));
        }

        /// <summary>
        /// Get OKTA configuration by Customer ID (CID)
        /// </summary>
        public async Task<OktaConfigDto> GetConfigurationByCidAsync(Guid cid)
        {
            if (cid == Guid.Empty)
            {
                throw new ArgumentException("CID cannot be empty", nameof(cid));
            }

            return await _repository.GetByCidAsync(cid);
        }
    }
}
