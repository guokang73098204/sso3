using System;
using System.Threading.Tasks;
using EvcOutlookWebAddInWeb.Models;
using EvcOutlookWebAddInWeb.Repositories;

namespace EvcOutlookWebAddInWeb.Services
{
    public class OktaConfigService : IOktaConfigService
    {
        private readonly IOktaConfigRepository _repository;

        public OktaConfigService(IOktaConfigRepository repository)
        {
            _repository = repository ?? throw new ArgumentNullException(nameof(repository));
        }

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
