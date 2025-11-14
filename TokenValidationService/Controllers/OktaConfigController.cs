using System;
using System.Configuration;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Http;
using EvcOutlookWebAddInWeb.Models;
using EvcOutlookWebAddInWeb.Repositories;
using EvcOutlookWebAddInWeb.Services;

namespace EvcOutlookWebAddInWeb.Controllers
{
    /// <summary>
    /// API Controller for managing OKTA configurations
    /// </summary>
    [RoutePrefix("api/oktaconfig")]
    public class OktaConfigController : ApiController
    {
        private readonly IOktaConfigService _oktaConfigService;

        public OktaConfigController(): this(new OktaConfigService(new OktaConfigRepository()))
        { }

        public OktaConfigController(IOktaConfigService oktaConfigService)
        {
            _oktaConfigService = oktaConfigService ?? throw new ArgumentNullException(nameof(oktaConfigService));
        }

        /// <summary>
        /// Get OKTA configuration by Customer ID (CID)
        /// </summary>
        /// <param name="cid">Customer ID (GUID)</param>
        /// <returns>OKTA configuration</returns>
        /// <example>GET: api/oktaconfig/3fa85f64-5717-4562-b3fc-2c963f66afa6</example>
        [HttpGet]
        [Route("{cid:guid}")]
        public async Task<IHttpActionResult> GetConfigurationByCid(Guid cid)
        {
            try
            {
                if (cid == Guid.Empty)
                {
                    return BadRequest("Customer ID (CID) is required and cannot be empty");
                }

                var config = await _oktaConfigService.GetConfigurationByCidAsync(cid);

                if (config == null)
                {
                    return NotFound();
                }

                // Wrap in "okta" property
                return Ok(new { okta = config });
            }
            catch (ArgumentException ex)
            {
                return BadRequest(ex.Message);
            }
            catch (Exception ex)
            {
                return Content(HttpStatusCode.InternalServerError, new
                {
                    message = ex.Message,
                    inner = ex.InnerException?.Message,
                    stack = ex.StackTrace
                });
            }
        }
    }
}
