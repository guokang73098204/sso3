using Newtonsoft.Json;

namespace EvcOutlookWebAddInWeb.Models
{
    /// <summary>
    /// Data Transfer Object for OKTA Configuration
    /// </summary>
    public class OktaConfigDto
    {
        [JsonProperty("clientId")]
        public string ClientId { get; set; }
        
        [JsonProperty("domain")]
        public string Domain { get; set; }
        
        [JsonProperty("redirectUri")]
        public string RedirectUri { get; set; }
    }
}
