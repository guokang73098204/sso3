namespace EvcOutlookWebAddInWeb.Models
{
    /// <summary>
    /// Data Transfer Object for OKTA Configuration
    /// </summary>
    public class OktaConfigDto
    {
        public string ClientId { get; set; }
        public string Domain { get; set; }
        public string RedirectUri { get; set; }
    }
}
