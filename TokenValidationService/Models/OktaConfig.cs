using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace EvcOutlookWebAddInWeb.Models
{
	public class OktaConfig
	{
        public string clientId { get; set; }
        public string redirectUri { get; set; }
        public string domain { get; set; }
    }

    public class OrgConfig
    {
        public OktaConfig okta { get; set; }
    }
}