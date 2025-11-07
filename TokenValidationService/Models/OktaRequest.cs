using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace EvcOutlookWebAddInWeb.Models
{
    public class OktaRequest
    {
        public string code { get; set; }
        public string code_verifier { get; set; }
    }
}