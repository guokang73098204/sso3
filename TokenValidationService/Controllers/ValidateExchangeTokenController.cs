// Copyright (c) Microsoft. All rights reserved. Licensed under the MIT license. See LICENSE in the project root for license information.

using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Http;
using EvcOutlookWebAddInWeb.Models;

namespace EvcOutlookWebAddInWeb.Controllers
{
    /// <summary>
    /// Validates an Exchange user identity token
    /// </summary>
    public class ValidateExchangeTokenController : ApiController
    {
        static HttpClient client = new HttpClient();
        // POST api/ValidateExchangeToken
        /// <summary>
        /// Validates an Exchange user identity token
        /// </summary>
        /// <param name="token">The Exchange user identity token as obtained via Office.context.mailbox.getUserIdentityTokenAsync</param>
        public async Task <IdTokenValidationResult> Post([FromBody]string token)
        {
            ExchangeIdToken idToken = new ExchangeIdToken(token);
            var result = idToken.Validate("https://localhost:44359/add-in/TaskPane/TaskPane.html");
            return result;

        }

    
    }
}
