using EvcOutlookWebAddInWeb.Models;
using EvcOutlookWebAddInWeb.Services;
using EvcOutlookWebAddInWeb.Repositories;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web;
using System.Web.Http;

namespace EvcOutlookWebAddInWeb.Controllers
{
    public class OktaAuthController : ApiController
    {
        //[HttpGet]
        //[Route("api/auth/okta/callback")]
        //public async Task<IHttpActionResult> OktaCallback()
        //{
        //    var queryParams = HttpContext.Current.Request.QueryString;
        //    string code = queryParams["code"];

        //    if (string.IsNullOrEmpty(code))
        //    {
        //        return BadRequest("Authorization code is missing.");
        //    }

        //    // Redirect user back to the frontend with the authorization code
        //    string frontendRedirect = $"https://localhost:44359/add-in/MessagePane/okta-callback.html?code={code}";
        //    return Redirect(frontendRedirect);
        //}

        [HttpGet]
        [Route("api/auth/okta/callback")]
        public async Task<IHttpActionResult> OktaCallback()
        {
            var queryParams = HttpContext.Current.Request.QueryString;
            string code = queryParams["code"];
            string state = queryParams["state"];

            if (string.IsNullOrEmpty(code))
            {
                return BadRequest("Authorization code is missing.");
            }

            // Dynamically build redirect based on the domain of the incoming request
            string host = HttpContext.Current.Request.Url.GetLeftPart(UriPartial.Authority);
            string frontendRedirect = $"{host}/add-in/MessagePane/okta-callback.html?code={code}";
            
            // Include state parameter if present
            if (!string.IsNullOrEmpty(state))
            {
                frontendRedirect += $"&state={HttpUtility.UrlEncode(state)}";
            }

            return Redirect(frontendRedirect);
        }

        //[HttpPost]
        //[Route("api/auth/okta/token-exchange")]
        //public async Task<IHttpActionResult> ExchangeOktaToken([FromBody] OktaRequest request)
        //{
        //    if (request == null || string.IsNullOrEmpty(request.code))
        //    {
        //        return BadRequest("Authorization code is missing.");
        //    }

        //    if (string.IsNullOrEmpty(request.code_verifier))
        //    {
        //        return BadRequest("Code verifier is missing.");
        //    }

        //    // Exchange the authorization code for an access token
        //    string tokenEndpoint = "https://dev-47544291.okta.com/oauth2/default/v1/token";
        //    string clientId = "0oante5hcoQc02NUp5d7";
        //    string redirectUri = "https://localhost:44359/api/auth/okta/callback"; // Must match OKTA settings

        //    try
        //    {
        //        using (HttpClient client = new HttpClient())
        //        {
        //            var postData = new FormUrlEncodedContent(new[]
        //            {
        //                new KeyValuePair<string, string>("grant_type", "authorization_code"),
        //                new KeyValuePair<string, string>("client_id", clientId),
        //                //new KeyValuePair<string, string>("client_secret", clientSecret),
        //                new KeyValuePair<string, string>("redirect_uri", redirectUri),
        //                new KeyValuePair<string, string>("code", request.code),
        //                new KeyValuePair<string, string>("code_verifier", request.code_verifier) // PKCE support
        //            });

        //            HttpResponseMessage response = await client.PostAsync(tokenEndpoint, postData);
        //            string responseContent = await response.Content.ReadAsStringAsync();

        //            if (!response.IsSuccessStatusCode)
        //            {
        //                return BadRequest("Failed to retrieve OKTA token: " + responseContent);
        //            }

        //            // Parse token response
        //            dynamic tokenData = Newtonsoft.Json.JsonConvert.DeserializeObject(responseContent);
        //            string accessToken = tokenData.access_token;

        //            return Ok(new { access_token = accessToken });
        //        }

        //    }
        //    catch (HttpRequestException httpEx)
        //    {
        //        return InternalServerError(new Exception($"HTTP Request error: {httpEx.Message}", httpEx));
        //    }
        //    catch (Exception ex)
        //    {
        //        return InternalServerError(new Exception($"Unexpected error: {ex.Message}", ex));
        //    }
        //}

        [HttpPost]
        [Route("api/auth/okta/token-exchange")]
        public async Task<IHttpActionResult> ExchangeOktaToken([FromUri] string cid, [FromBody] OktaRequest request)
        {
            if (string.IsNullOrEmpty(cid))
                return BadRequest("Missing Customer ID (CID).");

            if (request == null || string.IsNullOrEmpty(request.code))
            {
                return BadRequest("Authorization code is missing.");
            }

            if (string.IsNullOrEmpty(request.code_verifier))
            {
                return BadRequest("Code verifier is missing.");
            }

            // Parse and validate CID as GUID
            if (!Guid.TryParse(cid, out Guid cidGuid))
            {
                return BadRequest("Invalid CID format. Expected GUID format.");
            }

            OktaConfigDto config;
            try 
            {
                var oktaConfigService = new OktaConfigService(new OktaConfigRepository());
                config = await oktaConfigService.GetConfigurationByCidAsync(cidGuid);
                
                if (config == null)
                {
                    return Content(HttpStatusCode.NotFound, $"No OKTA configuration found for CID: {cid}");
                }
            }
            catch(Exception ex)
            {
                return InternalServerError(new Exception($"Failed to load OKTA configuration for CID {cid}: {ex.Message}", ex));
            }

            string tokenEndpoint = $"{config.Domain}/oauth2/default/v1/token";
            string clientId = config.ClientId;
            string redirectUri = config.RedirectUri; // Must match OKTA settings

            try
            {
                using (HttpClient client = new HttpClient())
                {
                    var postData = new FormUrlEncodedContent(new[]
                    {
                        new KeyValuePair<string, string>("grant_type", "authorization_code"),
                        new KeyValuePair<string, string>("client_id", clientId),
                        //new KeyValuePair<string, string>("client_secret", clientSecret),
                        new KeyValuePair<string, string>("redirect_uri", redirectUri),
                        new KeyValuePair<string, string>("code", request.code),
                        new KeyValuePair<string, string>("code_verifier", request.code_verifier) // PKCE support
                    });

                    HttpResponseMessage response = await client.PostAsync(tokenEndpoint, postData);
                    string responseContent = await response.Content.ReadAsStringAsync();

                    if (!response.IsSuccessStatusCode)
                    {
                        return BadRequest("Failed to retrieve OKTA token: " + responseContent);
                    }

                    // Parse token response
                    dynamic tokenData = Newtonsoft.Json.JsonConvert.DeserializeObject(responseContent);
                    string accessToken = tokenData.access_token;

                    return Ok(new { access_token = accessToken });
                }

            }
            catch (HttpRequestException httpEx)
            {
                return InternalServerError(new Exception($"HTTP Request error: {httpEx.Message}", httpEx));
            }
            catch (Exception ex)
            {
                return InternalServerError(new Exception($"Unexpected error: {ex.Message}", ex));
            }
        }

        //private OrgConfig LoadOrgConfig(string orgName)
        //{
        //    string configPath = HttpContext.Current.Server.MapPath($"~/Add-in/MessagePane/config/{orgName}.json");
        //    if (!File.Exists(configPath))
        //    {
        //        throw new FileNotFoundException($"Config file not found: {configPath}");
        //    }

        //    string json = File.ReadAllText(configPath);
        //    return JsonConvert.DeserializeObject<OrgConfig>(json);
        //}
    }
}
