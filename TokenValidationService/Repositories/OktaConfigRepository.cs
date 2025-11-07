using System;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Threading.Tasks;
using Newtonsoft.Json;
using EvcOutlookWebAddInWeb.Models;

namespace EvcOutlookWebAddInWeb.Repositories
{
    /// <summary>
    /// Repository implementation for OKTA Configuration data access using stored procedures
    /// </summary>
    public class OktaConfigRepository : IOktaConfigRepository
    {
        private readonly string _connectionString;

        /// <summary>
        /// Constructor with connection string from configuration
        /// </summary>
        public OktaConfigRepository()
        {
            _connectionString = ConfigurationManager.ConnectionStrings["ArchiveDB"]?.ConnectionString;
            if (string.IsNullOrEmpty(_connectionString))
            {
                throw new InvalidOperationException("ArchiveDB connection string is not configured");
            }
        }

        /// <summary>
        /// Get OKTA configuration by Customer ID (CID)
        /// </summary>
        public async Task<OktaConfigDto> GetByCidAsync(Guid cid)
        {
            if (cid == Guid.Empty)
            {
                throw new ArgumentException("CID cannot be empty", nameof(cid));
            }

            try
            {
                using (SqlConnection connection = new SqlConnection(_connectionString))
                {
                    await connection.OpenAsync();
                    using (SqlCommand cmd = new SqlCommand("stp_OktaConfig_GetByOrgCode", connection))
                    {
                        cmd.CommandType = CommandType.StoredProcedure;
                        cmd.Parameters.Add("@CID", SqlDbType.UniqueIdentifier).Value = cid;

                        using (SqlDataReader reader = await cmd.ExecuteReaderAsync())
                        {
                            if (await reader.ReadAsync())
                            {
                                // Get the JSON string from OktaOptionsJson column
                                string oktaOptionsJson = reader["OktaOptionsJson"] != DBNull.Value 
                                    ? reader["OktaOptionsJson"].ToString() 
                                    : "{}";

                                // Deserialize the JSON to OktaConfigDto
                                return DeserializeOktaConfig(oktaOptionsJson);
                            }
                        }
                    }
                }

                return null;
            }
            catch (SqlException ex)
            {
                // Log the error (you may want to inject a logger)
                throw new InvalidOperationException($"Database error retrieving OKTA config for CID {cid}", ex);
            }
            catch (JsonException ex)
            {
                // Log the error
                throw new InvalidOperationException($"JSON deserialization error for CID {cid}", ex);
            }
        }

        #region Private Helper Methods

        /// <summary>
        /// Deserialize JSON string to OktaConfigDto
        /// Handles both formats: { "okta": { ... } } or directly { "clientId": "...", ... }
        /// </summary>
        private OktaConfigDto DeserializeOktaConfig(string json)
        {
            if (string.IsNullOrWhiteSpace(json) || json == "{}")
            {
                return null;
            }

            try
            {
                // First, try to deserialize directly to OktaConfigDto
                var oktaDto = JsonConvert.DeserializeObject<OktaConfigDto>(json);
                if (oktaDto != null && !string.IsNullOrEmpty(oktaDto.ClientId))
                {
                    return oktaDto;
                }

                // If that doesn't work, try parsing as nested structure with "okta" wrapper
                dynamic jsonObj = JsonConvert.DeserializeObject(json);
                if (jsonObj?.okta != null)
                {
                    return JsonConvert.DeserializeObject<OktaConfigDto>(jsonObj.okta.ToString());
                }

                return null;
            }
            catch (JsonException)
            {
                // If deserialization fails, return null
                return null;
            }
        }

        #endregion
    }
}
