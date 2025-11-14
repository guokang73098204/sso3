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


        /// <summary>
        /// Deserialize JSON string to OktaConfigDto
        /// </summary>
        private OktaConfigDto DeserializeOktaConfig(string json)
        {
            if (string.IsNullOrWhiteSpace(json) || json == "{}")
            {
                return null;
            }

            try
            {
                // Deserialize directly to OktaConfigDto
                var oktaDto = JsonConvert.DeserializeObject<OktaConfigDto>(json);
                
                // Validate that required properties
                if (oktaDto != null && 
                    (string.IsNullOrEmpty(oktaDto.ClientId) || 
                     string.IsNullOrEmpty(oktaDto.Domain) || 
                     string.IsNullOrEmpty(oktaDto.RedirectUri)))
                {
                    throw new InvalidOperationException(
                        $"OKTA configuration is incomplete. JSON: {json}. " +
                        $"ClientId: '{oktaDto.ClientId}', Domain: '{oktaDto.Domain}', RedirectUri: '{oktaDto.RedirectUri}'");
                }
                
                return oktaDto;
            }
            catch (JsonException ex)
            {
                // Provide more detailed error information
                throw new JsonException($"Failed to deserialize OKTA configuration. JSON: {json}", ex);
            }
        }
    }
}
