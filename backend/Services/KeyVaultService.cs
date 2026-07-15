using System;
using System.Threading.Tasks;
using Microsoft.Extensions.Configuration;
using Azure.Identity;
using Azure.Security.KeyVault.Secrets;
using ProductIssuePortal.Interfaces;

namespace ProductIssuePortal.Services
{
    /// <summary>
    /// Service that retrieves application secrets, routing between local configurations 
    /// and Azure Key Vault based on the runtime environment.
    /// </summary>
    public class KeyVaultService : IKeyVaultService
    {
        private readonly IConfiguration _configuration;
        private SecretClient? _secretClient;

        public KeyVaultService(IConfiguration configuration)
        {
            _configuration = configuration ?? throw new ArgumentNullException(nameof(configuration));
            InitializeSecretClient();
        }

        private void InitializeSecretClient()
        {
            string keyVaultName = _configuration["KeyVaultName"] ?? string.Empty;
            
            // Only initialize Key Vault client if KeyVaultName is provided and we are not in development fallback
            if (!string.IsNullOrWhiteSpace(keyVaultName))
            {
                var kvUri = new Uri($"https://{keyVaultName}.vault.azure.net/");
                // DefaultAzureCredential automatically checks Managed Identity (User/System), environment vars, Visual Studio, etc.
                _secretClient = new SecretClient(kvUri, new DefaultAzureCredential());
            }
        }

        public async Task<string> GetSecretAsync(string secretName)
        {
            // If secretClient is null or we are in Development environment, fallback to reading from local config.
            string env = Environment.GetEnvironmentVariable("AZURE_FUNCTIONS_ENVIRONMENT") ?? "Production";
            
            if (_secretClient == null || string.Equals(env, "Development", StringComparison.OrdinalIgnoreCase))
            {
                // In local settings, SharePoint:ClientSecret is used
                string localSecret = _configuration["SharePoint:ClientSecret"] ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(localSecret))
                {
                    return localSecret;
                }
            }

            if (_secretClient == null)
            {
                throw new InvalidOperationException("Key Vault is not configured, and no local fallback secret was found.");
            }

            try
            {
                // Fetch the secret value asynchronously from Azure Key Vault
                KeyVaultSecret secret = await _secretClient.GetSecretAsync(secretName);
                return secret.Value;
            }
            catch (Exception ex)
            {
                throw new Exception($"Failed to retrieve secret '{secretName}' from Azure Key Vault: {ex.Message}", ex);
            }
        }
    }
}
