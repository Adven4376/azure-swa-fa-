using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Microsoft.Graph;
using Azure.Core;
using Azure.Identity;
using ProductIssuePortal.Interfaces;
using ProductIssuePortal.Services;
using ProductIssuePortal.WorkerMiddleware;

namespace ProductIssuePortal
{
    public class Program
    {
        public static void Main(string[] args)
        {
            var host = new HostBuilder()
                .ConfigureFunctionsWorkerDefaults(workerApplication =>
                {
                    // Register the Global Exception Handling Middleware
                    workerApplication.UseMiddleware<GlobalExceptionHandlingMiddleware>();
                })
                .ConfigureAppConfiguration((hostingContext, config) =>
                {
                    config.AddJsonFile("local.settings.json", optional: true, reloadOnChange: true)
                          .AddEnvironmentVariables();
                })
                .ConfigureServices((context, services) =>
                {
                    // Strongly-Typed Configuration Binding
                    services.Configure<SharePointSettings>(
                        context.Configuration.GetSection("SharePoint"));

                    // Register Application Insights Telemetry and Logging for Isolated Worker
                    services.AddApplicationInsightsTelemetryWorkerService();
                    services.ConfigureFunctionsApplicationInsights();

                    // Register HttpClientFactory
                    services.AddHttpClient();

                    // Register Services
                    services.AddSingleton<IKeyVaultService, KeyVaultService>();
                    services.AddSingleton<IValidationService, ValidationService>();
                    services.AddScoped<ISharePointService, SharePointService>();

                    // Register Microsoft Graph SDK Client using Custom Token Credential
                    services.AddSingleton<GraphServiceClient>(sp =>
                    {
                        var keyVaultService = sp.GetRequiredService<IKeyVaultService>();
                        var config = sp.GetRequiredService<IOptions<SharePointSettings>>().Value;
                        
                        // We use a custom TokenCredential that pulls the secret asynchronously
                        var credential = new KeyVaultGraphTokenCredential(
                            keyVaultService, 
                            config.TenantId, 
                            config.ClientId);
                            
                        return new GraphServiceClient(credential);
                    });
                })
                .Build();

            host.Run();
        }
    }

    /// <summary>
    /// Strongly-typed configuration class for SharePoint and Entra ID settings.
    /// </summary>
    public class SharePointSettings
    {
        public string TenantId { get; set; } = string.Empty;
        public string ClientId { get; set; } = string.Empty;
        public string ClientSecret { get; set; } = string.Empty; // Local Dev Secret fallback
        public string SiteId { get; set; } = string.Empty;
        public string ListId { get; set; } = string.Empty;
        public string SharePointUrl { get; set; } = string.Empty;
    }

    /// <summary>
    /// Custom TokenCredential that queries KeyVaultService to fetch the Client Secret
    /// and instantiates an underlying ClientSecretCredential.
    /// </summary>
    public class KeyVaultGraphTokenCredential : TokenCredential
    {
        private readonly IKeyVaultService _keyVaultService;
        private readonly string _tenantId;
        private readonly string _clientId;
        private ClientSecretCredential? _cachedCredential;
        private readonly object _lock = new();

        public KeyVaultGraphTokenCredential(IKeyVaultService keyVaultService, string tenantId, string clientId)
        {
            _keyVaultService = keyVaultService ?? throw new ArgumentNullException(nameof(keyVaultService));
            _tenantId = tenantId ?? throw new ArgumentNullException(nameof(tenantId));
            _clientId = clientId ?? throw new ArgumentNullException(nameof(clientId));
        }

        public override async ValueTask<AccessToken> GetTokenAsync(TokenRequestContext requestContext, CancellationToken cancellationToken)
        {
            if (_cachedCredential == null)
            {
                // Fetch the client secret securely from Key Vault (or local settings fallback)
                string secret = await _keyVaultService.GetSecretAsync("SharePointClientSecret");
                
                lock (_lock)
                {
                    _cachedCredential ??= new ClientSecretCredential(_tenantId, _clientId, secret);
                }
            }
            return await _cachedCredential.GetTokenAsync(requestContext, cancellationToken);
        }

        public override AccessToken GetToken(TokenRequestContext requestContext, CancellationToken cancellationToken)
        {
            // Sync-over-async fallback for non-async calls in SDK pipeline
            return GetTokenAsync(requestContext, cancellationToken).GetAwaiter().GetResult();
        }
    }
}
