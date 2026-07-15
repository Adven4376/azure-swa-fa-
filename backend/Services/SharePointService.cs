using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Microsoft.Graph;
using Microsoft.Graph.Models;
using Azure.Core;
using Azure.Identity;
using ProductIssuePortal.DTOs;
using ProductIssuePortal.Interfaces;

namespace ProductIssuePortal.Services
{
    public class SharePointService : ISharePointService
    {
        private readonly GraphServiceClient _graphClient;
        private readonly SharePointSettings _settings;
        private readonly IKeyVaultService _keyVaultService;
        private readonly IHttpClientFactory _httpClientFactory;
        private readonly ILogger<SharePointService> _logger;

        public SharePointService(
            GraphServiceClient graphClient,
            IOptions<SharePointSettings> settings,
            IKeyVaultService keyVaultService,
            IHttpClientFactory httpClientFactory,
            ILogger<SharePointService> logger)
        {
            _graphClient = graphClient ?? throw new ArgumentNullException(nameof(graphClient));
            _settings = settings?.Value ?? throw new ArgumentNullException(nameof(settings));
            _keyVaultService = keyVaultService ?? throw new ArgumentNullException(nameof(keyVaultService));
            _httpClientFactory = httpClientFactory ?? throw new ArgumentNullException(nameof(httpClientFactory));
            _logger = logger ?? throw new ArgumentNullException(nameof(logger));
        }

        public async Task<string> CreateIssueItemAsync(IssueSubmissionDto dto)
        {
            _logger.LogInformation("Creating list item in SharePoint List ID: {ListId}", _settings.ListId);

            // Structure custom columns inside the Fields collection of the List Item.
            // SharePoint internal column names are case sensitive and must match the SharePoint List columns.
            var listItem = new ListItem
            {
                Fields = new FieldValueSet
                {
                    AdditionalData = new Dictionary<string, object>
                    {
                        { "Title", dto.Title }, // Standard SharePoint Title column maps to Product Title
                        { "Description", dto.Description },
                        { "Impact", dto.Impact },
                        { "CustomerName", dto.CustomerName },
                        { "ReporterName", dto.ReporterName },
                        { "ReporterEmail", dto.ReporterEmail },
                        { "Time", dto.TimeDate.ToString("yyyy-MM-ddTHH:mm:ssZ") }
                    }
                }
            };

            try
            {
                var createdItem = await _graphClient.Sites[_settings.SiteId]
                    .Lists[_settings.ListId]
                    .Items
                    .PostAsync(listItem);

                if (createdItem == null || string.IsNullOrEmpty(createdItem.Id))
                {
                    throw new Exception("SharePoint returned an empty list item response.");
                }

                _logger.LogInformation("Successfully created SharePoint List Item. ID: {ItemId}", createdItem.Id);
                return createdItem.Id;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Failed to create SharePoint list item for issue: {Title}", dto.Title);
                throw;
            }
        }

        public async Task UploadAttachmentAsync(string itemId, AttachmentFile file)
        {
            _logger.LogInformation("Uploading attachment '{FileName}' to List Item ID: {ItemId}", file.FileName, itemId);

            // Retrieve token for the SharePoint REST API resource
            string accessToken = await GetSharePointAccessTokenAsync();

            using var client = _httpClientFactory.CreateClient();
            client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
            client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

            // SharePoint URL format: https://{tenant}.sharepoint.com/sites/{site}
            // List format: _api/web/lists(guid'list-id')/items(item-id)/AttachmentFiles/add(FileName='filename')
            string cleanSharePointUrl = _settings.SharePointUrl.TrimEnd('/');
            string requestUri = $"{cleanSharePointUrl}/_api/web/lists(guid'{_settings.ListId}')/items({itemId})/AttachmentFiles/add(FileName='{Uri.EscapeDataString(file.FileName)}')";

            using var content = new ByteArrayContent(file.Content);
            content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");

            try
            {
                var response = await client.PostAsync(requestUri, content);
                
                if (!response.IsSuccessStatusCode)
                {
                    string errorContent = await response.Content.ReadAsStringAsync();
                    _logger.LogError("SharePoint REST API returned error: {StatusCode} - {ErrorContent}", response.StatusCode, errorContent);
                    throw new Exception($"SharePoint REST API attachment upload failed: {response.StatusCode} - {errorContent}");
                }

                _logger.LogInformation("Successfully uploaded attachment '{FileName}' to List Item ID: {ItemId}", file.FileName, itemId);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "HTTP failure during attachment upload for file: {FileName}", file.FileName);
                throw;
            }
        }

        public async Task DeleteIssueItemAsync(string itemId)
        {
            _logger.LogWarning("Triggering rollback compensating action: Deleting SharePoint List Item ID {ItemId}", itemId);
            try
            {
                await _graphClient.Sites[_settings.SiteId]
                    .Lists[_settings.ListId]
                    .Items[itemId]
                    .DeleteAsync();

                _logger.LogInformation("Rollback successful. Deleted SharePoint List Item ID {ItemId}", itemId);
            }
            catch (Exception ex)
            {
                _logger.LogCritical(ex, "CRITICAL ERROR: Rollback failed! Unable to delete orphaned SharePoint List Item ID {ItemId}. Manual intervention required.", itemId);
                throw;
            }
        }

        /// <summary>
        /// Requests an access token scoped to SharePoint Online using client credentials.
        /// </summary>
        private async Task<string> GetSharePointAccessTokenAsync()
        {
            string secret = await _keyVaultService.GetSecretAsync("SharePointClientSecret");
            
            // Build ClientSecretCredential with SharePoint-specific resource scope
            var credential = new ClientSecretCredential(_settings.TenantId, _settings.ClientId, secret);
            
            // SharePoint scope URL must terminate with /.default
            string sharepointScope = $"{_settings.SharePointUrl.TrimEnd('/')}/.default";
            
            var tokenRequestContext = new TokenRequestContext(new[] { sharepointScope });
            var tokenResult = await credential.GetTokenAsync(tokenRequestContext);
            
            return tokenResult.Token;
        }
    }
}
