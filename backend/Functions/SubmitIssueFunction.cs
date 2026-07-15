using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Http;
using Microsoft.Extensions.Logging;
using HttpMultipartParser;
using ProductIssuePortal.DTOs;
using ProductIssuePortal.Interfaces;

namespace ProductIssuePortal.Functions
{
    public class SubmitIssueFunction
    {
        private readonly IValidationService _validationService;
        private readonly ISharePointService _sharePointService;
        private readonly ILogger<SubmitIssueFunction> _logger;

        public SubmitIssueFunction(
            IValidationService validationService,
            ISharePointService sharePointService,
            ILogger<SubmitIssueFunction> logger)
        {
            _validationService = validationService ?? throw new ArgumentNullException(nameof(validationService));
            _sharePointService = sharePointService ?? throw new ArgumentNullException(nameof(sharePointService));
            _logger = logger ?? throw new ArgumentNullException(nameof(logger));
        }

        [Function("SubmitIssue")]
        public async Task<HttpResponseData> Run(
            [HttpTrigger(AuthorizationLevel.Function, "post", Route = "issue/submit")] HttpRequestData req)
        {
            _logger.LogInformation("Processing issue submission request.");

            // 1. Verify content type is multipart/form-data
            string? contentType = req.Headers.Contains("Content-Type") 
                ? string.Join("", req.Headers.GetValues("Content-Type")) 
                : null;

            if (contentType == null || !contentType.Contains("multipart/form-data", StringComparison.OrdinalIgnoreCase))
            {
                _logger.LogWarning("Invalid content type submitted: {ContentType}", contentType);
                return await CreateErrorResponseAsync(req, HttpStatusCode.UnsupportedMediaType, "Unsupported media type. Request must be multipart/form-data.");
            }

            // 2. Parse Multipart request
            IssueSubmissionDto dto;
            try
            {
                dto = await ParseMultipartRequestAsync(req);
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Failed to parse multipart/form-data request.");
                return await CreateErrorResponseAsync(req, HttpStatusCode.BadRequest, "Failed to parse form data. Ensure the request is structured correctly.");
            }

            // 3. Perform server-side validation
            var validationResult = _validationService.Validate(dto);
            if (!validationResult.IsValid)
            {
                _logger.LogWarning("Validation failed with {Count} errors.", validationResult.Errors.Count);
                return await CreateValidationErrorResponseAsync(req, validationResult.Errors);
            }

            // 4. Create SharePoint List Item & Upload Attachments (with rollback logic)
            string? itemId = null;
            try
            {
                itemId = await _sharePointService.CreateIssueItemAsync(dto);

                if (dto.Attachments != null && dto.Attachments.Count > 0)
                {
                    _logger.LogInformation("Beginning upload of {Count} attachments to item ID {ItemId}", dto.Attachments.Count, itemId);
                    
                    foreach (var file in dto.Attachments)
                    {
                        // Upload each attachment. An exception in any upload triggers the catch block
                        await _sharePointService.UploadAttachmentAsync(itemId, file);
                    }
                }

                // 5. Build success response
                var successResponse = req.CreateResponse(HttpStatusCode.OK);
                successResponse.Headers.Add("Content-Type", "application/json; charset=utf-8");

                var successDto = new SubmissionResponseDto
                {
                    Success = true,
                    Message = "Product issue and attachments submitted successfully.",
                    SharePointItemId = itemId
                };

                await successResponse.WriteStringAsync(JsonSerializer.Serialize(successDto, new JsonSerializerOptions 
                { 
                    PropertyNamingPolicy = JsonNamingPolicy.CamelCase 
                }));

                return successResponse;
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "Failure during SharePoint persistence operation.");

                // Compensating Transaction (Rollback) if item was created
                if (itemId != null)
                {
                    try
                    {
                        await _sharePointService.DeleteIssueItemAsync(itemId);
                    }
                    catch (Exception rollbackEx)
                    {
                        // Critical logging, error is already bubbled but let developers know rollback failed
                        _logger.LogCritical(rollbackEx, "Compensating action failed for list item {ItemId}.", itemId);
                    }
                }

                // Bubble up exception so that GlobalExceptionHandlingMiddleware intercepts it and returns a safe 500 response
                throw;
            }
        }

        private async Task<IssueSubmissionDto> ParseMultipartRequestAsync(HttpRequestData req)
        {
            var dto = new IssueSubmissionDto();
            
            // Use HttpMultipartParser to stream and parse fields/files without high memory buffering
            var parser = await MultipartFormDataParser.ParseAsync(req.Body);

            dto.Title = parser.GetParameterValue("title") ?? string.Empty;
            dto.Description = parser.GetParameterValue("description") ?? string.Empty;
            dto.Impact = parser.GetParameterValue("impact") ?? string.Empty;
            dto.CustomerName = parser.GetParameterValue("customerName") ?? string.Empty;
            dto.ReporterName = parser.GetParameterValue("reporterName") ?? string.Empty;
            dto.ReporterEmail = parser.GetParameterValue("reporterEmail") ?? string.Empty;

            string dateStr = parser.GetParameterValue("timeDate") ?? string.Empty;
            if (DateTime.TryParse(dateStr, out DateTime parsedDate))
            {
                dto.TimeDate = parsedDate;
            }
            else
            {
                dto.TimeDate = DateTime.UtcNow;
            }

            foreach (var file in parser.Files)
            {
                using var ms = new MemoryStream();
                await file.Data.CopyToAsync(ms);

                dto.Attachments.Add(new AttachmentFile
                {
                    FileName = file.FileName,
                    ContentType = file.ContentType,
                    Content = ms.ToArray()
                });
            }

            return dto;
        }

        private async Task<HttpResponseData> CreateErrorResponseAsync(HttpRequestData req, HttpStatusCode statusCode, string message)
        {
            var response = req.CreateResponse(statusCode);
            response.Headers.Add("Content-Type", "application/json; charset=utf-8");

            var responseDto = new SubmissionResponseDto
            {
                Success = false,
                Message = message
            };

            await response.WriteStringAsync(JsonSerializer.Serialize(responseDto, new JsonSerializerOptions 
            { 
                PropertyNamingPolicy = JsonNamingPolicy.CamelCase 
            }));

            return response;
        }

        private async Task<HttpResponseData> CreateValidationErrorResponseAsync(HttpRequestData req, List<string> errors)
        {
            var response = req.CreateResponse(HttpStatusCode.BadRequest);
            response.Headers.Add("Content-Type", "application/json; charset=utf-8");

            var responseDto = new SubmissionResponseDto
            {
                Success = false,
                Message = "Input validation failed.",
                Errors = errors
            };

            await response.WriteStringAsync(JsonSerializer.Serialize(responseDto, new JsonSerializerOptions 
            { 
                PropertyNamingPolicy = JsonNamingPolicy.CamelCase 
            }));

            return response;
        }
    }
}
