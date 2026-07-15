using System;
using System.Net;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Azure.Functions.Worker.Http;
using Microsoft.Azure.Functions.Worker.Middleware;
using Microsoft.Extensions.Logging;
using ProductIssuePortal.DTOs;

namespace ProductIssuePortal.WorkerMiddleware
{
    /// <summary>
    /// Global exception handling middleware that catches all unhandled exceptions during execution,
    /// logs the failure, and returns a sanitized, standardized HTTP 500 response.
    /// </summary>
    public class GlobalExceptionHandlingMiddleware : IFunctionsWorkerMiddleware
    {
        public async Task Invoke(FunctionContext context, FunctionExecutionDelegate next)
        {
            try
            {
                await next(context);
            }
            catch (Exception ex)
            {
                var logger = context.GetLogger<GlobalExceptionHandlingMiddleware>();
                string correlationId = Guid.NewGuid().ToString();

                logger.LogError(ex, "An unhandled exception occurred during function execution. CorrelationID: {CorrelationId}", correlationId);

                // Check if this is an HTTP trigger request
                var httpRequestData = await context.GetHttpRequestDataAsync();
                if (httpRequestData != null)
                {
                    var response = httpRequestData.CreateResponse(HttpStatusCode.InternalServerError);
                    response.Headers.Add("Content-Type", "application/json; charset=utf-8");

                    var responseDto = new SubmissionResponseDto
                    {
                        Success = false,
                        Message = "An unexpected error occurred while processing your request. Please contact support with the correlation ID.",
                        CorrelationId = correlationId
                    };

                    string json = JsonSerializer.Serialize(responseDto, new JsonSerializerOptions 
                    { 
                        PropertyNamingPolicy = JsonNamingPolicy.CamelCase 
                    });

                    await response.WriteStringAsync(json);
                    
                    // Set the response back to the context
                    context.GetInvocationResult().Value = response;
                }
                else
                {
                    // For non-HTTP triggers, rethrow
                    throw;
                }
            }
        }
    }
}
