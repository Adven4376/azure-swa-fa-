using System.Collections.Generic;

namespace ProductIssuePortal.DTOs
{
    /// <summary>
    /// Response model returned to the client application.
    /// </summary>
    public class SubmissionResponseDto
    {
        public bool Success { get; set; }
        public string Message { get; set; } = string.Empty;
        public string? SharePointItemId { get; set; }
        public List<string>? Errors { get; set; }
        public string? CorrelationId { get; set; }
    }
}
