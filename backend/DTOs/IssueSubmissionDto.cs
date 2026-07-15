using System;
using System.Collections.Generic;

namespace ProductIssuePortal.DTOs
{
    /// <summary>
    /// Data Transfer Object representing the issue submission payload.
    /// </summary>
    public class IssueSubmissionDto
    {
        public string Title { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public string Impact { get; set; } = string.Empty;
        public string CustomerName { get; set; } = string.Empty;
        public string ReporterName { get; set; } = string.Empty;
        public string ReporterEmail { get; set; } = string.Empty;
        public DateTime TimeDate { get; set; }
        public List<AttachmentFile> Attachments { get; set; } = new();
    }

    /// <summary>
    /// Represents an uploaded attachment parsed from the multipart request.
    /// </summary>
    public class AttachmentFile
    {
        public string FileName { get; set; } = string.Empty;
        public string ContentType { get; set; } = string.Empty;
        public byte[] Content { get; set; } = Array.Empty<byte>();
    }
}
