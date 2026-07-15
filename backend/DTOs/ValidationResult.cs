using System.Collections.Generic;

namespace ProductIssuePortal.DTOs
{
    /// <summary>
    /// Object containing the results of backend validation.
    /// </summary>
    public class ValidationResult
    {
        public bool IsValid => Errors.Count == 0;
        public List<string> Errors { get; set; } = new();
    }
}
