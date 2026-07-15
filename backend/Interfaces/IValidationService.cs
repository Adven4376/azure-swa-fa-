using ProductIssuePortal.DTOs;

namespace ProductIssuePortal.Interfaces
{
    /// <summary>
    /// Contract for validating incoming issue submissions.
    /// </summary>
    public interface IValidationService
    {
        /// <summary>
        /// Validates the data submission and file attachment policies.
        /// </summary>
        /// <param name="dto">The submission data transfer object.</param>
        /// <returns>A validation result listing any failures.</returns>
        ValidationResult Validate(IssueSubmissionDto dto);
    }
}
