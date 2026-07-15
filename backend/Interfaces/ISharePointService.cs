using System.Threading.Tasks;
using ProductIssuePortal.DTOs;

namespace ProductIssuePortal.Interfaces
{
    /// <summary>
    /// Contract for interacting with SharePoint Online.
    /// </summary>
    public interface ISharePointService
    {
        /// <summary>
        /// Creates a list item on the configured SharePoint site and list.
        /// </summary>
        /// <param name="dto">The issue details.</param>
        /// <returns>The created item ID.</returns>
        Task<string> CreateIssueItemAsync(IssueSubmissionDto dto);

        /// <summary>
        /// Uploads an attachment to a created list item.
        /// </summary>
        /// <param name="itemId">The SharePoint list item ID.</param>
        /// <param name="file">The file object container.</param>
        Task UploadAttachmentAsync(string itemId, AttachmentFile file);

        /// <summary>
        /// Deletes a created list item (compensating action / rollback).
        /// </summary>
        /// <param name="itemId">The SharePoint list item ID.</param>
        Task DeleteIssueItemAsync(string itemId);
    }
}
