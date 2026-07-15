using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using ProductIssuePortal.DTOs;
using ProductIssuePortal.Interfaces;

namespace ProductIssuePortal.Services
{
    /// <summary>
    /// Service implementing business logic validation rules.
    /// </summary>
    public class ValidationService : IValidationService
    {
        private static readonly Regex EmailRegex = new(
            @"^[^@\s]+@[^@\s]+\.[^@\s]+$", 
            RegexOptions.Compiled | RegexOptions.IgnoreCase);

        // Security limits
        private const int MaxFileCount = 5;
        private const long MaxFileSizeBytes = 10 * 1024 * 1024; // 10 MB

        // Strict extension whitelist with corresponding allowed MIME types
        private static readonly Dictionary<string, HashSet<string>> AllowedExtensions = new(StringComparer.OrdinalIgnoreCase)
        {
            { ".pdf", new HashSet<string> { "application/pdf" } },
            { ".png", new HashSet<string> { "image/png" } },
            { ".jpg", new HashSet<string> { "image/jpeg", "image/pjpeg" } },
            { ".jpeg", new HashSet<string> { "image/jpeg", "image/pjpeg" } },
            { ".docx", new HashSet<string> { "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } },
            { ".xlsx", new HashSet<string> { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" } },
            { ".zip", new HashSet<string> { "application/zip", "application/x-zip-compressed", "multipart/x-zip" } }
        };

        private static readonly HashSet<string> AllowedImpactLevels = new(StringComparer.OrdinalIgnoreCase)
        {
            "Low", "Medium", "High", "Critical"
        };

        public ValidationResult Validate(IssueSubmissionDto dto)
        {
            var result = new ValidationResult();

            // Field-level Required & Boundary Checks
            if (string.IsNullOrWhiteSpace(dto.Title))
                result.Errors.Add("Product Title is required.");
            else if (dto.Title.Length > 250)
                result.Errors.Add("Product Title cannot exceed 250 characters.");

            if (string.IsNullOrWhiteSpace(dto.Description))
                result.Errors.Add("Description is required.");

            if (string.IsNullOrWhiteSpace(dto.Impact))
                result.Errors.Add("Impact is required.");
            else if (!AllowedImpactLevels.Contains(dto.Impact))
                result.Errors.Add("Invalid Impact level selected. Allowed values are Low, Medium, High, Critical.");

            if (string.IsNullOrWhiteSpace(dto.CustomerName))
                result.Errors.Add("Customer Name is required.");

            if (string.IsNullOrWhiteSpace(dto.ReporterName))
                result.Errors.Add("Reporter Name is required.");

            // Email validation
            if (string.IsNullOrWhiteSpace(dto.ReporterEmail))
            {
                result.Errors.Add("Reporter Email is required.");
            }
            else if (!EmailRegex.IsMatch(dto.ReporterEmail))
            {
                result.Errors.Add("Reporter Email is not in a valid format.");
            }

            if (dto.TimeDate == default)
            {
                result.Errors.Add("Date/Time is required.");
            }

            // File Attachment validations
            if (dto.Attachments != null)
            {
                if (dto.Attachments.Count > MaxFileCount)
                {
                    result.Errors.Add($"Maximum of {MaxFileCount} attachments is allowed.");
                    return result; // Stop early if attachment count exceeds limit
                }

                foreach (var file in dto.Attachments)
                {
                    if (string.IsNullOrWhiteSpace(file.FileName))
                    {
                        result.Errors.Add("Attachment filename cannot be empty.");
                        continue;
                    }

                    string extension = Path.GetExtension(file.FileName);
                    if (string.IsNullOrEmpty(extension))
                    {
                        result.Errors.Add($"Attachment '{file.FileName}' must have a valid file extension.");
                        continue;
                    }

                    // Check extension whitelist
                    if (!AllowedExtensions.TryGetValue(extension, out var validMimeTypes))
                    {
                        result.Errors.Add($"File type '{extension}' for attachment '{file.FileName}' is not allowed.");
                        continue;
                    }

                    // Check MIME Type matching
                    if (!validMimeTypes.Contains(file.ContentType))
                    {
                        result.Errors.Add($"MIME type mismatch for file '{file.FileName}'. Allowed content-types for '{extension}' are: {string.Join(", ", validMimeTypes)}");
                    }

                    // Check file size (e.g., 10MB limit)
                    if (file.Content.Length == 0)
                    {
                        result.Errors.Add($"File '{file.FileName}' is empty.");
                    }
                    else if (file.Content.Length > MaxFileSizeBytes)
                    {
                        result.Errors.Add($"File '{file.FileName}' exceeds the maximum allowed size of 10MB.");
                    }
                }
            }

            return result;
        }
    }
}
