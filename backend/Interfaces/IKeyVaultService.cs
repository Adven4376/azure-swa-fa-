using System.Threading.Tasks;

namespace ProductIssuePortal.Interfaces
{
    /// <summary>
    /// Contract for retrieving configuration secrets from Azure Key Vault or environment settings.
    /// </summary>
    public interface IKeyVaultService
    {
        /// <summary>
        /// Retrieves a secret value by key name.
        /// </summary>
        /// <param name="secretName">The name of the secret in the vault.</param>
        /// <returns>The secret value.</returns>
        Task<string> GetSecretAsync(string secretName);
    }
}
