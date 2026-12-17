using Azure.Core;
using Azure.Identity;
using Microsoft.Graph;
using Microsoft.Graph.Authentication;

namespace TeamsExport.Core.Auth;

/// <summary>Creates an authenticated Microsoft Graph client for the signed-in work account.</summary>
public sealed class GraphClientFactory
{
    private const string ClientId = "14d82eec-204b-4c2f-b7e8-296a70dab67e";
    private static readonly string[] Scopes = ["https://graph.microsoft.com/Chat.Read", "https://graph.microsoft.com/User.Read"];
    private readonly string recordPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "TeamsExport", "account.json");

    /// <summary>Reuses a cached account when possible, otherwise requests browser sign-in.</summary>
    /// <param name="cancellationToken">Cancels token acquisition or the interactive sign-in flow.</param>
    /// <returns>A Graph client with the delegated permissions required by the exporter.</returns>
    public async Task<GraphServiceClient> SignInAsync(CancellationToken cancellationToken)
    {
        AuthenticationRecord? record = null;
        try
        {
            using var stream = File.OpenRead(recordPath);
            record = await AuthenticationRecord.DeserializeAsync(stream, cancellationToken);
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
        catch (System.Text.Json.JsonException) { }

        // The record selects the last account; Azure.Identity keeps the actual tokens in its OS-protected cache.
        var credential = new InteractiveBrowserCredential(new InteractiveBrowserCredentialOptions
        {
            ClientId = ClientId,
            TenantId = "organizations",
            RedirectUri = new Uri("http://localhost"),
            AuthenticationRecord = record,
            DisableAutomaticAuthentication = true,
            TokenCachePersistenceOptions = new TokenCachePersistenceOptions { Name = "TeamsExport" }
        });

        // Match Graph's CAE token context so the SDK can silently reuse this sign-in.
        var request = new TokenRequestContext(Scopes, isCaeEnabled: true);
        try
        {
            await credential.GetTokenAsync(request, cancellationToken);
        }
        catch (AuthenticationRequiredException)
        {
            record = await credential.AuthenticateAsync(request, cancellationToken);
            // Saving the account selection must not block a successful sign-in.
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(recordPath)!);
                using var stream = File.Create(recordPath);
                await record.SerializeAsync(stream, cancellationToken);
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        cancellationToken.ThrowIfCancellationRequested();
        return new GraphServiceClient(new AzureIdentityAuthenticationProvider(
            credential, ["graph.microsoft.com"], null, true, Scopes));
    }

    /// <summary>Forgets the saved account selection without revoking tokens or signing out of the browser.</summary>
    public void ForgetAccount() => File.Delete(recordPath);
}
