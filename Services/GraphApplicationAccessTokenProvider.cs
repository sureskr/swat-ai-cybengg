using Microsoft.Extensions.Options;

using Microsoft.Identity.Client;

using TeamsCallingBot.Models;



namespace TeamsCallingBot.Services;



/// <summary>Acquires JWT access tokens for Microsoft Graph REST using client credentials (daemon / application auth).</summary>

public sealed class GraphApplicationAccessTokenProvider

{

    private readonly GraphSettings _settings;

    private readonly IConfidentialClientApplication _app;



    private const string GraphScope = "https://graph.microsoft.com/.default";



    public GraphApplicationAccessTokenProvider(IOptions<GraphSettings> options)

    {

        _settings = options.Value;



        var tenantId = (_settings.TenantId ?? string.Empty).Trim();

        var clientId = (_settings.ClientId ?? string.Empty).Trim();

        var secret = (_settings.ClientSecret ?? string.Empty).Trim();



        _app = ConfidentialClientApplicationBuilder.Create(clientId)

            .WithClientSecret(secret)

            .WithAuthority(AzureCloudInstance.AzurePublic, tenantId)

            .Build();

    }



    public async Task<string> AcquireAccessTokenAsync(CancellationToken cancellationToken = default)

    {

        if (!_settings.HasClientCredentials)

        {

            throw new InvalidOperationException(

                "Graph REST credentials are incomplete (TenantId, ClientId, ClientSecret required).");

        }



        if (!_settings.EnableChatRead && !_settings.EnableTranscriptRead)

        {

            throw new InvalidOperationException(

                "Graph application tokens require Graph:EnableChatRead or Graph:EnableTranscriptRead (Microsoft Graph REST features disabled in configuration).");

        }



        var result = await _app

            .AcquireTokenForClient(new[] { GraphScope })

            .ExecuteAsync(cancellationToken)

            .ConfigureAwait(false);



        return result.AccessToken;

    }

}

