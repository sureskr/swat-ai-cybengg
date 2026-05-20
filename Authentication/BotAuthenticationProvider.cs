using System.IdentityModel.Tokens.Jwt;
using System.Net.Http.Headers;
using System.Security.Claims;
using Microsoft.Graph.Communications.Client.Authentication;
using Microsoft.Graph.Communications.Common;
using Microsoft.Graph.Communications.Common.Telemetry;
using Microsoft.Identity.Client;
using Microsoft.IdentityModel.Protocols;
using Microsoft.IdentityModel.Protocols.OpenIdConnect;
using Microsoft.IdentityModel.Tokens;

namespace TeamsCallingBot.Authentication;

/// <summary>Outbound client credential auth + inbound Skype/Graph-signed JWT validation for Communications callbacks.</summary>
public sealed class BotAuthenticationProvider : IRequestAuthenticationProvider
{
    private readonly string _appName;
    private readonly string _appId;
    private readonly string _appSecret;
    private readonly IGraphLogger _graphLogger;
    private readonly string? _preferredAuthTenantDirectoryId;

    private readonly TimeSpan _openIdConfigRefreshInterval = TimeSpan.FromHours(2);
    private DateTime _prevOpenIdConfigUpdateUtc = DateTime.MinValue;
    private OpenIdConnectConfiguration? _openIdConfiguration;

    public BotAuthenticationProvider(
        string appName,
        string appId,
        string appSecret,
        IGraphLogger graphLogger,
        string? preferredAuthTenantDirectoryId)
    {
        _appName = appName.Trim();
        _appId = appId.Trim();
        _appSecret = appSecret.Trim();
        _graphLogger = graphLogger;
        _preferredAuthTenantDirectoryId = string.IsNullOrWhiteSpace(preferredAuthTenantDirectoryId)
            ? null
            : preferredAuthTenantDirectoryId.Trim();
    }

    public async Task AuthenticateOutboundRequestAsync(HttpRequestMessage request, string tenant)
    {
        const string bearer = "Bearer";
        const string resource = "https://graph.microsoft.com";

        // Prefer explicit tenant incoming from SDK; fallback to Appsettings TenantId when present; finally "common".
        var authorityTenant = string.IsNullOrWhiteSpace(tenant)
            ? (_preferredAuthTenantDirectoryId ?? "common")
            : tenant.Trim();

        var oauthV2 = $"https://login.microsoftonline.com/{authorityTenant}";

        _graphLogger.Warn(
            $"{_appName} AuthenticationProvider: acquiring Graph client credential token authorityTenant={Truncate(authorityTenant, 36)} scopes={resource}/.default");

        var app = ConfidentialClientApplicationBuilder.Create(_appId)
            .WithAuthority(oauthV2)
            .WithClientSecret(_appSecret)
            .Build();

        AuthenticationResult result;
        try
        {
            result = await AcquireTokenWithRetryAsync(app, new[] { $"{resource}/.default" }, attempts: 3)
                .ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            _graphLogger.Error(ex, $"{_appName} AuthenticationProvider: token acquisition failed for appId={Truncate(_appId, 36)}.");
            throw;
        }

        _graphLogger.Warn(
            $"{_appName} AuthenticationProvider: token acquired expires-in-minutes={(result.ExpiresOn - DateTimeOffset.UtcNow).TotalMinutes:F1}");

        request.Headers.Authorization = new AuthenticationHeaderValue(bearer, result.AccessToken);
    }

    public async Task<RequestValidationResult> ValidateInboundRequestAsync(HttpRequestMessage request)
    {
        var token = request?.Headers?.Authorization?.Parameter;
        if (string.IsNullOrWhiteSpace(token))
        {
            _graphLogger.Warn($"{_appName} AuthenticationProvider: inbound request missing Bearer token.");

            return new RequestValidationResult { IsValid = false };
        }

        const string authDomain = "https://api.aps.skype.com/v1/.well-known/OpenIdConfiguration";
        var now = DateTime.UtcNow;
        if (_openIdConfiguration == null ||
            now > _prevOpenIdConfigUpdateUtc.Add(_openIdConfigRefreshInterval))
        {
            _graphLogger.Warn($"{_appName} AuthenticationProvider: refreshing JWKS/OpenId metadata from {authDomain}");

            var configurationManager = new ConfigurationManager<OpenIdConnectConfiguration>(
                authDomain,
                new OpenIdConnectConfigurationRetriever());
            _openIdConfiguration = await configurationManager.GetConfigurationAsync(CancellationToken.None).ConfigureAwait(false);
            _prevOpenIdConfigUpdateUtc = now;
        }

        var authIssuers = new[]
        {
            "https://graph.microsoft.com",
            "https://api.botframework.com",
        };

        var validationParameters = new TokenValidationParameters
        {
            ValidIssuers = authIssuers,
            ValidAudience = _appId,
            IssuerSigningKeys = _openIdConfiguration.SigningKeys,
        };

        ClaimsPrincipal claimsPrincipal;
        try
        {
            var handler = new JwtSecurityTokenHandler();
            claimsPrincipal = handler.ValidateToken(token, validationParameters, out _);
        }
        catch (Exception ex)
        {
            _graphLogger.Error(ex, $"{_appName} AuthenticationProvider: inbound JWT validation failed.");

            return new RequestValidationResult { IsValid = false };
        }

        const string tenantClaimType = "http://schemas.microsoft.com/identity/claims/tenantid";
        var tenantClaim = claimsPrincipal.FindFirst(c => string.Equals(c.Type, tenantClaimType, StringComparison.Ordinal));

        if (string.IsNullOrEmpty(tenantClaim?.Value))
        {
            _graphLogger.Warn($"{_appName} AuthenticationProvider: JWT missing tenantId claim.");

            return new RequestValidationResult { IsValid = false };
        }

        request!.Properties.TryAdd(HttpConstants.HeaderNames.Tenant, tenantClaim.Value);

        _graphLogger.Warn($"{_appName} AuthenticationProvider: JWT validated inbound tenant-prefix={Truncate(tenantClaim.Value, 12)}");

        return new RequestValidationResult { IsValid = true, TenantId = tenantClaim.Value };
    }

    private static async Task<AuthenticationResult> AcquireTokenWithRetryAsync(
        IConfidentialClientApplication app,
        string[] scopes,
        int attempts)
    {
        while (true)
        {
            attempts--;

            try
            {
                return await app.AcquireTokenForClient(scopes).ExecuteAsync().ConfigureAwait(false);
            }
            catch (Exception)
            {
                if (attempts < 1)
                {
                    throw;
                }
            }

            await Task.Delay(1000).ConfigureAwait(false);
        }
    }

    private static string Truncate(string value, int max) =>
        value.Length <= max ? value : value[..max] + "…";
}
