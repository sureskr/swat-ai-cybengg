using System.IdentityModel.Tokens.Jwt;
using Microsoft.Extensions.Logging;
using TeamsCallingBot.Models;

namespace TeamsCallingBot.Services;

/// <summary>
/// Lightweight diagnostics prior to Calls <see cref="Microsoft.Graph.Communications.Calls.ICallCollection.AddAsync"/> join placement.
/// </summary>
internal static class GraphOutboundTokenDiagnostics
{
    public static Task TryLogClientCredentialsClaimsAsync(
        ILogger logger,
        AppSettings settings,
        string graphAuthorityTenantUsedOnJoin,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();

        if (logger.IsEnabled(LogLevel.Debug))
        {
            logger.LogDebug(
                "Outbound join diagnostics: Calls authority tenant used={TenantPrefix} AppTenantId-setting-prefix={CfgPrefix}",
                Prefix(graphAuthorityTenantUsedOnJoin),
                Prefix(settings.TenantId));
        }

        return Task.CompletedTask;
    }

    internal static void LogDecodedJwtAudienceTid(ILogger logger, string jwt, LogLevel level = LogLevel.Debug)
    {
        if (!logger.IsEnabled(level))
        {
            return;
        }

        try
        {
            var tok = new JwtSecurityToken(jwt);

            logger.Log(level, "JWT diagnostic: audience={Audience} issuer={Issuer} tid-claim-prefix={TidPrefix}",
                string.Join(",", tok.Audiences),
                tok.Issuer,
                Prefix(tok.Claims.FirstOrDefault(c =>
                    string.Equals(c.Type, "tid", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(c.Type, "http://schemas.microsoft.com/identity/claims/tenantid",
                        StringComparison.OrdinalIgnoreCase))?.Value));
        }
        catch
        {
            logger.Log(level, "JWT diagnostic: unparsable bearer token snippet");
        }
    }

    private static string Prefix(string? s) =>
        string.IsNullOrWhiteSpace(s) ? "(none)" : (s.Length <= 12 ? s : s[..12] + "…");
}
