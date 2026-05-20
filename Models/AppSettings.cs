namespace TeamsCallingBot.Models;

/// <summary>Root-bound appsettings keys for Teams calling / media bootstrap.</summary>
public sealed class AppSettings
{
    /// <summary>
    /// Azure Bot / Entra application id used by Graph Communications (<c>Calls.AddAsync</c>). When empty at bind time,
    /// startup copies <c>Graph:ClientId</c> so Calls matches REST transcript/chat registration.
    /// </summary>
    public string MicrosoftAppId { get; set; } = string.Empty;

    /// <summary>Client secret paired with <see cref="MicrosoftAppId"/>; falls back from <c>Graph:ClientSecret</c> when empty.</summary>
    public string MicrosoftAppPassword { get; set; } = string.Empty;

    /// <summary>Azure AD tenant where Teams meetings reside; used as Calls authority when not overridden elsewhere.</summary>
    public string? TenantId { get; set; }

    /// <summary>Public HTTPS webhook base for inbound Graph notifications (<c>{{CallbackUri}}</c> should match ingress route).</summary>
    public string? CallbackUri { get; set; }

    public string? ServiceFqdn { get; set; }

    public string? MediaCertificateThumbprint { get; set; }

    public int MediaInternalPort { get; set; } = 8445;

    public int MediaInstanceExternalPort { get; set; } = 8445;

    /// <summary>Starts Graph Communications platform + outbound media when true.</summary>
    public bool InitializeGraphCommunications { get; set; }

    public string? DefaultMeetingId { get; set; }

    public string? DefaultMeetingPasscode { get; set; }

    public string? DefaultChatThreadId { get; set; }

    public string? DefaultChatMessageId { get; set; }

    /// <summary>Optional debug WAV for entire PCM stream (distinct from chunked ML paths).</summary>
    public bool EnableFullCallWavCapture { get; set; }
}
