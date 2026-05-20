using System.Net;
using System.Net.Sockets;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Microsoft.Graph.Communications.Calls;
using Microsoft.Graph.Communications.Calls.Media;
using Microsoft.Graph.Communications.Client;
using Microsoft.Graph.Communications.Client.Authentication;
using Microsoft.Graph.Communications.Common.Telemetry;
using Microsoft.Graph.Models;
using Microsoft.Skype.Bots.Media;
using TeamsCallingBot.Authentication;
using TeamsCallingBot.LiveSummary;
using TeamsCallingBot.Models;

namespace TeamsCallingBot.Services;

public class CallService : ICallService
{
    private readonly ILogger<CallService> _logger;
    private readonly AppSettings _settings;
    private readonly SwatAssistantSettings _swatAssistant;
    private readonly IGraphLogger _graphLogger;
    private readonly IRequestAuthenticationProvider _auth;
    private readonly IChunkMlSink _chunkMlSink;
    private readonly ILiveCallMeetingRegistry _liveRegistry;
    private readonly ILiveMeetingSummaryStore _liveSummaryStore;
    private readonly ILiveMeetingAudioChunkSubscriber _liveChunkSubscriber;
    private readonly object _lock = new();
    private ICommunicationsClient? _client;

    public CallService(
        ILogger<CallService> logger,
        IOptions<AppSettings> options,
        IOptions<SwatAssistantSettings> swatAssistant,
        IGraphLogger graphLogger,
        IRequestAuthenticationProvider auth,
        IChunkMlSink chunkMlSink,
        ILiveCallMeetingRegistry liveRegistry,
        ILiveMeetingSummaryStore liveSummaryStore,
        ILiveMeetingAudioChunkSubscriber liveChunkSubscriber)
    {
        _logger = logger;
        _settings = options.Value;
        _swatAssistant = swatAssistant.Value;
        _graphLogger = graphLogger;
        _auth = auth;
        _chunkMlSink = chunkMlSink;
        _liveRegistry = liveRegistry;
        _liveSummaryStore = liveSummaryStore;
        _liveChunkSubscriber = liveChunkSubscriber;
    }

    public ICommunicationsClient? Client => _client;

    public bool IsGraphClientReady => _client != null;

    public void Initialize()
    {
        lock (_lock)
        {
            if (_client != null)
            {
                return;
            }

            if (!_settings.InitializeGraphCommunications)
            {
                _logger.LogInformation(
                    "Communications bot application id prefix (would be used for Calls.AddAsync when enabled): {AppIdPrefix}",
                    CommunicationsAppIdPrefix8(_settings.MicrosoftAppId));

                _logger.LogWarning(
                    "InitializeGraphCommunications is false: Graph Communications + media platform not started. " +
                    "Set InitializeGraphCommunications to true, install a cert, and set MediaCertificateThumbprint to enable /api/calls processing and /test/join-meeting.");
                return;
            }

            if (string.IsNullOrWhiteSpace(_settings.MicrosoftAppId)
                || string.IsNullOrWhiteSpace(_settings.MicrosoftAppPassword))
            {
                throw new InvalidOperationException("MicrosoftAppId and MicrosoftAppPassword are required in appsettings.");
            }

            if (string.IsNullOrWhiteSpace(_settings.CallbackUri) ||
                !Uri.TryCreate(_settings.CallbackUri, UriKind.Absolute, out var callback))
            {
                throw new InvalidOperationException(
                    "CallbackUri must be an absolute URL (e.g. https://your-fqdn/api/calls).");
            }

            if (string.IsNullOrWhiteSpace(_settings.MediaCertificateThumbprint))
            {
                throw new InvalidOperationException(
                    "App-hosted media requires a TLS certificate. Set MediaCertificateThumbprint (machine store) on the Windows host.");
            }

            var serviceFqdn = string.IsNullOrWhiteSpace(_settings.ServiceFqdn)
                ? callback.Host
                : _settings.ServiceFqdn;

            if (string.IsNullOrWhiteSpace(serviceFqdn))
            {
                throw new InvalidOperationException(
                    "Set ServiceFqdn in appsettings, or use a CallbackUri with a valid host (public FQDN for media).");
            }

            _logger.LogInformation("Initializing Microsoft Graph Communications client (app-hosted media, recv-only PCM)…");

            var assemblyName = GetType().Assembly.GetName().Name ?? "TeamsCallingBot";

            var builder = new CommunicationsClientBuilder(assemblyName, _settings.MicrosoftAppId, _graphLogger);

            var mediaSettings = new MediaPlatformSettings
            {
                MediaPlatformInstanceSettings = new MediaPlatformInstanceSettings
                {
                    CertificateThumbprint = _settings.MediaCertificateThumbprint,
                    InstanceInternalPort = _settings.MediaInternalPort,
                    InstancePublicPort = _settings.MediaInstanceExternalPort,
                    InstancePublicIPAddress = GetPublicOrAnyIp(),
                    ServiceFqdn = serviceFqdn,
                },

                ApplicationId = _settings.MicrosoftAppId,
                MediaPlatformLogger = new CallMediaLogger(_logger),
            };

            builder.SetAuthenticationProvider(_auth);
            builder.SetNotificationUrl(callback);
            builder.SetMediaPlatformSettings(mediaSettings);
            builder.SetServiceBaseUrl(new Uri(AppConstants.PlaceCallEndpointUrl));

            _client = builder.Build();

            _logger.LogInformation(
                "Graph Communications startup: Calls/Media bot application id prefix: {AppIdPrefix}",
                CommunicationsAppIdPrefix8(_settings.MicrosoftAppId));

            _logger.LogInformation(
                "Graph Communications client initialized. CallbackUri: {CallbackUri}; ServiceFqdn: {Fqdn}",
                _settings.CallbackUri,
                serviceFqdn);
        }
    }

    private static string CommunicationsAppIdPrefix8(string? applicationId)
    {
        if (string.IsNullOrWhiteSpace(applicationId))
        {
            return "(unset)";
        }

        var t = applicationId.Trim();

        return t.Length <= 8 ? t : t[..8];
    }

    /// <inheritdoc />
    public Task<ICall> JoinMeetingAsync(
        string? meetingId,
        string? passcode,
        string? threadId,
        string? messageId,
        CancellationToken cancellationToken = default)
    {
        var joinId = !string.IsNullOrWhiteSpace(meetingId) ? meetingId : _settings.DefaultMeetingId;

        var joinPass = !string.IsNullOrWhiteSpace(passcode) ? passcode : _settings.DefaultMeetingPasscode;

        if (string.IsNullOrWhiteSpace(joinId))
        {
            throw new InvalidOperationException(
                "Meeting join id is empty. Set query meetingId= or DefaultMeetingId in configuration.");
        }

        var th = !string.IsNullOrWhiteSpace(threadId) ? threadId : _settings.DefaultChatThreadId;

        var msg = !string.IsNullOrWhiteSpace(messageId) ? messageId : _settings.DefaultChatMessageId ?? "0";

        if (!IsGraphClientReady)
        {
            throw new InvalidOperationException(
                "Graph client is not initialized. Set InitializeGraphCommunications to true, configure MediaCertificateThumbprint, CallbackUri, and ServiceFqdn, then restart.");
        }

        var hasThread = !string.IsNullOrWhiteSpace(th);
        _logger.LogInformation(
            "Join path: joinMeetingId+passcode — JoinMeetingId={JoinId}; Passcode set: {HasPass}; ChatInfo thread attached: {WithThread}",
            joinId,
            !string.IsNullOrEmpty(joinPass),
            hasThread);

        var meetingInfo = new JoinMeetingIdMeetingInfo
        {
            Passcode = string.IsNullOrEmpty(joinPass) ? null : joinPass,
            JoinMeetingId = joinId,
        };

        var chatInfo = hasThread
            ? new ChatInfo { ThreadId = th!, MessageId = msg }
            : new ChatInfo();

        if (string.IsNullOrWhiteSpace(_settings.TenantId))
        {
            throw new InvalidOperationException(
                "AppSettings TenantId is required for JoinMeetingAsync — use Azure AD tenant GUID where Teams meetings live.");
        }

        var tenantTrimmed = _settings.TenantId.Trim();

        return ExecuteJoinMeetingPlacementAsync(chatInfo, meetingInfo, tenantTrimmed, cancellationToken, joinId.Trim());
    }

    /// <inheritdoc />
    public Task<ICall> JoinMeetingByUrlAsync(string joinWebUrl, CancellationToken cancellationToken = default)
    {
        if (!IsGraphClientReady)
        {
            throw new InvalidOperationException(
                "Graph client is not initialized. Set InitializeGraphCommunications to true, configure MediaCertificateThumbprint, CallbackUri, and ServiceFqdn, then restart.");
        }

        if (string.IsNullOrWhiteSpace(joinWebUrl))
        {
            throw new InvalidOperationException(
                "joinWebUrl is empty. Pass GET /test/join-url?url=<url-encoded HTTPS meet link>.");
        }

        var normalized = Uri.UnescapeDataString(joinWebUrl.Trim());

        var urlForLog = TeamsJoinLinkParser.DescribeUrlForDiagnostics(normalized);

        _logger.LogInformation(
            "Join path: Teams meetup-invite URL (OrganizerMeetingInfo + ChatInfo). UrlDiag={UrlDiag}",
            urlForLog);

        if (!Uri.TryCreate(normalized, UriKind.Absolute, out var joinUri))
        {
            throw new InvalidOperationException("joinWebUrl is not an absolute HTTPS URL after decoding.");
        }

        TeamsJoinLinkParser.ParseResult parsed;

        parsed = TeamsJoinLinkParser.ParseOrThrow(joinUri);

        var authorityTenant =
            !string.IsNullOrWhiteSpace(parsed.InviteContextTenantId)
                ? parsed.InviteContextTenantId.Trim()
                : (_settings.TenantId?.Trim() ?? string.Empty);

        if (string.IsNullOrWhiteSpace(authorityTenant))
        {
            throw new InvalidOperationException(
                "Could not derive Azure AD tenant GUID from invite Tid nor AppSettings:TenantId.");
        }

        _logger.LogInformation(
            "Join URL path Calls authority tenant prefix={TenantPrefix}… Invite-context Tid present: {HasInviteTid}",
            authorityTenant.Length >= 8 ? authorityTenant[..8] : authorityTenant,
            !string.IsNullOrWhiteSpace(parsed.InviteContextTenantId));

        return ExecuteJoinMeetingPlacementAsync(parsed.Chat, parsed.OrganizerMeeting, authorityTenant, cancellationToken, dashboardMeetingKey: null);
    }

    private async Task<ICall> ExecuteJoinMeetingPlacementAsync(
        ChatInfo chatInfo,
        MeetingInfo meetingInfo,
        string graphAuthorityTenant,
        CancellationToken cancellationToken,
        string? dashboardMeetingKey = null)
    {
        ArgumentNullException.ThrowIfNull(chatInfo);
        ArgumentNullException.ThrowIfNull(meetingInfo);
        ArgumentException.ThrowIfNullOrWhiteSpace(graphAuthorityTenant);

        var authority = graphAuthorityTenant.Trim();

        var mediaSession = CreateLocalMediaSession();

        var joinParams = new JoinMeetingParameters(chatInfo: chatInfo, meetingInfo: meetingInfo, mediaSession: mediaSession)
        {
            TenantId = authority,
        };

        _logger.LogInformation(
            "Calls join placement authority tenant-prefix={TenantPrefix}… MeetingInfo type={MeetingType}",
            authority.Length >= 8 ? authority[..8] : authority,
            meetingInfo.GetType().Name);

        var scenarioId = Guid.NewGuid();

        try
        {
            _logger.LogInformation(
                "Calls.AddAsync placement using Communications bot application id prefix: {AppIdPrefix}",
                CommunicationsAppIdPrefix8(_settings.MicrosoftAppId));

            await GraphOutboundTokenDiagnostics
                .TryLogClientCredentialsClaimsAsync(_logger, _settings, authority, cancellationToken)
                .ConfigureAwait(false);

            var call = await Client!.Calls()
                .AddAsync(joinParams, scenarioId, cancellationToken)
                .ConfigureAwait(false);

            _logger.LogInformation("Join AddAsync succeeded. Call Id: {CallId}", call.Id);

            if (_swatAssistant.EnableLiveSummary && !string.IsNullOrWhiteSpace(call.Id))
            {
                var meetingKey = string.IsNullOrWhiteSpace(dashboardMeetingKey) ? call.Id.Trim() : dashboardMeetingKey.Trim();
                _liveRegistry.Register(call.Id.Trim(), meetingKey);
                _liveSummaryStore.EnsureSession(meetingKey, call.Id.Trim());

                _logger.LogInformation(
                    "Live summary session registered: dashboard meetingKey prefix {MeetingPrefix}… call prefix {CallPrefix}…",
                    meetingKey.Length <= 8 ? meetingKey : meetingKey[..8] + "…",
                    call.Id.Length <= 8 ? call.Id : call.Id[..8] + "…");
            }

            if (_swatAssistant.EnableAudioCapture)
            {
                var chunkSecs = _swatAssistant.EnableLiveSummary
                    ? Math.Clamp(_swatAssistant.LiveChunkSeconds, 15, 120)
                    : 20;

                ILiveMeetingAudioChunkSubscriber? livePipe =
                    _swatAssistant.EnableLiveSummary ? _liveChunkSubscriber : null;

                var capture = new CallAudioCapture(
                    call,
                    mediaSession,
                    _logger,
                    _settings.EnableFullCallWavCapture,
                    _chunkMlSink,
                    livePipe,
                    chunkSecs);

                capture.StartListening();
            }
            else
            {
                _logger.LogInformation(
                    "SWAT mode: audio capture disabled; media session kept only for Teams join.");
            }

            return call;
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "JoinMeeting failed");
            _graphLogger.Error(ex, "JoinMeeting failed");

            throw;
        }
    }

    private ILocalMediaSession CreateLocalMediaSession(Guid mediaSessionId = default) =>
        Client!.CreateMediaSession(
            new AudioSocketSettings
            {
                StreamDirections = StreamDirection.Recvonly,
                SupportedAudioFormat = AudioFormat.Pcm16K,
                ReceiveUnmixedMeetingAudio = false,
            },
            new VideoSocketSettings
            {
                StreamDirections = StreamDirection.Inactive,
            },
            mediaSessionId: mediaSessionId);

    private static IPAddress GetPublicOrAnyIp()
    {
        try
        {
            return Dns.GetHostEntry(Dns.GetHostName())
                       .AddressList
                       .FirstOrDefault(static a => a.AddressFamily == AddressFamily.InterNetwork)
                   ?? IPAddress.Any;
        }
        catch
        {
            return IPAddress.Any;
        }
    }

    public void Dispose()
    {
        _client?.Dispose();
        _client = null;

        GC.SuppressFinalize(this);
    }

    private sealed class CallMediaLogger(ILogger<CallService> log) : IMediaPlatformLogger
    {
        public void WriteLog(Microsoft.Skype.Bots.Media.LogLevel level, string logStatement) =>
            log.LogDebug("[Skype.Bots.Media] {MediaLogLevel}: {Message}", level, logStatement);
    }
}
