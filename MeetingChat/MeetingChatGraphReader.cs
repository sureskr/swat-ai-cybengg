using System.Net.Http.Headers;
using System.Net.Mime;
using System.Text.Json;
using Microsoft.Extensions.Options;
using TeamsCallingBot.Models;
using TeamsCallingBot.Services;

namespace TeamsCallingBot.MeetingChat;

/// <summary>
/// Fetches Teams meeting/channel chat messages via Microsoft Graph REST when a <paramref name="chatId"/> GUID is supplied.
/// </summary>
/// <remarks>
/// <para>
/// <b>Correlation gap:</b> this project does not yet obtain <c>chatId</c> from <see cref="Services.CallService.JoinMeetingAsync"/>.
/// Join uses <c>JoinMeetingId</c> (+ optional Communications <c>ChatInfo.ThreadId</c>), and <c>/api/calls</c> does not deserialize
/// callback payloads—the Graph chat GUID must be sourced elsewhere or mapped later (see TODOs in codebase).
/// </para>
/// <para>
/// <b>Required app permission:</b> application permission <c>Chat.Read.All</c> (admin consent).
/// See summary in documentation / Azure portal Graph permissions.
/// </para>
/// </remarks>
public sealed class MeetingChatGraphReader : IMeetingChatReader
{
    private readonly ILogger<MeetingChatGraphReader> _logger;
    private readonly GraphSettings _graph;
    private readonly GraphApplicationAccessTokenProvider _tokenProvider;
    private readonly IHttpClientFactory _httpClientFactory;

    public MeetingChatGraphReader(
        ILogger<MeetingChatGraphReader> logger,
        IOptions<GraphSettings> graphOptions,
        GraphApplicationAccessTokenProvider tokenProvider,
        IHttpClientFactory httpClientFactory)
    {
        _logger = logger;
        _graph = graphOptions.Value;
        _tokenProvider = tokenProvider;
        _httpClientFactory = httpClientFactory;
    }

    /// <inheritdoc />
    public async Task<IReadOnlyList<MeetingChatMessage>> ReadRecentAsync(
        string? chatId,
        CancellationToken cancellationToken = default)
    {
        if (!_graph.EnableChatRead)
        {
            _logger.LogWarning("Meeting chat Graph read skipped: Graph:EnableChatRead is false (misconfiguration?).");
            return Array.Empty<MeetingChatMessage>();
        }

        if (string.IsNullOrWhiteSpace(chatId))
        {
            _logger.LogWarning(
                "Meeting chat read skipped: chatId is missing. Provide the Graph REST chat GUID (different from Communications ChatInfo.ThreadId). TODO: correlate join/callback/onlineMeeting to chatId.");

            return Array.Empty<MeetingChatMessage>();
        }

        if (!_graph.HasClientCredentials)
        {
            _logger.LogWarning(
                "Meeting chat Graph read skipped: incomplete Graph tenant/client credentials (TenantId, ClientId, ClientSecret required when EnableChatRead is true).");
            return Array.Empty<MeetingChatMessage>();
        }

        string token;
        try
        {
            token = await _tokenProvider.AcquireAccessTokenAsync(cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Graph token acquisition failed; cannot read chat messages.");
            return Array.Empty<MeetingChatMessage>();
        }

        var top = Math.Clamp(_graph.ChatMessagesTop, 1, 50);
        var safeChatSegment = Uri.EscapeDataString(chatId.Trim());

        using var req = new HttpRequestMessage(
            HttpMethod.Get,
            $"chats/{safeChatSegment}/messages?$top={top}");
        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue(MediaTypeNames.Application.Json));
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);

        _logger.LogInformation("Graph Teams chat read attempted: GET /chats/{{chatId}}/messages (chatId suffix={ChatIdSuffix})", Truncate(chatId, 12));

        using var http = _httpClientFactory.CreateClient(GraphHttpClientDefaults.TeamsGraphRest);
        HttpResponseMessage resp;
        try
        {
            resp = await http.SendAsync(req, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Graph Teams chat HTTP request failed (chat read).");
            return Array.Empty<MeetingChatMessage>();
        }

        var bodyText = resp.Content is null ? string.Empty : await resp.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
        if (!resp.IsSuccessStatusCode)
        {
            _logger.LogWarning(
                "Graph Teams chat read failed: status={Status} body={Body}",
                (int)resp.StatusCode,
                bodyText.Length > 2000 ? bodyText[..2000] + "..." : bodyText);
            return Array.Empty<MeetingChatMessage>();
        }

        List<MeetingChatMessage> list;
        try
        {
            list = ParseMessagePage(bodyText);
        }
        catch (JsonException ex)
        {
            _logger.LogWarning(ex, "Graph Teams chat read: response JSON could not be parsed.");
            return Array.Empty<MeetingChatMessage>();
        }

        _logger.LogInformation("Graph Teams chat read succeeded: messages returned={Count}", list.Count);

        list.Sort(static (a, b) =>
        {
            var ta = a.SentAtUtc?.UtcTicks ?? 0;
            var tb = b.SentAtUtc?.UtcTicks ?? 0;

            return ta.CompareTo(tb);
        });

        return list;
    }

    private static string Truncate(string s, int len) =>
        s.Length <= len ? s : s[..len] + "…";

    private static List<MeetingChatMessage> ParseMessagePage(string json)
    {
        using var doc = JsonDocument.Parse(json);

        var result = new List<MeetingChatMessage>();
        if (!doc.RootElement.TryGetProperty("value", out var valueEl) || valueEl.ValueKind != JsonValueKind.Array)
        {
            return result;
        }

        foreach (var el in valueEl.EnumerateArray())
        {
            var id = TryGetString(el, "id") ?? string.Empty;

            DateTimeOffset? sent = null;
            if (el.TryGetProperty("createdDateTime", out var cdtEl) && cdtEl.ValueKind == JsonValueKind.String &&
                DateTimeOffset.TryParse(cdtEl.GetString(), out var parsedSent))
            {
                sent = parsedSent.ToUniversalTime();
            }

            var body = TryGetNestedString(el, "body", "content") ?? string.Empty;

            result.Add(new MeetingChatMessage(id, body, sent));
        }

        return result;
    }

    private static string? TryGetString(JsonElement el, string name) =>
        el.TryGetProperty(name, out var p) && p.ValueKind == JsonValueKind.String ? p.GetString() : null;

    private static string? TryGetNestedString(JsonElement el, string objectName, string propertyName)
    {
        return el.TryGetProperty(objectName, out var nested) &&
               nested.ValueKind == JsonValueKind.Object &&
               nested.TryGetProperty(propertyName, out var p)
            ? p.ValueKind == JsonValueKind.String ? p.GetString()
            : null
            : null;
    }
}
