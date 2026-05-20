using System.Net;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.Graph.Models;

namespace TeamsCallingBot.Services;

/// <summary>
/// Parses Teams <c>/l/meetup-join/</c> HTTPS links into <see cref="ChatInfo"/> + <see cref="OrganizerMeetingInfo"/>.
/// </summary>
internal static class TeamsJoinLinkParser
{
    private static readonly Regex MeetupPathRegex = new(
        @"/l/meetup-join/(?<thread>[^/]+)/(?<message>\d+)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    private sealed class TeamsUrlContextDto
    {
        public string? Tid { get; set; }

        public string? Oid { get; set; }

        /// <remarks>Teams sometimes mirrors reply/message ids.</remarks>
        public string? MessageId { get; set; }
    }

    /// <summary>Tenant advertised in invite context (<c>Tid</c>), when decoded.</summary>
    internal sealed record ParseResult(ChatInfo Chat, OrganizerMeetingInfo OrganizerMeeting, string? InviteContextTenantId);

    internal static ParseResult ParseOrThrow(Uri joinUri)
    {
        var path = Uri.UnescapeDataString(joinUri.AbsolutePath);
        var m = MeetupPathRegex.Match(path);

        if (!m.Success ||
            !string.Equals(joinUri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase) ||
            !joinUri.Host.Equals("teams.microsoft.com", StringComparison.OrdinalIgnoreCase))
        {
            throw new InvalidOperationException(
                "Only https://teams.microsoft.com/l/meetup-join/... links are supported. " +
                "Use GET /test/join-meeting?meetingId=&passcode= for Teams joinMeetingId-based joins.");
        }

        var threadRaw = WebUtility.UrlDecode(m.Groups["thread"].Value.Trim());

        var threadId = string.IsNullOrEmpty(threadRaw) ? string.Empty : Uri.UnescapeDataString(threadRaw).Trim();

        var messageId = m.Groups["message"].Value.Trim();

        string? inviteTid = null;
        TeamsUrlContextDto? ctx = null;
        var qs = QueryHelpers.ParseQuery(joinUri.Query);

        if (qs.TryGetValue("context", out var cxVal) && cxVal.Count > 0)
        {
            var rawCtxEncoded = cxVal[0]!;
            var rawCtx = Uri.UnescapeDataString(WebUtility.UrlDecode(rawCtxEncoded) ?? rawCtxEncoded);
            ctx = DeserializeContext(rawCtx);
            inviteTid = ctx?.Tid?.Trim();

            messageId =
                ctx?.MessageId is { Length: > 0 } mid
                    ? mid.Trim()
                    : messageId;
        }

        if (ctx is null || string.IsNullOrWhiteSpace(ctx.Oid))
        {
            throw new InvalidOperationException(
                "Teams join URL must include '?context={'Tid':'...','Oid':'...',...}'. Missing organizer (Oid); cannot build OrganizerMeetingInfo.");
        }

        var oid = ctx.Oid.Trim();

        var chat = new ChatInfo
        {
            ThreadId = threadId,
            MessageId = messageId,
        };

        if (!string.IsNullOrWhiteSpace(ctx.MessageId))
        {
            chat.ReplyChainMessageId = ctx.MessageId.Trim();
        }

        Identity userIdentity = new() { Id = oid };

        if (!string.IsNullOrWhiteSpace(inviteTid))
        {
            userIdentity.AdditionalData ??= new Dictionary<string, object>(StringComparer.Ordinal);
            userIdentity.AdditionalData["tenantId"] = inviteTid;
        }

        var organizerMeeting = new OrganizerMeetingInfo { Organizer = new IdentitySet { User = userIdentity } };

        return new ParseResult(chat, organizerMeeting, string.IsNullOrWhiteSpace(inviteTid) ? null : inviteTid);
    }

    private static TeamsUrlContextDto? DeserializeContext(string rawJsonLike)
    {
        try
        {
            var options = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };

            return JsonSerializer.Deserialize<TeamsUrlContextDto>(rawJsonLike, options);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>Redacts the query portion after the first 20 characters.</summary>
    internal static string DescribeUrlForDiagnostics(string rawJoinUrlInput)
    {
        if (string.IsNullOrWhiteSpace(rawJoinUrlInput))
        {
            return "(empty)";
        }

        if (!Uri.TryCreate(rawJoinUrlInput.Trim(), UriKind.Absolute, out var u))
        {
            return Truncate(WebUtility.UrlDecode(rawJoinUrlInput) ?? rawJoinUrlInput, 200);
        }

        var q = u.Query;
        var head = $"{u.Scheme}://{u.Authority}{u.AbsolutePath}";

        if (string.IsNullOrEmpty(q) || q == "?")
        {
            return head;
        }

        var qt = q.StartsWith("?", StringComparison.Ordinal) ? q.AsSpan(1) : q.AsSpan();

        if (qt.Length <= 20)
        {
            return $"{head}?{qt.ToString()}";
        }

        return $"{head}?{qt[..20].ToString()}...[query-redacted]";
    }

    private static string Truncate(string s, int maxLen) =>
        s.Length <= maxLen ? s : s[..maxLen] + "…";
}
