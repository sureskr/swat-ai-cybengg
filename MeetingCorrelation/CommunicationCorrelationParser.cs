using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.Extensions.Logging;

namespace TeamsCallingBot.MeetingCorrelation;

/// <summary>Best-effort parsing for inbound Microsoft Graph Calling / webhook-style JSON payloads.</summary>
internal static class CommunicationCorrelationParser
{
    private static readonly Regex JwtLike = new(
        @"\beyJ[a-zA-Z0-9_-]{10,}\.[a-zA-Z0-9_-]{10,}(?:\.[a-zA-Z0-9_-]{10,})?\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    private static readonly Regex PassQuoted = new(
        @"(?ix)(""pass[\s_-]*code""|""password""|""secret"")\s*:\s*""([^""]*)""",
        RegexOptions.Compiled);

    private static readonly Regex CallsSegment = new(
        @"communications/calls\s*\(\s*(?<id>[^\)\s'""]+)\s*\)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    private static readonly Regex ChatsSegment = new(
        @"communications/chats\s*\(\s*(?<id>[^\)\s'""]+)\s*\)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    public static IReadOnlyList<MeetingCorrelationRecord> Extract(JsonDocument doc, ILogger logger)
    {
        var envelopes = ExpandCandidateNotificationRoots(doc.RootElement).ToArray();
        if (envelopes.Length == 0)
        {
            logger.LogInformation(
                "CommCorrelationParse: Parsed JSON contained no recognizable communications envelopes (expect value[], notifications[], or a standalone envelope object).");

            return Array.Empty<MeetingCorrelationRecord>();
        }

        var results = new List<MeetingCorrelationRecord>();
        foreach (var env in envelopes)
        {
            if (TryBuildRecord(env, logger, out var record))
            {
                results.Add(record);
            }
        }

        return results;
    }

    private static IEnumerable<JsonElement> ExpandCandidateNotificationRoots(JsonElement root)
    {
        switch (root.ValueKind)
        {
            case JsonValueKind.Array:
                foreach (var item in root.EnumerateArray())
                foreach (var inner in ExpandCandidateNotificationRoots(item))
                {
                    yield return inner;
                }

                yield break;
            case JsonValueKind.Object:
                if (TryGetPropertyInsensitive(root, "value", out var value) &&
                    value.ValueKind == JsonValueKind.Array)
                {
                    foreach (var item in value.EnumerateArray())
                    foreach (var inner in ExpandCandidateNotificationRoots(item))
                    {
                        yield return inner;
                    }

                    yield break;
                }

                if (TryGetPropertyInsensitive(root, "notifications", out var notes) &&
                    notes.ValueKind == JsonValueKind.Array)
                {
                    foreach (var item in notes.EnumerateArray())
                    {
                        yield return item;
                    }

                    yield break;
                }

                if (LooksLikeNotificationEnvelope(root))
                {
                    yield return root;
                }

                yield break;
            default:
                yield break;
        }
    }

    private static bool LooksLikeNotificationEnvelope(JsonElement obj) =>
        obj.ValueKind == JsonValueKind.Object
        && (TryGetPropertyInsensitive(obj, "resourceData", out _)
            || TryGetPropertyInsensitive(obj, "resourceUrl", out _)
            || TryGetPropertyInsensitive(obj, "resource", out _)
            || TryGetPropertyInsensitive(obj, "changeType", out _)
            || TryGetPropertyInsensitive(obj, "subscriptionId", out _));

    private static bool TryBuildRecord(JsonElement envelope, ILogger logger, out MeetingCorrelationRecord record)
    {
        record = default!;

        if (envelope.ValueKind != JsonValueKind.Object || !LooksLikeNotificationEnvelope(envelope))
        {
            return false;
        }

        TryGetNonEmpty(envelope, "tenantId", out var tenantId);
        TryGetNonEmpty(envelope, "resourceUrl", out var resourceUrl);
        TryGetNonEmpty(envelope, "resource", out var resourceLiteral);

        var acc = new Accumulator();
        WalkGraph(envelope, acc, logger, depth: 0, remaining: 950, jsonPath: "envelope");

        // Some notification shapes embed a JSON object as a string (e.g. resource body); walk it for organizer/meeting fields.
        ExpandEmbeddedJsonObjectString(envelope, "resource", acc, logger, "envelope");

        var callId =
            acc.CallGraphTypedId
            ?? MatchId(CallsSegment, resourceUrl)
            ?? MatchId(CallsSegment, resourceLiteral);

        var chatId =
            acc.ChatPropertyId
            ?? MatchId(ChatsSegment, resourceUrl)
            ?? MatchId(ChatsSegment, resourceLiteral);

        var primary =
            ComputePrimaryKey(callId, acc.JoinMeetingId, acc.ThreadId, acc.MessageId, acc.ResourceDataId, resourceUrl);

        record = new MeetingCorrelationRecord
        {
            PrimaryKey = primary,
            LastSeenUtc = DateTimeOffset.UtcNow,
            TenantId = tenantId,
            CallId = callId,
            ThreadId = acc.ThreadId,
            MessageId = acc.MessageId,
            JoinWebUrl = acc.JoinWebUrl,
            JoinMeetingId = acc.JoinMeetingId,
            ChatId = chatId,
            OrganizerUserId = acc.OrganizerUserId,
            MeetingInfoSnippet = acc.MeetingInfoSnippet,
            ChatInfoSnippet = acc.ChatInfoSnippet,
            ResourceUrl = resourceUrl,
            ResourceDataODataType = RedactSnippet(acc.ResourceDataODataType, max: 512),
            ResourceDataId = acc.ResourceDataId,
            ObservationCount = 1
        };

        return true;
    }

    private sealed class Accumulator
    {
        public string? ThreadId;
        public string? MessageId;
        public string? JoinWebUrl;
        public string? JoinMeetingId;
        public string? ChatPropertyId;
        public string? CallGraphTypedId;
        public string? ResourceDataId;
        public string? ResourceDataODataType;
        public string? OrganizerUserId;
        public string? MeetingInfoSnippet;
        public string? ChatInfoSnippet;

        public void SetScalar(string name, string value)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                return;
            }

            if (name.Equals("threadId", StringComparison.OrdinalIgnoreCase))
            {
                ThreadId ??= value;
                return;
            }

            if (name.Equals("messageId", StringComparison.OrdinalIgnoreCase))
            {
                MessageId ??= value;
                return;
            }

            if (name.Equals("joinWebUrl", StringComparison.OrdinalIgnoreCase) ||
                name.Equals("joinMeetingLink", StringComparison.OrdinalIgnoreCase))
            {
                JoinWebUrl ??= value;
                return;
            }

            if (name.Equals("joinMeetingId", StringComparison.OrdinalIgnoreCase))
            {
                JoinMeetingId ??= value;
                return;
            }

            if (name.Equals("chatId", StringComparison.OrdinalIgnoreCase))
            {
                ChatPropertyId ??= value;
            }
        }
    }

    private static string JsonPathSegment(string parent, string segment) =>
        string.IsNullOrEmpty(parent) ? segment : $"{parent}/{segment.Replace("/", "_", StringComparison.Ordinal)}";

    private static void ExpandEmbeddedJsonObjectString(
        JsonElement host,
        string propertyName,
        Accumulator acc,
        ILogger logger,
        string hostPath)
    {
        if (!TryGetPropertyInsensitive(host, propertyName, out var raw) ||
            raw.ValueKind != JsonValueKind.String)
        {
            return;
        }

        var s = raw.GetString()?.Trim();
        if (string.IsNullOrWhiteSpace(s))
        {
            return;
        }

        if (!s.StartsWith('{'))
        {
            logger.LogDebug(
                "CommCorrelation organizer: embedded property {Prop} at {Path} is not JSON object literal; skipping walk.",
                propertyName,
                JsonPathSegment(hostPath, propertyName));
            return;
        }

        try
        {
            using var doc = JsonDocument.Parse(s);
            var nestedPath = $"{JsonPathSegment(hostPath, propertyName)}«json»";
            logger.LogDebug(
                "CommCorrelation organizer: parsing embedded JSON from property {Prop} at {NestedPath}.",
                propertyName,
                nestedPath);
            WalkGraph(doc.RootElement, acc, logger, depth: 0, remaining: 400, jsonPath: nestedPath);
        }
        catch (JsonException ex)
        {
            logger.LogDebug(ex, "CommCorrelation organizer: embedded JSON parse failed for {Prop} at {Path}.", propertyName, hostPath);
        }
    }

    private static void WalkGraph(JsonElement el, Accumulator acc, ILogger logger, int depth, int remaining, string jsonPath)
    {
        if (remaining-- <= 0 || depth > 14)
        {
            return;
        }

        switch (el.ValueKind)
        {
            case JsonValueKind.Object:
                TryAugmentOrganizerFromObject(el, acc, logger, jsonPath);

                var otype = TryGetLeafString(el, "@odata.type");
                if (!string.IsNullOrWhiteSpace(otype) &&
                    otype.Contains("microsoft.graph.call", StringComparison.OrdinalIgnoreCase))
                {
                    var cid = TryGetLeafString(el, "id");
                    if (!string.IsNullOrWhiteSpace(cid))
                    {
                        acc.CallGraphTypedId ??= cid;
                    }
                }

                if (TryGetPropertyInsensitive(el, "meetingInfo", out var mi) && mi.ValueKind == JsonValueKind.Object)
                {
                    acc.MeetingInfoSnippet ??= RedactSnippet(mi.GetRawText());
                    WalkGraph(mi, acc, logger, depth + 1, remaining, JsonPathSegment(jsonPath, "meetingInfo"));
                }

                if (TryGetPropertyInsensitive(el, "chatInfo", out var ci) && ci.ValueKind == JsonValueKind.Object)
                {
                    acc.ChatInfoSnippet ??= RedactSnippet(ci.GetRawText());
                    WalkGraph(ci, acc, logger, depth + 1, remaining, JsonPathSegment(jsonPath, "chatInfo"));
                }

                if (TryGetPropertyInsensitive(el, "resourceData", out var rd) && rd.ValueKind == JsonValueKind.Object)
                {
                    acc.ResourceDataId ??= TryGetLeafString(rd, "id");
                    acc.ResourceDataODataType ??= TryGetLeafString(rd, "@odata.type");
                    WalkGraph(rd, acc, logger, depth + 1, remaining, JsonPathSegment(jsonPath, "resourceData"));
                }

                foreach (var p in el.EnumerateObject())
                {
                    if (SensitiveName(p.Name))
                    {
                        continue;
                    }

                    switch (p.Value.ValueKind)
                    {
                        case JsonValueKind.String:
                        case JsonValueKind.Number:
                            var literal = LeafToString(p.Value);
                            if (!string.IsNullOrWhiteSpace(literal))
                            {
                                acc.SetScalar(p.Name, literal!);
                            }

                            break;
                    }

                    switch (p.Value.ValueKind)
                    {
                        case JsonValueKind.Object:
                            WalkGraph(p.Value, acc, logger, depth + 1, remaining, JsonPathSegment(jsonPath, p.Name));
                            break;
                        case JsonValueKind.Array:
                            var i = 0;
                            foreach (var child in p.Value.EnumerateArray())
                            {
                                WalkGraph(
                                    child,
                                    acc,
                                    logger,
                                    depth + 1,
                                    remaining,
                                    $"{JsonPathSegment(jsonPath, p.Name)}[{i}]");
                                i++;
                            }

                            break;
                    }
                }

                return;
            case JsonValueKind.Array:
                {
                    var ai = 0;
                    foreach (var child in el.EnumerateArray())
                    {
                        WalkGraph(child, acc, logger, depth + 1, remaining, $"{jsonPath}[{ai}]");
                        ai++;
                    }

                    return;
                }
        }
    }

    /// <summary>Best-effort Azure AD organizer ObjectId for Graph REST <c>/users/{{id}}</c>.</summary>
    private static void TryAugmentOrganizerFromObject(JsonElement obj, Accumulator acc, ILogger logger, string jsonPath)
    {
        if (acc.OrganizerUserId is not null)
        {
            return;
        }

        var oid = TryExtractOrganizerMeetingInfoOrganizerOid(obj);

        if (oid is not null)
        {
            acc.OrganizerUserId = oid;
            logger.LogDebug(
                "CommCorrelation organizer: persisted ObjectId prefix={OidPrefix}… sourcePath={JsonPath}; pattern={Pattern}.",
                OidPrefix(oid),
                jsonPath,
                "organizerMeetingInfo.organizer identity set");

            return;
        }

        oid =
            TryExtractOidFromParticipantRole(obj, "organizer")
            ?? TryExtractOidFromParticipantRole(obj, "caller");

        if (oid is not null)
        {
            acc.OrganizerUserId = oid;
            logger.LogDebug(
                "CommCorrelation organizer: persisted ObjectId prefix={OidPrefix}… sourcePath={JsonPath}; pattern={Pattern}.",
                OidPrefix(oid),
                jsonPath,
                "organizer|caller keyed participant role / identity subtree");

            return;
        }

        oid = TryExtractOrganizerOidFromParticipantsArray(obj);
        if (oid is not null)
        {
            acc.OrganizerUserId = oid;
            logger.LogDebug(
                "CommCorrelation organizer: persisted ObjectId prefix={OidPrefix}… sourcePath={JsonPath}; pattern={Pattern}.",
                OidPrefix(oid),
                jsonPath,
                "participants[] with organizer role semantics");

            return;
        }

        oid = TryExtractFirstParticipantPreferredUserOid(obj);
        if (oid is not null)
        {
            acc.OrganizerUserId = oid;
            logger.LogDebug(
                "CommCorrelation organizer: persisted ObjectId prefix={OidPrefix}… sourcePath={JsonPath}; pattern={Pattern}.",
                OidPrefix(oid),
                jsonPath,
                "fallback first participant.identity user branch");
        }
    }

    /// <summary>
    /// Some call payloads expose the organizer as <c>organizerMeetingInfo.organizer</c> (<see cref="Microsoft.Graph.Models.IdentitySet"/>)
    /// before structured <c>participants[]</c> rows appear — capture that path for transcript REST lookups.
    /// </summary>
    private static string? TryExtractOrganizerMeetingInfoOrganizerOid(JsonElement obj)
    {
        if (!TryGetPropertyInsensitive(obj, "organizerMeetingInfo", out var ome) ||
            ome.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        if (!TryGetPropertyInsensitive(ome, "organizer", out var organizer) ||
            organizer.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        return ExtractUserOidFromIdentitySet(organizer, preferOrganizerSemantics: false)
               ?? TryGetPreferredUserOidFromTypedNode(organizer);
    }

    private static string OidPrefix(string oid, int chars = 8) =>
        oid.Length <= chars ? oid : oid[..chars] + "…";

    private static string? TryExtractOidFromParticipantRole(JsonElement obj, string roleName)
    {
        if (!TryGetPropertyInsensitive(obj, roleName, out var roleRoot) ||
            roleRoot.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        if (TryGetPropertyInsensitive(roleRoot, "user", out var userDirect) &&
            userDirect.ValueKind == JsonValueKind.Object &&
            TryGetPreferredUserOidFromTypedNode(userDirect) is { } a)
        {
            return a;
        }

        if (TryGetPropertyInsensitive(roleRoot, "identity", out var ident) &&
            ident.ValueKind == JsonValueKind.Object &&
            ExtractUserOidFromIdentitySet(ident, preferOrganizerSemantics: false) is { } b)
        {
            return b;
        }

        return ExtractUserOidFromIdentitySet(roleRoot, preferOrganizerSemantics: false);
    }

    private static string? TryExtractOrganizerOidFromParticipantsArray(JsonElement obj)
    {
        if (!TryGetPropertyInsensitive(obj, "participants", out var part) || part.ValueKind != JsonValueKind.Array)
        {
            return null;
        }

        foreach (var item in part.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Object || !ParticipantLooksLikeMeetingOrganizer(item))
            {
                continue;
            }

            if (ResolveParticipantPreferredUserOid(item) is { } oid)
            {
                return oid;
            }
        }

        return null;
    }

    private static string? TryExtractFirstParticipantPreferredUserOid(JsonElement obj)
    {
        if (!TryGetPropertyInsensitive(obj, "participants", out var part) || part.ValueKind != JsonValueKind.Array)
        {
            return null;
        }

        foreach (var item in part.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.Object)
            {
                continue;
            }

            if (ResolveParticipantPreferredUserOid(item) is { } oid)
            {
                return oid;
            }
        }

        return null;
    }

    private static bool ParticipantLooksLikeMeetingOrganizer(JsonElement participant)
    {
        if (RolesCollectionContainsInsensitive(participant, "roles", "organizer") ||
            RolesCollectionContainsInsensitive(participant, "Roles", "organizer"))
        {
            return true;
        }

        if (TryGetPropertyInsensitive(participant, "role", out var singleRole))
        {
            if (singleRole.ValueKind == JsonValueKind.String &&
                string.Equals(singleRole.GetString(), "organizer", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (singleRole.ValueKind == JsonValueKind.Array)
            {
                foreach (var r in singleRole.EnumerateArray())
                {
                    var s = LeafToString(r);
                    if (!string.IsNullOrWhiteSpace(s) &&
                        string.Equals(s.Trim(), "organizer", StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
        }

        if (TryGetPropertyInsensitive(participant, "participantRole", out var pr) &&
            pr.ValueKind == JsonValueKind.String &&
            string.Equals(pr.GetString(), "organizer", StringComparison.OrdinalIgnoreCase))
        {
            return true;
        }

        if (TryGetPropertyInsensitive(participant, "info", out var info) &&
            info.ValueKind == JsonValueKind.Object &&
            ParticipantLooksLikeMeetingOrganizer(info))
        {
            return true;
        }

        if (TryGetPropertyInsensitive(participant, "participantInfo", out var pinfo) &&
            pinfo.ValueKind == JsonValueKind.Object &&
            ParticipantLooksLikeMeetingOrganizer(pinfo))
        {
            return true;
        }

        return false;
    }

    private static bool RolesCollectionContainsInsensitive(JsonElement host, string arrayPropertyName, string matchRole)
    {
        if (!TryGetPropertyInsensitive(host, arrayPropertyName, out var arr) || arr.ValueKind != JsonValueKind.Array)
        {
            return false;
        }

        foreach (var r in arr.EnumerateArray())
        {
            var s = LeafToString(r);
            if (!string.IsNullOrWhiteSpace(s) &&
                string.Equals(s.Trim(), matchRole, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private static string? ResolveParticipantPreferredUserOid(JsonElement participant)
    {
        if (TryGetPropertyInsensitive(participant, "identity", out var identity) &&
            identity.ValueKind == JsonValueKind.Object &&
            ExtractUserOidFromIdentitySet(identity, preferOrganizerSemantics: true) is { } a)
        {
            return a;
        }

        if (TryGetPropertyInsensitive(participant, "Identity", out var identityCaps) &&
            identityCaps.ValueKind == JsonValueKind.Object &&
            ExtractUserOidFromIdentitySet(identityCaps, preferOrganizerSemantics: true) is { } b)
        {
            return b;
        }

        if (TryGetPropertyInsensitive(participant, "info", out var info) &&
            info.ValueKind == JsonValueKind.Object &&
            ResolveParticipantPreferredUserOid(info) is { } nested)
        {
            return nested;
        }

        return null;
    }

    private static string? ExtractUserOidFromIdentitySet(JsonElement identityLike, bool preferOrganizerSemantics)
    {
        if (identityLike.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        if (TryGetPropertyInsensitive(identityLike, "user", out var explicitUser) &&
            explicitUser.ValueKind == JsonValueKind.Object &&
            TryGetPreferredUserOidFromTypedNode(explicitUser) is { } a)
        {
            return a;
        }

        foreach (var p in identityLike.EnumerateObject())
        {
            if (SensitiveName(p.Name))
            {
                continue;
            }

            if (p.Value.ValueKind != JsonValueKind.Object)
            {
                continue;
            }

            if (SkipCommunicationsAppOrDeviceIdentity(p.Value))
            {
                continue;
            }

            if (TryGetPreferredUserOidFromTypedNode(p.Value) is { } oid)
            {
                return oid;
            }
        }

        _ = preferOrganizerSemantics;

        return null;
    }

    private static bool SkipCommunicationsAppOrDeviceIdentity(JsonElement typedIdentityObject)
    {
        var odata = TryGetLeafString(typedIdentityObject, "@odata.type");
        if (string.IsNullOrWhiteSpace(odata))
        {
            return false;
        }

        return odata.Contains("communicationsApplicationIdentity", StringComparison.OrdinalIgnoreCase)
               || odata.Contains("applicationIdentity", StringComparison.OrdinalIgnoreCase)
               || odata.Contains("deviceIdentity", StringComparison.OrdinalIgnoreCase);
    }

    private static string? TryGetPreferredUserOidFromTypedNode(JsonElement typedNode)
    {
        var id = TryGetLeafString(typedNode, "id");
        if (!LooksLikeAadObjectId(id))
        {
            return null;
        }

        var odata = TryGetLeafString(typedNode, "@odata.type");
        if (!string.IsNullOrWhiteSpace(odata) &&
            (odata.Contains("application", StringComparison.OrdinalIgnoreCase) ||
             odata.Contains("encrypted", StringComparison.OrdinalIgnoreCase) ||
             odata.Contains("federatedApplication", StringComparison.OrdinalIgnoreCase)))
        {
            return null;
        }

        return id;
    }

    private static bool SensitiveName(string name) =>
        name.Contains("secret", StringComparison.OrdinalIgnoreCase)
        || name.Contains("password", StringComparison.OrdinalIgnoreCase)
        || name.Contains("credential", StringComparison.OrdinalIgnoreCase)
        || name.Contains("authorization", StringComparison.OrdinalIgnoreCase)
        || name.Contains("clientState", StringComparison.OrdinalIgnoreCase)
        || name.Contains("Assertion", StringComparison.OrdinalIgnoreCase)
        || name.Contains("Encrypted", StringComparison.OrdinalIgnoreCase);

    private static string ComputePrimaryKey(
        string? callId,
        string? joinMeetingId,
        string? threadId,
        string? messageId,
        string? resourceDataId,
        string? resourceUrl)
    {
        if (!string.IsNullOrWhiteSpace(callId))
        {
            return $"call:{callId.Trim()}";
        }

        if (!string.IsNullOrWhiteSpace(joinMeetingId))
        {
            return $"meet:{joinMeetingId.Trim()}";
        }

        if (!string.IsNullOrWhiteSpace(threadId))
        {
            var msg = string.IsNullOrWhiteSpace(messageId) ? "0" : messageId.Trim();
            return $"thread:{threadId.Trim()}@{msg}";
        }

        if (!string.IsNullOrWhiteSpace(resourceDataId))
        {
            return $"resource:{resourceDataId.Trim()}";
        }

        if (!string.IsNullOrWhiteSpace(resourceUrl))
        {
            return $"url:{StableHash(resourceUrl.Trim())}";
        }

        return $"opaque:{Guid.NewGuid():n}";
    }

    private static string StableHash(string s)
    {
        var bytes = Encoding.UTF8.GetBytes(s);
        var hash = SHA256.HashData(bytes);
        return Convert.ToHexString(hash, 0, length: 12);
    }

    private static string? MatchId(Regex rx, string? urlOrLiteral)
    {
        if (string.IsNullOrWhiteSpace(urlOrLiteral))
        {
            return null;
        }

        var decoded = Uri.UnescapeDataString(urlOrLiteral.Trim());
        var m = rx.Match(decoded);
        if (!m.Success)
        {
            return null;
        }

        var id = Uri.UnescapeDataString(m.Groups["id"].Value.Trim());
        return string.IsNullOrWhiteSpace(id) ? null : id;
    }

    private static bool TryGetPropertyInsensitive(JsonElement obj, string name, out JsonElement value)
    {
        value = default;
        foreach (var p in obj.EnumerateObject())
        {
            if (!p.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            value = p.Value;

            return true;
        }

        return false;
    }

    private static bool TryGetNonEmpty(JsonElement obj, string property, out string text)
    {
        text = string.Empty;
        return TryGetPropertyInsensitive(obj, property, out var v)
               && v.ValueKind == JsonValueKind.String
               && !string.IsNullOrWhiteSpace(v.GetString())
               && !string.IsNullOrWhiteSpace(text = v.GetString()!);
    }

    private static string? TryGetLeafString(JsonElement obj, string property)
    {
        if (!TryGetPropertyInsensitive(obj, property, out var v))
        {
            return null;
        }

        return v.ValueKind switch
        {
            JsonValueKind.String => v.GetString(),
            JsonValueKind.Number => v.GetRawText(),
            _ => null
        };
    }

    private static string? LeafToString(JsonElement v) =>
        v.ValueKind switch
        {
            JsonValueKind.String => v.GetString(),
            JsonValueKind.Number => v.GetRawText(),
            _ => null
        };

    private static bool LooksLikeAadObjectId(string? s) =>
        Guid.TryParse(s, out _);

    private static string? RedactSnippet(string? raw, int max = 4096)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }

        var s = JwtLike.Replace(raw, "[jwt-redacted]");
        s = PassQuoted.Replace(s, m => $"{m.Groups[1].Value}:\"__redacted__\"");

        return s.Length <= max ? s : s[..max] + "…";
    }
}
