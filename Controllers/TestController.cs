using Microsoft.AspNetCore.Mvc;
using Microsoft.Graph.Communications.Calls;

using TeamsCallingBot.Services;

namespace TeamsCallingBot.Controllers;

/// <summary>Local/manual join probes for validating Graph Communications bootstrap.</summary>
[ApiController]
[Route("test")]
public sealed class TestController : ControllerBase
{
    private readonly ICallService _callService;
    private readonly ILogger<TestController> _logger;

    public TestController(ICallService callService, ILogger<TestController> logger)
    {
        _callService = callService;
        _logger = logger;
    }

    /// <summary>Join configured or query-specified Teams meeting (<c>Calls.AddAsync</c> join flow).</summary>
    [HttpGet]
    [Route("join-meeting")]
    public async Task<IActionResult> JoinMeetingGetAsync(
        [FromQuery] string? meetingId,
        [FromQuery] string? passcode,
        [FromQuery] string? threadId,
        [FromQuery] string? messageId,
        CancellationToken cancellationToken)
    {
        if (!_callService.IsGraphClientReady)
        {
            return Problem(
                title: ServiceUnavailableTitle,
                detail: UnavailableHint,
                statusCode: StatusCodes.Status503ServiceUnavailable);
        }

        try
        {
            ICall call = await _callService
                .JoinMeetingAsync(meetingId, passcode, threadId, messageId, cancellationToken)
                .ConfigureAwait(false);

            return Ok($"Joined meeting. Call Id: {call.Id}");
        }
        catch (Exception ex) when (!IsLikelyMisconfiguration(ex))
        {
            _logger.LogError(ex, "join-meeting failed");

            throw;
        }
        catch (Exception ex)
        {
            var msg = ex.GetBaseException().Message;

            _logger.LogWarning(ex, "join-meeting unavailable: {Msg}", msg);

            return Problem(
                title: ServiceUnavailableTitle,
                detail: $"{UnavailableHint}\n\n{msg}",
                statusCode: StatusCodes.Status503ServiceUnavailable);
        }
    }

    /// <summary>Join via decoded Teams invite URL (<c>OrganizerMeetingInfo</c> join path).</summary>
    [HttpGet]
    [Route("join-url")]
    public async Task<IActionResult> JoinByUrlAsync([FromQuery] string url, CancellationToken cancellationToken)
    {
        if (!_callService.IsGraphClientReady)
        {
            return Problem(
                title: ServiceUnavailableTitle,
                detail: UnavailableHint,
                statusCode: StatusCodes.Status503ServiceUnavailable);
        }

        if (string.IsNullOrWhiteSpace(url))
        {
            return Problem(
                title: "Missing url",
                detail: "Pass ?url=<url-encoded HTTPS meet link>.",
                statusCode: StatusCodes.Status400BadRequest);
        }

        try
        {
            ICall call = await _callService.JoinMeetingByUrlAsync(url, cancellationToken).ConfigureAwait(false);

            return Ok($"Joined from URL. Call Id: {call.Id}");
        }
        catch (Exception ex) when (!IsLikelyMisconfiguration(ex))
        {
            _logger.LogError(ex, "join-url failed");

            throw;
        }
        catch (Exception ex)
        {
            var msg = ex.GetBaseException().Message;

            _logger.LogWarning(ex, "join-url unavailable: {Msg}", msg);

            return Problem(
                title: ServiceUnavailableTitle,
                detail: $"{UnavailableHint}\n\n{msg}",
                statusCode: StatusCodes.Status503ServiceUnavailable);
        }
    }

    private const string ServiceUnavailableTitle = "Join service unavailable";

    private static string UnavailableHint =>
        "Ensure InitializeGraphCommunications=true, CallbackUri/public ServiceFqdn, MediaCertificateThumbprint (Windows cert store), and AppSettings:MicrosoftAppId/Password/TenantId. " +
        "Graph client did not initialize or join prerequisites failed.";

    private static bool IsLikelyMisconfiguration(Exception ex) =>
        IsJoinServiceUnavailableMessage(ex.Message) || IsJoinServiceUnavailableMessage(ex.GetBaseException().Message);

    internal static bool IsJoinServiceUnavailableMessage(string? message)
    {
        if (string.IsNullOrWhiteSpace(message))
        {
            return false;
        }

        static bool ContainsInsensitive(string hay, string needle) =>
            hay.Contains(needle, StringComparison.OrdinalIgnoreCase);

        return ContainsInsensitive(message, "not initialized")
               || ContainsInsensitive(message, "MediaCertificateThumbprint")
               || ContainsInsensitive(message, "InitializeGraphCommunications")
               || ContainsInsensitive(message, "Could not derive")
               || ContainsInsensitive(message, "TenantId")
               || ContainsInsensitive(message, "ServiceFqdn")
               || ContainsInsensitive(message, "callback");
    }
}
