using System.Text;

using Microsoft.AspNetCore.Mvc;

using Microsoft.Graph.Communications.Client;

using TeamsCallingBot.MeetingCorrelation;
using TeamsCallingBot.Services;
using TeamsCallingBot.Util;

namespace TeamsCallingBot.Controllers;

/// <summary>Inbound webhook for Teams calling notifications: correlation ingest + Communications SDK dispatch when initialized.</summary>
[ApiController]
[Route("api/calls")]
public sealed class CallsController : ControllerBase
{
    private readonly ICommunicationNotificationIngest _commCorrelationIngest;

    private readonly ICallService _callService;

    private readonly ILogger<CallsController> _logger;

    public CallsController(
        ICommunicationNotificationIngest commCorrelationIngest,
        ICallService callService,
        ILogger<CallsController> logger)
    {
        _commCorrelationIngest = commCorrelationIngest;
        _callService = callService;
        _logger = logger;
    }

    [HttpPost]
    public async Task PostAsync(CancellationToken cancellationToken)
    {
        Request.EnableBuffering();

        string body;

        Request.Body.Position = 0;

        using (var reader = new StreamReader(
                   Request.Body,
                   Encoding.UTF8,
                   detectEncodingFromByteOrderMarks: false,
                   bufferSize: 1024,
                   leaveOpen: true))
        {
            body = await reader.ReadToEndAsync(cancellationToken).ConfigureAwait(false);
        }

        _logger.LogInformation("POST /api/calls received (bytes={BodyBytes}).", Encoding.UTF8.GetByteCount(body));

        _commCorrelationIngest.TryIngestFromNotificationBody(body);

        Request.Body.Position = 0;

        if (!_callService.IsGraphClientReady || _callService.Client is null)
        {
            _logger.LogDebug("Graph Communications client not ready; ingest only (no SDK ProcessNotificationAsync).");

            Response.StatusCode = StatusCodes.Status200OK;

            return;
        }

        var incoming = HttpHelpers.ToHttpRequestMessage(Request);

        var graphResponse =
            await _callService.Client.ProcessNotificationAsync(incoming).ConfigureAwait(false);

        await ForwardGraphWebhookResponseAsync(graphResponse, cancellationToken).ConfigureAwait(false);
    }

    private async Task ForwardGraphWebhookResponseAsync(HttpResponseMessage graphResponse, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(graphResponse);

        Response.StatusCode = (int)graphResponse.StatusCode;

        foreach (var header in graphResponse.Headers)
        {
            Response.Headers.TryAdd(header.Key, header.Value.ToArray());
        }

        if (graphResponse.Content is null)
        {
            return;
        }

        foreach (var header in graphResponse.Content.Headers)
        {
            Response.Headers.TryAdd(header.Key, header.Value.ToArray());
        }

        await graphResponse.Content
            .CopyToAsync(Response.Body, cancellationToken)
            .ConfigureAwait(false);

        await Response.Body.FlushAsync(cancellationToken).ConfigureAwait(false);
    }
}
