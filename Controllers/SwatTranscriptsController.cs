using Microsoft.AspNetCore.Mvc;

using TeamsCallingBot.MeetingCorrelation;

using TeamsCallingBot.Transcripts;



namespace TeamsCallingBot.Controllers;



[ApiController]

[Route("api/swat")]

public sealed class SwatTranscriptsController : ControllerBase

{

    private readonly IPostMeetingTranscriptReader _transcripts;

    private readonly IMeetingCorrelationStore _correlationStore;



    public SwatTranscriptsController(

        IPostMeetingTranscriptReader transcripts,

        IMeetingCorrelationStore correlationStore)

    {

        _transcripts = transcripts;

        _correlationStore = correlationStore;

    }



    /// <summary>Post-meeting transcript cues via Microsoft Graph (requires correlation OrganizerUserId).</summary>

    [HttpGet("transcripts")]

    [Produces("application/json")]

    public async Task<IActionResult> GetPostMeetingTranscriptAsync(

        [FromQuery(Name = "meetingId")] string meetingId,

        CancellationToken cancellationToken)

    {

        if (string.IsNullOrWhiteSpace(meetingId))

        {

            return BadRequest(new

            {

                errorCode = "MISSING_MEETING_ID",

                message = "Query parameter meetingId (Teams joinMeetingId) is required.",

                segments = Array.Empty<object>(),

                documentationHints = TranscriptGraphReader.PermissionDocumentationHints

            });

        }



        var correlation = _correlationStore.TryGetLatestByJoinMeetingId(meetingId.Trim());

        var result = await _transcripts

            .GetByJoinMeetingIdAsync(meetingId.Trim(), cancellationToken)

            .ConfigureAwait(false);



        return Ok(new

        {

            meetingId = meetingId.Trim(),

            correlationMatched = correlation is not null,

            correlationPrimaryKey = correlation?.PrimaryKey,

            organizerUserIdPrefix = correlation?.OrganizerUserId is { Length: > 0 } o

                ? (o.Length <= 12 ? o : o[..12] + "…")

                : null,

            segments = result.Segments,

            errorCode = result.ErrorCode,

            message = result.Message,

            documentationHints = result.DocumentationHints ?? TranscriptGraphReader.PermissionDocumentationHints

        });

    }

}

