using Microsoft.AspNetCore.Mvc;

using TeamsCallingBot.LiveSummary;

namespace TeamsCallingBot.Controllers;

[ApiController]
[Route("api/swat")]
public sealed class SwatLiveSummaryController : ControllerBase
{
    private readonly ILiveMeetingSummaryStore _store;

    public SwatLiveSummaryController(ILiveMeetingSummaryStore store) => _store = store;

    /// <summary>JSON snapshot for dashboard consumers.</summary>
    [HttpGet("live-summary")]
    [Produces("application/json")]
    public IActionResult GetLiveSummary([FromQuery(Name = "meetingId")] string meetingId)
    {
        if (string.IsNullOrWhiteSpace(meetingId))
        {
            return BadRequest(new { error = "meetingId query parameter is required." });
        }

        var snap = _store.TryGetSnapshot(meetingId.Trim());
        if (snap is null)
        {
            return NotFound(new
            {
                error = "No live summary session for this meetingId.",
                hint = "Use joinMeetingId from /test/join-meeting or Graph call id from join-by-URL.",
                meetingId = meetingId.Trim(),
            });
        }

        return Ok(new
        {
            snap.MeetingId,
            snap.GraphCallId,
            snap.Status,
            snap.LastUpdatedUtc,
            snap.RollingSummary,
            transcriptChunks = snap.TranscriptChunks.Select(static c => new
            {
                c.ChunkOneBasedIndex,
                c.Text,
                c.ReceivedUtc,
            }),
            snap.Decisions,
            snap.ActionItems,
            snap.Risks,
        });
    }
}
