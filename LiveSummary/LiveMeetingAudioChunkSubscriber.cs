using Microsoft.Extensions.Options;
using TeamsCallingBot.Models;

namespace TeamsCallingBot.LiveSummary;

/// <summary>Queues live STT + rolling summary updates (<c>Speech:Provider</c> Stub or Azure).</summary>
public sealed class LiveMeetingAudioChunkSubscriber : ILiveMeetingAudioChunkSubscriber
{
    private readonly IOptionsMonitor<SwatAssistantSettings> _swat;
    private readonly ILiveSpeechToTextService _speechToText;
    private readonly ILiveMeetingSummaryStore _store;
    private readonly ILiveCallMeetingRegistry _registry;
    private readonly ILogger<LiveMeetingAudioChunkSubscriber> _logger;

    public LiveMeetingAudioChunkSubscriber(
        IOptionsMonitor<SwatAssistantSettings> swat,
        ILiveSpeechToTextService speechToText,
        ILiveMeetingSummaryStore store,
        ILiveCallMeetingRegistry registry,
        ILogger<LiveMeetingAudioChunkSubscriber> logger)
    {
        _swat = swat;
        _speechToText = speechToText;
        _store = store;
        _registry = registry;
        _logger = logger;
    }

    public void OnMeetingChunkWavReady(string graphCallId, string wavPath, int chunkOneBasedIndex)
    {
        var cfg = _swat.CurrentValue;
        if (!cfg.EnableLiveSummary || !cfg.EnableAudioCapture)
        {
            return;
        }

        if (string.IsNullOrWhiteSpace(graphCallId) || string.IsNullOrWhiteSpace(wavPath))
        {
            return;
        }

        _ = ProcessChunkFireAndForget(graphCallId.Trim(), wavPath, chunkOneBasedIndex);
    }

    public void OnMeetingCaptureEnded(string graphCallId)
    {
        var cfg = _swat.CurrentValue;
        if (!cfg.EnableLiveSummary)
        {
            return;
        }

        if (string.IsNullOrWhiteSpace(graphCallId))
        {
            return;
        }

        var meetingKey = _registry.ResolveDashboardMeetingKey(graphCallId.Trim()) ?? graphCallId.Trim();
        _store.MarkSessionEnded(meetingKey);

        _logger.LogInformation(
            "Live summary: capture ended for call prefix {CallPrefix}… meetingKey prefix {MeetingPrefix}…",
            Prefix(graphCallId),
            Prefix(meetingKey));
    }

    private async Task ProcessChunkFireAndForget(string graphCallId, string wavPath, int chunkOneBasedIndex)
    {
        try
        {
            var meetingKey = _registry.ResolveDashboardMeetingKey(graphCallId) ?? graphCallId;

            var text = await _speechToText.TranscribeChunkAsync(wavPath, CancellationToken.None).ConfigureAwait(false);

            _store.AppendTranscriptChunk(meetingKey, chunkOneBasedIndex, text);

            _logger.LogInformation(
                "Live summary chunk processed: meetingKey prefix {MeetingPrefix}… chunk={Chunk}; transcript prefix {TxPrefix}…",
                Prefix(meetingKey),
                chunkOneBasedIndex,
                Prefix(text, 48));
        }
        catch (Exception ex)
        {
            _logger.LogWarning(ex, "Live summary chunk pipeline failed for call prefix {CallPrefix}…", Prefix(graphCallId));
        }
    }

    private static string Prefix(string? s, int max = 8)
    {
        if (string.IsNullOrWhiteSpace(s))
        {
            return "(none)";
        }

        var t = s.Trim();

        return t.Length <= max ? t : t[..max] + "…";
    }
}
