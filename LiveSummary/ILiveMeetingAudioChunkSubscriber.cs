namespace TeamsCallingBot.LiveSummary;

/// <summary>Receives PCM-backed WAV chunk paths from <see cref="Services.CallAudioCapture"/>.</summary>
public interface ILiveMeetingAudioChunkSubscriber
{
    void OnMeetingChunkWavReady(string graphCallId, string wavPath, int chunkOneBasedIndex);

    void OnMeetingCaptureEnded(string graphCallId);
}
