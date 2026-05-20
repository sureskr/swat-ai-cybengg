namespace TeamsCallingBot.LiveSummary;

/// <summary>Speech-to-text adapter for live meeting WAV chunks (stub until Azure Speech is wired).</summary>
public interface ILiveSpeechToTextService
{
    Task<string> TranscribeChunkAsync(string wavPath, CancellationToken cancellationToken = default);

    Task<string> TranscribeChunkAsync(ReadOnlyMemory<byte> wavBytes, CancellationToken cancellationToken = default);
}
