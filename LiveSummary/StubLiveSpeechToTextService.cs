namespace TeamsCallingBot.LiveSummary;

/// <summary>Fallback Speech-to-text when Speech:Provider is not Azure or Azure credentials are missing.</summary>
public sealed class StubLiveSpeechToTextService(ILogger<StubLiveSpeechToTextService> logger) : ILiveSpeechToTextService
{
    public Task<string> TranscribeChunkAsync(string wavPath, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var name = string.IsNullOrWhiteSpace(wavPath) ? "(no-path)" : Path.GetFileName(wavPath);

        logger.LogDebug("Stub STT path-based chunk: {File}", name);

        return Task.FromResult(
            $"[stub transcript] WAV={name}; utc={DateTime.UtcNow:O}");
    }

    public Task<string> TranscribeChunkAsync(ReadOnlyMemory<byte> wavBytes, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();

        logger.LogDebug("Stub STT byte chunk: bytes={Length}", wavBytes.Length);

        return Task.FromResult(
            $"[stub transcript] pcm-bytes={wavBytes.Length}; utc={DateTime.UtcNow:O}");
    }
}
