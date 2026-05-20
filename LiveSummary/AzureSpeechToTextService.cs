using System.Text;
using Microsoft.CognitiveServices.Speech;
using Microsoft.CognitiveServices.Speech.Audio;
using Microsoft.Extensions.Options;
using TeamsCallingBot.Models;

namespace TeamsCallingBot.LiveSummary;

/// <summary>Azure Cognitive Services Speech — live WAV chunk transcription (Phase 4B).</summary>
public sealed class AzureSpeechToTextService : ILiveSpeechToTextService
{
    private readonly IOptionsMonitor<SpeechSettings> _speech;
    private readonly ILogger<AzureSpeechToTextService> _logger;

    public AzureSpeechToTextService(
        IOptionsMonitor<SpeechSettings> speech,
        ILogger<AzureSpeechToTextService> logger)
    {
        _speech = speech;
        _logger = logger;
    }

    /// <inheritdoc />
    public Task<string> TranscribeChunkAsync(string wavPath, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();

        if (string.IsNullOrWhiteSpace(wavPath) || !File.Exists(wavPath))
        {
            _logger.LogWarning(
                "Transcription failed for chunk: WAV path missing or file not found ({Reason}).",
                wavPath ?? "(null)");

            return Task.FromResult(FallbackQuiet());
        }

        var fileTag = Path.GetFileName(wavPath);

        _logger.LogInformation(
            "Transcription started for chunk: file={ChunkFile}",
            fileTag);

        return TranscribeWavCoreAsync(() => AudioConfig.FromWavFileInput(wavPath), fileTag, cancellationToken);
    }

    /// <inheritdoc />
    public async Task<string> TranscribeChunkAsync(ReadOnlyMemory<byte> wavBytes, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var scratchDir =
            Path.Combine(Path.GetTempPath(), "TeamsCallingBot", "speech-scratch");

        Directory.CreateDirectory(scratchDir);

        var tmpPath = Path.Combine(scratchDir, $"stt_{Guid.NewGuid():n}.wav");
        await File.WriteAllBytesAsync(tmpPath, wavBytes.ToArray(), cancellationToken).ConfigureAwait(false);

        try
        {
            var fileTag = Path.GetFileName(tmpPath);

            _logger.LogInformation(
                "Transcription started for chunk: scratchFile={ChunkFile}",
                fileTag);

            return await TranscribeWavCoreAsync(() => AudioConfig.FromWavFileInput(tmpPath), fileTag, cancellationToken)
                .ConfigureAwait(false);
        }
        finally
        {
            TryDeleteQuiet(tmpPath);
        }
    }

    private async Task<string> TranscribeWavCoreAsync(
        Func<AudioConfig> createAudioConfig,
        string chunkDisplayName,
        CancellationToken cancellationToken)
    {
        var cfgSnap = _speech.CurrentValue;

        if (!cfgSnap.UseAzureForLiveStt || string.IsNullOrWhiteSpace(cfgSnap.AzureKey) ||
            string.IsNullOrWhiteSpace(cfgSnap.AzureRegion))
        {
            _logger.LogWarning(
                "Transcription failed for chunk {Chunk}: Azure Speech credentials incomplete at runtime.",
                chunkDisplayName);

            return FallbackQuiet();
        }

        SpeechConfig speechCfg;
        SpeechRecognizer? recognizer = null;

        AudioConfig? audioCfg = null;

        try
        {
            speechCfg =
                SpeechConfig.FromSubscription(cfgSnap.AzureKey.Trim(), cfgSnap.AzureRegion.Trim());

            speechCfg.SetProperty(PropertyId.SpeechServiceConnection_EndSilenceTimeoutMs, "3500");

            var lang = string.IsNullOrWhiteSpace(cfgSnap.Language) ? "en-US" : cfgSnap.Language.Trim();
            speechCfg.SpeechRecognitionLanguage = lang;

            audioCfg = createAudioConfig();

            recognizer = new SpeechRecognizer(speechCfg, audioCfg);

            var sb = new StringBuilder();

            var recognitionDone = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);

            var canceledMessage = "";

            recognizer.Recognized += (_, e) =>
            {
                if (e.Result.Reason == ResultReason.RecognizedSpeech &&
                    !string.IsNullOrWhiteSpace(e.Result.Text))
                {
                    sb.Append(e.Result.Text.Trim()).Append(' ');
                }
                else if (e.Result.Reason == ResultReason.NoMatch)
                {
                    _logger.LogDebug("Azure STT no-match segment (chunk {Chunk}).", chunkDisplayName);
                }
            };

            recognizer.Canceled += (_, e) =>
            {
                canceledMessage = $"Canceled Reason={e.Reason}; Details={e.ErrorDetails}";

                _logger.LogWarning(
                    "Transcription failed for chunk {Chunk}: {Reason}",
                    chunkDisplayName,
                    canceledMessage);

                recognitionDone.TrySetResult();
            };

            recognizer.SessionStopped += (_, _) =>
            {
                recognitionDone.TrySetResult();
            };

            await recognizer.StartContinuousRecognitionAsync().ConfigureAwait(false);

            using var deadline =
                CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);

            deadline.CancelAfter(TimeSpan.FromMinutes(6));

            try
            {
                await recognitionDone.Task.WaitAsync(deadline.Token).ConfigureAwait(false);
            }
            catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
            {
                _logger.LogWarning(
                    "Transcription failed for chunk {Chunk}: wait timed out (internal deadline).",
                    chunkDisplayName);

                return FallbackQuiet();
            }

            try
            {
                await recognizer.StopContinuousRecognitionAsync().ConfigureAwait(false);
            }
            catch (Exception stopEx)
            {
                _logger.LogDebug(stopEx, "Azure STT StopContinuousRecognition for chunk {Chunk}.", chunkDisplayName);
            }

            var text = sb.ToString().Trim();
            if (string.IsNullOrEmpty(text))
            {
                var reason = string.IsNullOrWhiteSpace(canceledMessage)
                    ? "no recognizable speech returned"
                    : canceledMessage;

                _logger.LogWarning(
                    "Transcription failed for chunk {Chunk}: {Reason}",
                    chunkDisplayName,
                    reason);

                return FallbackQuiet();
            }

            _logger.LogInformation(
                "Transcription completed: text length={Length} (chunk {Chunk})",
                text.Length,
                chunkDisplayName);

            return text;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex)
        {
            _logger.LogWarning(
                ex,
                "Transcription failed for chunk {Chunk}: {Reason}",
                chunkDisplayName,
                ex.Message);

            return FallbackQuiet();
        }
        finally
        {
            recognizer?.Dispose();
            audioCfg?.Dispose();
        }
    }

    private static string FallbackQuiet() =>
        LiveTranscriptUnavailable.Sentinel;

    private static void TryDeleteQuiet(string path)
    {
        try
        {
            if (path.Length > 0 && File.Exists(path))
            {
                File.Delete(path);
            }
        }
        catch
        {
            //
        }
    }
}
