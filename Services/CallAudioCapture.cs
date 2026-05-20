using Microsoft.Graph.Communications.Calls;
using Microsoft.Graph.Communications.Calls.Media;
using Microsoft.Graph.Communications.Resources;
using Microsoft.Graph.Models;
using Microsoft.Skype.Bots.Media;
using TeamsCallingBot.LiveSummary;

namespace TeamsCallingBot.Services;

/// <summary>
/// Incoming <see cref="IAudioSocket.AudioMediaReceived"/> (16 kHz, 16-bit, mono PCM) → optional chunk WAV files and ML sink callbacks.
/// </summary>
internal sealed class CallAudioCapture : IDisposable
{
    private readonly string _captureRoot;
    private readonly string _chunksRoot;

    private readonly int _chunkPcmBytes;

    private readonly ICall _call;
    private readonly ILocalMediaSession _localMedia;
    private readonly ILogger _logger;
    private readonly IChunkMlSink? _chunkMlSink;
    private readonly ILiveMeetingAudioChunkSubscriber? _liveSubscriber;
    private readonly bool _enableFullCallWavCapture;
    private readonly string _callIdSafe;

    /// <summary>Optional single-file recording (debug).</summary>
    private readonly string _fullCallWavPath;
    private readonly object _lock = new();
    private readonly ResourceEventHandler<ICall, Call> _onCallUpdated;

    private readonly EventHandler<AudioMediaReceivedEventArgs> _onAudio;
    private CallWavWriter? _fullCallWriter;
    private readonly byte[] _chunkBuffer;
    private int _chunkFill;

    /// <summary>Next 1-based chunk index.</summary>
    private int _nextChunkIndex = 1;
    private long _totalBytes;

    private DateTime _lastProgressUtc;
    private bool _captureActive;
    private bool _ended;

    private bool _firstFrameLogged;

    public CallAudioCapture(
        ICall call,
        ILocalMediaSession localMedia,
        ILogger logger,
        bool enableFullCallWavCapture = false,
        IChunkMlSink? chunkMlSink = null,
        ILiveMeetingAudioChunkSubscriber? liveSubscriber = null,
        int chunkDurationSeconds = 20)
    {
        _call = call;
        _localMedia = localMedia;
        _logger = logger;
        _chunkMlSink = chunkMlSink;
        _liveSubscriber = liveSubscriber;
        _enableFullCallWavCapture = enableFullCallWavCapture;
        _captureRoot = AudioCaptureLayout.ResolveCaptureRoot();
        _chunksRoot = AudioCaptureLayout.ResolveChunksRoot();
        var secs = Math.Clamp(chunkDurationSeconds, 1, 120);
        _chunkPcmBytes = 16000 * 2 * secs;
        _chunkBuffer = new byte[_chunkPcmBytes];
        _callIdSafe = string.IsNullOrEmpty(call.Id) ? Guid.NewGuid().ToString("N") : SanitizeFileSegment(call.Id);
        _fullCallWavPath = Path.Combine(_captureRoot, $"call_{_callIdSafe}.wav");
        _onCallUpdated = OnCallUpdated;
        _onAudio = OnAudioFrame;
    }

    public void StartListening()
    {
        _call.OnUpdated += _onCallUpdated;
        _localMedia.AudioSocket.AudioMediaReceived += _onAudio;
    }

    private static string SanitizeFileSegment(string s)
    {
        var invalid = Path.GetInvalidFileNameChars();

        var chars = s.Select(c => invalid.Contains(c) ? '_' : c).ToArray();

        return new string(chars);
    }

    private void OnCallUpdated(object? sender, ResourceEventArgs<Call> e)
    {
        if (e.NewResource?.State is not { } state)
        {
            return;
        }

        if (state == CallState.Established)
        {
            lock (_lock)
            {
                if (_ended) return;
                if (_captureActive) return;
                Directory.CreateDirectory(_captureRoot);
                Directory.CreateDirectory(_chunksRoot);
                if (_enableFullCallWavCapture)
                {
                    _logger.LogDebug("Full-call WAV (debug) enabled: {Path}", _fullCallWavPath);
                    _fullCallWriter = new CallWavWriter(_fullCallWavPath);
                }

                _chunkFill = 0;
                _nextChunkIndex = 1;
                _captureActive = true;
                _lastProgressUtc = DateTime.UtcNow;
                _logger.LogInformation(
                    "Call established; chunk capture: captureRoot={CaptureRoot}; chunkDir={ChunkDir}; chunk PCM bytes per WAV file={ChunkBytes}.",
                    _captureRoot,
                    _chunksRoot,
                    _chunkPcmBytes);
            }
        }
        else if (IsCallTerminal(state))
        {
            StopCapture($"call state: {state}");
        }
    }

    private static bool IsCallTerminal(CallState state) => state == CallState.Terminated;

    private void OnAudioFrame(object? sender, AudioMediaReceivedEventArgs e)
    {
        using var buffer = e.Buffer;
        if (buffer is null) return;
        if (buffer.Length == 0) return;
        if (buffer.Data == IntPtr.Zero) return;

        if (!_captureActive) return;
        var len = buffer.Length;

        if (len > int.MaxValue) return;
        var ptr = buffer.Data;
        var frame = new byte[(int)len];
        System.Runtime.InteropServices.Marshal.Copy(ptr, frame, 0, (int)len);

        if (!_firstFrameLogged)
        {
            _firstFrameLogged = true;
            _logger.LogInformation("Audio frame received (len={Length} bytes).", len);
        }

        var now = DateTime.UtcNow;

        lock (_lock)
        {
            if (!_captureActive) return;
            AppendPcmIntoChunks(frame);

            _fullCallWriter?.WritePcm(frame);

            _totalBytes += len;
            if ((now - _lastProgressUtc).TotalSeconds >= 5.0)
            {
                _lastProgressUtc = now;
                _logger.LogInformation("Audio received (cumulative): {Kb:F0} KB", _totalBytes / 1024.0);
            }
        }
    }

    private void AppendPcmIntoChunks(ReadOnlySpan<byte> pcm)
    {
        var offset = 0;
        while (offset < pcm.Length)
        {
            var room = _chunkPcmBytes - _chunkFill;

            var take = Math.Min(room, pcm.Length - offset);

            pcm.Slice(offset, take).CopyTo(_chunkBuffer.AsSpan(_chunkFill));

            _chunkFill += take;

            offset += take;

            if (_chunkFill == _chunkPcmBytes)
            {
                WriteChunkWav(closeAfterFull: true);
                _chunkFill = 0;
            }
        }
    }

    private void WriteChunkWav(bool closeAfterFull)
    {
        var n = _nextChunkIndex++;
        var fileName = $"call_{_callIdSafe}_chunk_{n:000}.wav";
        var path = Path.Combine(_chunksRoot, fileName);
        var pcmSpan = closeAfterFull ? _chunkBuffer.AsSpan(0, _chunkPcmBytes) : _chunkBuffer.AsSpan(0, _chunkFill);
        using (var w = new CallWavWriter(path))
        {
            w.WritePcm(pcmSpan);
        }

        var sizeKb = pcmSpan.Length / 1024.0;
        _logger.LogInformation("Chunk saved: chunkIndex={ChunkIndex}, size={SizeKb}, path={Path}", n, sizeKb, path);
        _chunkMlSink?.OnChunkWavWritten(path, n);

        var cid = _call.Id ?? string.Empty;
        if (!string.IsNullOrWhiteSpace(cid))
        {
            _liveSubscriber?.OnMeetingChunkWavReady(cid, path, n);
        }
    }

    private void FlushPartialChunkIfAny()
    {
        if (_chunkFill <= 0) return;
        WriteChunkWav(closeAfterFull: false);
        _chunkFill = 0;
    }

    private void StopCapture(string reason)
    {
        CallWavWriter? fullDispose = null;

        lock (_lock)
        {
            if (_ended) return;

            _ended = true;

            _captureActive = false;

            FlushPartialChunkIfAny();

            fullDispose = _fullCallWriter;
            _fullCallWriter = null;
        }

        var cid = _call.Id ?? string.Empty;
        if (!string.IsNullOrWhiteSpace(cid))
        {
            _liveSubscriber?.OnMeetingCaptureEnded(cid);
        }

        if (_enableFullCallWavCapture)
        {
            _logger.LogInformation("Stopping full-call WAV ({Reason}) if any: {Path}", reason, _fullCallWavPath);
        }

        fullDispose?.Dispose();

        if (_totalBytes > 0)
        {
            _logger.LogInformation("Audio capture stopped ({Reason}); cumulative PCM: {Kb:F0} KB", reason, _totalBytes / 1024.0);
        }

        _call.OnUpdated -= _onCallUpdated;
        _localMedia.AudioSocket.AudioMediaReceived -= _onAudio;
    }

    public void Dispose() => StopCapture("dispose");
}
