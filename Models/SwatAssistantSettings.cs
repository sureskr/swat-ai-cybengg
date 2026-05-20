namespace TeamsCallingBot.Models;

/// <summary>Bound from configuration section <c>SwatAssistant</c>.</summary>
public sealed class SwatAssistantSettings
{
    /// <summary>
    /// When true, subscribe to meeting PCM after join (<see cref="TeamsCallingBot.Services.CallAudioCapture"/>): chunked WAV, optional full-call WAV, ML sink callbacks.
    /// When false, app-hosted media session remains for Teams join — no WAV or audio egress handling in this process.
    /// Full-call WAV is additionally gated by <see cref="AppSettings.EnableFullCallWavCapture"/>; ML uploads by <see cref="MlSettings.Enabled"/> paired with <see cref="EnableMlInference"/>.
    /// </summary>
    public bool EnableAudioCapture { get; set; } = true;

    /// <summary>Hosted ML sink; pairs with <see cref="MlSettings.Enabled"/>.</summary>
    public bool EnableMlInference { get; set; }

    /// <summary>Phase 4A: rolling live summary pipeline (stub STT) while bot is in meeting.</summary>
    public bool EnableLiveSummary { get; set; }

    /// <summary>WAV chunk duration for capture/STT when <see cref="EnableLiveSummary"/> is true (clamped 15–120 s).</summary>
    public int LiveChunkSeconds { get; set; } = 60;
}
