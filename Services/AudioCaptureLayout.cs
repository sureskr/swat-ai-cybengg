namespace TeamsCallingBot.Services;

/// <summary>Resolves WAV capture folders under the running app's base directory (deployment root).</summary>
internal static class AudioCaptureLayout
{
    /// <summary>Typically <c>{AppContext.BaseDirectory}/captures</c> → e.g. <c>C:\apps\swat-teams-agent\captures</c> when deployed there.</summary>
    public static string ResolveCaptureRoot() =>
        Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "captures"));

    public static string ResolveChunksRoot() => Path.Combine(ResolveCaptureRoot(), "chunks");
}
