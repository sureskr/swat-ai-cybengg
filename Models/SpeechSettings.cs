namespace TeamsCallingBot.Models;

/// <summary>Configuration for live Speech-to-text (Phase 4B).</summary>
public sealed class SpeechSettings
{
    /// <summary><c>Azure</c> uses Cognitive Services Speech; otherwise use stub implementation.</summary>
    public string Provider { get; set; } = "Stub";

    public string AzureKey { get; set; } = string.Empty;

    public string AzureRegion { get; set; } = string.Empty;

    public string Language { get; set; } = "en-US";

    public bool WantsAzure => string.Equals(Provider, "Azure", StringComparison.OrdinalIgnoreCase);

    public bool HasAzureCredential =>
        !string.IsNullOrWhiteSpace(AzureKey) && !string.IsNullOrWhiteSpace(AzureRegion);

    public bool UseAzureForLiveStt => WantsAzure && HasAzureCredential;
}
