namespace TeamsCallingBot.Models;

/// <summary>Inference server configuration consumed with <see cref="SwatAssistantSettings.EnableMlInference"/>.</summary>
public sealed class MlSettings
{
    public string BaseUrl { get; set; } = "http://127.0.0.1:8000";

    public string PredictEndpoint { get; set; } = "/predict";

    public int TimeoutSeconds { get; set; } = 10;

    public bool Enabled { get; set; }

    internal bool IsConfigured => Enabled && Uri.TryCreate(BaseUrl, UriKind.Absolute, out var u) &&
                                    (u.Scheme == Uri.UriSchemeHttp || u.Scheme == Uri.UriSchemeHttps);
}
