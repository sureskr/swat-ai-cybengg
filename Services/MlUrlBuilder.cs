namespace TeamsCallingBot.Services;

internal static class MlUrlBuilder
{
    internal static Uri BuildPredictionUri(Models.MlSettings ml)
    {
        var sep = ml.PredictEndpoint.StartsWith('/') ? string.Empty : "/";

        return new Uri($"{ml.BaseUrl.TrimEnd('/')}{sep}{ml.PredictEndpoint.Trim('/')}", UriKind.Absolute);
    }
}
