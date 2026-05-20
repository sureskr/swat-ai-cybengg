using Microsoft.AspNetCore.Http.Extensions;

namespace TeamsCallingBot.Util;

/// <summary>Bridges ASP.NET Core <see cref="HttpRequest"/> to <see cref="HttpRequestMessage"/> for Graph Communications processing.</summary>
public static class HttpHelpers
{
    public static HttpRequestMessage ToHttpRequestMessage(HttpRequest request)
    {
        ArgumentNullException.ThrowIfNull(request);

        var message = new HttpRequestMessage
        {
            Method = new HttpMethod(request.Method),
            RequestUri = new Uri(request.GetEncodedUrl()),
        };

        foreach (var header in request.Headers)
        {
            if (string.Equals(header.Key, "Host", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (!message.Headers.TryAddWithoutValidation(header.Key, header.Value.ToArray()) && message.Content is not null)
            {
                message.Content.Headers.TryAddWithoutValidation(header.Key, header.Value.ToArray());
            }
        }

        if (request.ContentLength is > 0 || request.Body.CanRead)
        {
            var streamContent = new StreamContent(request.Body);
            message.Content = streamContent;

            if (request.ContentType is not null &&
                !streamContent.Headers.TryAddWithoutValidation("Content-Type", request.ContentType))
            {
                //
            }
        }

        return message;
    }
}
