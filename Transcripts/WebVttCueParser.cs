using System.Globalization;
using System.Text.RegularExpressions;

namespace TeamsCallingBot.Transcripts;

/// <summary>Minimal WEBVTT cue extraction for Graph transcript content (<c>text/vtt</c>).</summary>
internal static class WebVttCueParser
{
    private static readonly Regex TimeLineRegex = new(
        @"^\s*(?<s>\S+?)\s+-->\s+(?<e>\S+)",
        RegexOptions.CultureInvariant | RegexOptions.Compiled);

    private static readonly Regex SpeakerEnvelopeRegex = new(
        @"<v[^>]*>(?<inner>.*?)</v>",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    /// <summary>Returns one segment per cue with stripped speaker tags.</summary>
    internal static IReadOnlyList<TranscriptSegment> Parse(string vtt)
    {
        if (string.IsNullOrWhiteSpace(vtt))
        {
            return Array.Empty<TranscriptSegment>();
        }

        var normalized = vtt.Replace("\r\n", "\n", StringComparison.Ordinal);
        var segments = new List<TranscriptSegment>();

        foreach (var rawBlock in normalized.Split("\n\n", StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            if (rawBlock.StartsWith("WEBVTT", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            var lines = rawBlock.Split('\n', StringSplitOptions.TrimEntries);
            if (lines.Length == 0)
            {
                continue;
            }

            var idx = 0;
            if (lines[0].Length > 0 && lines[0].All(char.IsAsciiDigit))
            {
                idx++;
            }

            if (idx >= lines.Length)
            {
                continue;
            }

            var m = TimeLineRegex.Match(lines[idx]);
            if (!m.Success)
            {
                continue;
            }

            TryMapCueTimestamp(m.Groups["s"].Value, out var start);
            TryMapCueTimestamp(m.Groups["e"].Value, out var end);
            idx++;

            var texts = new List<string>();
            for (; idx < lines.Length; idx++)
            {
                var cleaned = StripSpeaker(lines[idx]);
                if (cleaned.Length > 0)
                {
                    texts.Add(cleaned);
                }
            }

            var joined = string.Join(' ', texts);
            if (joined.Length > 0)
            {
                segments.Add(new TranscriptSegment(joined, start, end));
            }
        }

        return segments;
    }

    private static string StripSpeaker(string line)
    {
        var m = SpeakerEnvelopeRegex.Match(line.Trim());
        return m.Success ? m.Groups["inner"].Value.Trim() : line.Trim();
    }

    /// <remarks>Uses today's UTC midnight plus cue offset — diagnostic ordering only.</remarks>
    private static bool TryMapCueTimestamp(string token, out DateTimeOffset? dto)
    {
        dto = null;
        token = token.Trim();

        var parts = token.Split(':');
        if (parts.Length is < 2 or > 3)
        {
            return false;
        }

        try
        {
            double h = 0;
            double min;
            double sec;
            if (parts.Length == 3)
            {
                h = double.Parse(parts[0], CultureInfo.InvariantCulture);
                min = double.Parse(parts[1], CultureInfo.InvariantCulture);
                sec = double.Parse(parts[2], CultureInfo.InvariantCulture);
            }
            else
            {
                min = double.Parse(parts[0], CultureInfo.InvariantCulture);
                sec = double.Parse(parts[1], CultureInfo.InvariantCulture);
            }

            var ts = TimeSpan.FromHours(h) + TimeSpan.FromMinutes(min) + TimeSpan.FromSeconds(sec);
            dto = DateTimeOffset.UtcNow.Date + ts;

            return true;
        }
        catch
        {
            return false;
        }
    }
}
