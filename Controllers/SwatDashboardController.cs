using System.Net;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Mvc;

using TeamsCallingBot.LiveSummary;

namespace TeamsCallingBot.Controllers;

/// <summary>Executive-facing live meeting intelligence viewer.</summary>
[Route("swat")]
public sealed class SwatDashboardController : Controller
{
    private readonly ILiveMeetingSummaryStore _store;

    private static readonly Regex StripStubNoise = new(
        @"\bstub\b|\[stub[^\]]*\]|\(stub\)|\[stub transcript[^\]]*\]",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

    private static readonly Regex StripBracketChunkPrefix = new(
        @"^\s*\[\d+\]\s*",
        RegexOptions.CultureInvariant | RegexOptions.Compiled);

    public SwatDashboardController(ILiveMeetingSummaryStore store) => _store = store;

    [HttpGet("dashboard")]
    public IActionResult Dashboard([FromQuery(Name = "meetingId")] string meetingId)
    {
        if (string.IsNullOrWhiteSpace(meetingId))
        {
            return Content(
                HtmlShell(
                    innerHtml: """
                        <div class="card empty-state">
                            <p class="lead">Choose a meeting to view live intelligence.</p>
                            <p class="subtle">Add <span class="kbd">?meetingId=</span> to this page address using the meeting reference your team shared.</p>
                        </div>
                        """,
                    autoRefreshMetaHtml: string.Empty),
                "text/html; charset=utf-8");
        }

        var id = meetingId.Trim();
        var snap = _store.TryGetSnapshot(id);

        if (snap is null)
        {
            return Content(
                HtmlShell(
                    innerHtml: """
                        <div class="card empty-state">
                            <p class="lead">No live intelligence is available for this meeting reference yet.</p>
                            <p class="subtle">When the assistant joins with live summaries enabled, content will appear here automatically.</p>
                        </div>
                        """,
                    autoRefreshMetaHtml: string.Empty),
                "text/html; charset=utf-8");
        }

        var isLive = string.Equals(snap.Status, "live", StringComparison.OrdinalIgnoreCase);
        var statusRow = isLive
            ? "<span class=\"status-live\"><span class=\"status-dot\" aria-hidden=\"true\"></span> Meeting Active</span>"
            : "<span class=\"status-ended\"><span class=\"status-dot ended\" aria-hidden=\"true\"></span> Meeting ended</span>";

        var lastUpdatedFormatted =
            snap.LastUpdatedUtc.ToString(
                "MMMM d, yyyy · h:mm tt",
                System.Globalization.CultureInfo.InvariantCulture) + " UTC";

        var summaryBody = DemoPolishedPlainText(snap.RollingSummary);
        var summaryBlock = string.IsNullOrWhiteSpace(summaryBody)
            ? "<p class=\"subtle\">Summary will appear as discussion progresses.</p>"
            : $"<div class=\"prose\">{WebUtility.HtmlEncode(summaryBody)}</div>";

        var transcriptsOrdered =
            snap.TranscriptChunks.OrderBy(static c => c.ReceivedUtc).TakeLast(20).ToList();

        string transcriptBody;
        if (transcriptsOrdered.Count == 0)
        {
            transcriptBody =
                "<p class=\"subtle\">Transcript excerpts will appear once speech is captured and processed.</p>";
        }
        else
        {
            var sb = new System.Text.StringBuilder();
            foreach (var c in transcriptsOrdered)
            {
                var msg = DemoPolishedPlainText(c.Text);
                if (string.IsNullOrWhiteSpace(msg))
                {
                    continue;
                }

                var t = c.ReceivedUtc.ToString("h:mm tt", System.Globalization.CultureInfo.InvariantCulture);
                sb.Append("<div class=\"transcript-row\">");
                sb.Append("<span class=\"transcript-time\">")
                    .Append(WebUtility.HtmlEncode(t))
                    .Append("</span>");
                sb.Append("<p class=\"transcript-text\">")
                    .Append(WebUtility.HtmlEncode(msg))
                    .Append("</p></div>");
            }

            transcriptBody = sb.Length == 0
                ? "<p class=\"subtle\">No excerptable speech in recent intervals.</p>"
                : $"<div class=\"transcript-list\">{sb}</div>";
        }

        var inner =
            "<section class=\"card hero-meta\">" +
            $"<div class=\"status-row\">{statusRow}</div>" +
            "<p class=\"last-updated\">Last updated: <strong>" +
            WebUtility.HtmlEncode(lastUpdatedFormatted) +
            "</strong></p></section>" +
            "<section class=\"card\"><h2 class=\"card-title\">Rolling Summary</h2>" +
            summaryBlock +
            "</section>" +
            "<section class=\"card\"><h2 class=\"card-title\">Live Transcript</h2>" +
            transcriptBody +
            "</section>" +
            "<div class=\"grid\">" +
            "<section class=\"card\"><h2 class=\"card-title\">Action Items</h2>" +
            ListOrEmptyPlaceholder(snap.ActionItems) +
            "</section>" +
            "<section class=\"card\"><h2 class=\"card-title\">Decisions</h2>" +
            ListOrEmptyPlaceholder(snap.Decisions) +
            "</section>" +
            "<section class=\"card\"><h2 class=\"card-title\">Risks / Blockers</h2>" +
            ListOrEmptyPlaceholder(snap.Risks) +
            "</section></div>";

        var refreshMeta = BuildAutoRefreshMeta(id);

        return Content(HtmlShell(innerHtml: inner, autoRefreshMetaHtml: refreshMeta), "text/html; charset=utf-8");
    }

    /// <summary>Presentation-only cleanup for exec view only.</summary>
    private static string DemoPolishedPlainText(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return string.Empty;
        }

        var t = StripStubNoise.Replace(raw.Trim(), " ");
        t = StripBracketChunkPrefix.Replace(t, string.Empty);

        return Regex.Replace(t.Trim(), @"\s{2,}", " ").Trim();
    }

    private static string BuildAutoRefreshMeta(string rawMeetingId)
    {
        if (string.IsNullOrWhiteSpace(rawMeetingId))
        {
            return string.Empty;
        }

        var path = "/swat/dashboard?meetingId=" + Uri.EscapeDataString(rawMeetingId);

        return $"<meta http-equiv=\"refresh\" content=\"35;url={path}\"/>";
    }

    private static string ListOrEmptyPlaceholder(IEnumerable<string?> items)
    {
        var list = items
            .Select(static i => DemoPolishedPlainText(i))
            .Where(static s => !string.IsNullOrWhiteSpace(s))
            .Select(static s => WebUtility.HtmlEncode(s!))
            .ToList();

        if (list.Count == 0)
        {
            return "<p class=\"subtle\">None noted yet.</p>";
        }

        return "<ul class=\"exec-list\">" +
               string.Concat(list.Select(static s => "<li>" + s + "</li>")) +
               "</ul>";
    }

    private const string DashboardCss =
        """
        :root {
          --bg: #fafbfc;
          --surface: #ffffff;
          --card-border: #e8eaed;
          --text: #1a1f26;
          --text-muted: #5f6b7a;
          --accent: #0d6efd;
        }

        * { box-sizing: border-box; }

        body {
          margin: 0;
          font-family: "Segoe UI", system-ui, -apple-system, Roboto, "Helvetica Neue", Arial, sans-serif;
          font-size: 17px;
          line-height: 1.55;
          color: var(--text);
          background: var(--bg);
        }

        header {
          background: var(--surface);
          border-bottom: 1px solid var(--card-border);
          padding: 1.25rem 2rem;
          display: flex;
          align-items: center;
          justify-content: space-between;
          flex-wrap: wrap;
          gap: 1rem;
        }

        .header-text h1 {
          margin: 0;
          font-size: 1.52rem;
          font-weight: 600;
          letter-spacing: -0.02em;
        }

        .header-text .tagline {
          margin: 0.35rem 0 0;
          font-size: 1rem;
          color: var(--text-muted);
          font-weight: 400;
        }

        main {
          max-width: 1080px;
          margin: 0 auto;
          padding: 2rem 1.5rem 3rem;
          display: flex;
          flex-direction: column;
          gap: 1.35rem;
        }

        .card {
          background: var(--surface);
          border: 1px solid var(--card-border);
          border-radius: 14px;
          padding: 1.5rem 1.65rem;
          box-shadow: 0 1px 2px rgba(0,0,0,.04);
        }

        .hero-meta {
          padding: 1.25rem 1.65rem;
        }

        .card-title {
          margin: 0 0 1rem;
          font-size: 1.25rem;
          font-weight: 600;
        }

        .status-row {
          font-size: 1.14rem;
          font-weight: 600;
        }

        .status-live,
        .status-ended {
          display: inline-flex;
          align-items: center;
          gap: 0.5rem;
        }

        .status-dot {
          width: 10px;
          height: 10px;
          border-radius: 999px;
          background: #22a06b;
          flex-shrink: 0;
        }

        .status-dot.ended {
          background: #9aa4b2;
        }

        .status-ended {
          color: var(--text-muted);
        }

        .last-updated {
          margin: 0.75rem 0 0;
          font-size: 1.02rem;
          color: var(--text-muted);
        }

        .last-updated strong {
          color: var(--text);
          font-weight: 600;
        }

        .prose {
          white-space: pre-wrap;
          font-size: 1.08rem;
          line-height: 1.65;
        }

        .subtle {
          color: var(--text-muted);
          font-size: 1.02rem;
          margin: 0;
        }

        .lead {
          font-size: 1.18rem;
          margin: 0 0 0.5rem;
          font-weight: 500;
        }

        .empty-state {
          text-align: center;
          padding: 2.5rem 1.75rem;
        }

        .kbd {
          font-family: ui-monospace, Consolas, monospace;
          font-size: 0.9em;
          background: #f0f3f7;
          padding: 0.14rem 0.45rem;
          border-radius: 6px;
          border: 1px solid var(--card-border);
        }

        .grid {
          display: grid;
          grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
          gap: 1.35rem;
        }

        .exec-list {
          margin: 0;
          padding-left: 1.35rem;
          font-size: 1.06rem;
        }

        .exec-list li {
          margin-bottom: 0.65rem;
        }

        .transcript-list {
          display: flex;
          flex-direction: column;
          gap: 1rem;
        }

        .transcript-row {
          padding-bottom: 0.9rem;
          border-bottom: 1px solid #edf0f3;
        }

        .transcript-row:last-child {
          border-bottom: none;
          padding-bottom: 0;
        }

        .transcript-time {
          display: inline-block;
          font-size: 0.82rem;
          font-weight: 600;
          color: var(--accent);
          margin-bottom: 0.35rem;
        }

        .transcript-text {
          margin: 0;
          font-size: 1.06rem;
        }

        .btn-ghost {
          border: 1px solid var(--card-border);
          color: var(--text);
          text-decoration: none;
          font-size: 0.95rem;
          font-weight: 600;
          padding: 0.45rem 0.95rem;
          border-radius: 10px;
          background: var(--surface);
          cursor: pointer;
          font-family: inherit;
        }

        .btn-ghost:hover {
          border-color: #cfd6dd;
          background: #f6f8fa;
        }
        """;

    private const string DashboardRefreshScript =
        """
        <script>
        (function() {
          var el = document.getElementById("manual-refresh");
          if (el) el.addEventListener("click", function() { window.location.reload(); });
        })();
        </script>
        """;

    /// <remarks><paramref name="autoRefreshMetaHtml"/> is injected in <c>&lt;head&gt;</c> when non-empty.</remarks>
    private static string HtmlShell(string innerHtml, string autoRefreshMetaHtml)
    {
        var meta = string.IsNullOrWhiteSpace(autoRefreshMetaHtml) ? string.Empty : autoRefreshMetaHtml + "\n";

        return $"""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1"/>
{meta}<title>SWAT Live Meeting Intelligence</title>
<style>
{DashboardCss}
</style>
</head>
<body>
<header>
  <div class="header-text">
    <h1>SWAT Live Meeting Intelligence</h1>
    <p class="tagline">Real-time meeting awareness for leadership</p>
  </div>
  <button type="button" class="btn-ghost" id="manual-refresh" title="Refresh now">Refresh</button>
</header>
<main>
{innerHtml}
</main>
{DashboardRefreshScript}
</body>
</html>
""";
    }
}
