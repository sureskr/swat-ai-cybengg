using System.Net.Http.Headers;
using Microsoft.Extensions.Options;
using Microsoft.Graph.Communications.Client.Authentication;
using Microsoft.Graph.Communications.Common.Telemetry;
using TeamsCallingBot.Authentication;
using TeamsCallingBot.Insights;
using TeamsCallingBot.LiveSummary;
using TeamsCallingBot.MeetingChat;
using TeamsCallingBot.MeetingCorrelation;
using TeamsCallingBot.Models;
using TeamsCallingBot.Services;
using TeamsCallingBot.Transcripts;

var builder = WebApplication.CreateBuilder(args);

builder.Services.Configure<AppSettings>(builder.Configuration);

builder.Services.PostConfigure<AppSettings>(options =>
{
    if (string.IsNullOrWhiteSpace(options.TenantId))
    {
        var graphTenant = builder.Configuration["Graph:TenantId"];
        if (!string.IsNullOrWhiteSpace(graphTenant))
        {
            options.TenantId = graphTenant;
        }
    }

    // Communications SDK + BotAuthenticationProvider use MicrosoftAppId / MicrosoftAppPassword (Azure Bot registration).
    // When root keys are omitted, reuse Graph REST application credentials so Calls/join aligns with transcript/chat Graph:ClientId.
    if (string.IsNullOrWhiteSpace(options.MicrosoftAppId))
    {
        var graphClientId = builder.Configuration["Graph:ClientId"];
        if (!string.IsNullOrWhiteSpace(graphClientId))
        {
            options.MicrosoftAppId = graphClientId.Trim();
        }
    }

    if (string.IsNullOrWhiteSpace(options.MicrosoftAppPassword))
    {
        var graphSecret = builder.Configuration["Graph:ClientSecret"];
        if (!string.IsNullOrWhiteSpace(graphSecret))
        {
            options.MicrosoftAppPassword = graphSecret.Trim();
        }
    }
});

builder.Services.Configure<SwatAssistantSettings>(builder.Configuration.GetSection("SwatAssistant"));
builder.Services.Configure<MlSettings>(builder.Configuration.GetSection("Ml"));

var graphBootstrap = builder.Configuration.GetSection("Graph").Get<GraphSettings>() ?? new GraphSettings();
var mlBootstrap = builder.Configuration.GetSection("Ml").Get<MlSettings>() ?? new MlSettings();
var swatBootstrap =
    builder.Configuration.GetSection("SwatAssistant").Get<SwatAssistantSettings>() ?? new SwatAssistantSettings();

var speechBootstrap =
    builder.Configuration.GetSection("Speech").Get<SpeechSettings>() ?? new SpeechSettings();

builder.Services.Configure<GraphSettings>(builder.Configuration.GetSection("Graph"));

builder.Services.Configure<SpeechSettings>(builder.Configuration.GetSection("Speech"));

var chatReadReady = graphBootstrap.EnableChatRead && graphBootstrap.HasClientCredentials;

var transcriptGraphHttpReady =
    graphBootstrap.HasClientCredentials && (graphBootstrap.EnableChatRead || graphBootstrap.EnableTranscriptRead);

if (transcriptGraphHttpReady)
{
    builder.Services.AddHttpClient(GraphHttpClientDefaults.TeamsGraphRest, client =>
    {
        client.BaseAddress = new Uri("https://graph.microsoft.com/v1.0/", UriKind.Absolute);

        client.Timeout = TimeSpan.FromSeconds(60);

        client.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
    });
}

if (graphBootstrap.HasClientCredentials)
{
    builder.Services.AddSingleton<GraphApplicationAccessTokenProvider>();
}

if (chatReadReady)
{
    builder.Services.AddSingleton<IMeetingChatReader, MeetingChatGraphReader>();
}
else
{
    builder.Services.AddSingleton<IMeetingChatReader, StubMeetingChatReader>();
}

builder.Services.AddSingleton<IPostMeetingTranscriptReader>(sp =>
{
    if (!sp.GetRequiredService<IOptions<GraphSettings>>().Value.HasClientCredentials)
    {
        return ActivatorUtilities.CreateInstance<UnavailablePostMeetingTranscriptReader>(sp);
    }

    return ActivatorUtilities.CreateInstance<TranscriptGraphReader>(sp);
});

if (mlBootstrap.Enabled && swatBootstrap.EnableMlInference)
{
    builder.Services.AddSingleton<MlInferenceService>();

    builder.Services.AddSingleton<IChunkMlSink>(sp => sp.GetRequiredService<MlInferenceService>());

    builder.Services.AddHostedService(sp => sp.GetRequiredService<MlInferenceService>());
}
else
{
    builder.Services.AddSingleton<IChunkMlSink, NoOpChunkMlSink>();
}

if (speechBootstrap.UseAzureForLiveStt)
{
    builder.Services.AddSingleton<ILiveSpeechToTextService, AzureSpeechToTextService>();
}
else
{
    builder.Services.AddSingleton<ILiveSpeechToTextService, StubLiveSpeechToTextService>();
}

builder.Services.AddSingleton<ILiveMeetingSummaryStore, InMemoryLiveMeetingSummaryStore>();

builder.Services.AddSingleton<ILiveCallMeetingRegistry, InMemoryLiveCallMeetingRegistry>();

builder.Services.AddSingleton<ILiveMeetingAudioChunkSubscriber, LiveMeetingAudioChunkSubscriber>();

builder.Services.AddSingleton<IGraphLogger>(_ => new GraphLogger("TeamsCallingBot"));

builder.Services.AddSingleton<IRequestAuthenticationProvider>(sp =>
{
    var app = sp.GetRequiredService<IOptions<AppSettings>>().Value;
    var log = sp.GetRequiredService<IGraphLogger>();

    return new BotAuthenticationProvider(
        "TeamsCallingBot",
        app.MicrosoftAppId ?? string.Empty,
        app.MicrosoftAppPassword ?? string.Empty,
        log,
        app.TenantId);
});

builder.Services.AddSingleton<ICallService, CallService>();

builder.Services.AddSingleton<IMeetingCorrelationStore, InMemoryMeetingCorrelationStore>();

builder.Services.AddSingleton<ICommunicationNotificationIngest, CommunicationNotificationIngest>();

builder.Services.AddSingleton<IMeetingInsightService, StubMeetingInsightService>();

builder.Services.AddControllers();

builder.Services.AddLogging();

var app = builder.Build();

{
    var capLog = app.Services.GetRequiredService<ILoggerFactory>().CreateLogger("SwatAudioCapturePaths");

    capLog.LogInformation(
        "Audio WAV capture paths (AppContext.BaseDirectory={BaseDir}): captureRoot={CaptureRoot}; chunks={ChunksRoot}",
        AppContext.BaseDirectory,
        AudioCaptureLayout.ResolveCaptureRoot(),
        AudioCaptureLayout.ResolveChunksRoot());
}

{
    var sttLog = app.Services.GetRequiredService<ILoggerFactory>().CreateLogger("SwatSpeech");

    if (speechBootstrap.WantsAzure && string.IsNullOrWhiteSpace(speechBootstrap.AzureKey) &&
        !string.IsNullOrWhiteSpace(speechBootstrap.AzureRegion))
    {
        sttLog.LogWarning("Azure STT configured: region only, no key");
    }

    if (speechBootstrap.WantsAzure && !string.IsNullOrWhiteSpace(speechBootstrap.AzureKey) &&
        string.IsNullOrWhiteSpace(speechBootstrap.AzureRegion))
    {
        sttLog.LogWarning(
            "Azure Speech-to-Text: subscription key configured but Speech:AzureRegion is empty; stub STT will be used.");
    }

    if (speechBootstrap.WantsAzure && !speechBootstrap.UseAzureForLiveStt)
    {
        sttLog.LogWarning(
            "Live Speech-to-Text: Speech:Provider is Azure but key/region incomplete; using stub implementation.");
    }
    else if (speechBootstrap.UseAzureForLiveStt)
    {
        var regionTrim = speechBootstrap.AzureRegion.Trim();
        sttLog.LogInformation(
            "Live Speech-to-Text: Azure SDK enabled (Speech:AzureRegion prefix {RegionPrefix}; language {Language}).",
            regionTrim.Length <= 8 ? regionTrim : regionTrim[..8] + "…",
            string.IsNullOrWhiteSpace(speechBootstrap.Language) ? "en-US" : speechBootstrap.Language.Trim());
    }
}

{
    var log = app.Services.GetRequiredService<ILoggerFactory>().CreateLogger("SwatTeamsGraph");

    if (!graphBootstrap.EnableChatRead)
    {
        log.LogInformation(
            "Teams chat Graph read disabled (Graph:EnableChatRead=false); IMeetingChatReader uses StubMeetingChatReader.");
    }
    else if (!graphBootstrap.HasClientCredentials)
    {
        log.LogWarning(
            "Graph EnableChatRead is true but credentials incomplete; StubMeetingChatReader will be used at runtime.");
    }

    var tlog = app.Services.GetRequiredService<ILoggerFactory>().CreateLogger("SwatTeamsTranscripts");

    if (!graphBootstrap.EnableTranscriptRead)
    {
        tlog.LogInformation("Graph:EnableTranscriptRead=false.");
    }
    else if (!graphBootstrap.HasClientCredentials)
    {
        tlog.LogWarning("Graph transcript enabled but TenantId/ClientId/ClientSecret incomplete.");
    }
    else if (transcriptGraphHttpReady)
    {
        tlog.LogInformation("Graph REST HttpClient configured for transcript/chat.");
    }
}

try
{
    app.Services.GetRequiredService<ICallService>().Initialize();
}
catch (Exception ex)
{
    app.Services.GetRequiredService<ILoggerFactory>()
        .CreateLogger("TeamsCallingBootstrap")
        .LogCritical(ex, "Unable to initialize Graph Communications client — join and ProcessNotification paths may fail until credentials and media prerequisites are corrected.");
}

{
    static string Prefix(string? applicationId)
    {
        if (string.IsNullOrWhiteSpace(applicationId))
        {
            return "(unset)";
        }

        var t = applicationId.Trim();

        return t.Length <= 8 ? t : t[..8];
    }

    var appSettings = app.Services.GetRequiredService<IOptions<AppSettings>>().Value;
    app.Services.GetRequiredService<ILoggerFactory>()
        .CreateLogger("SwatCommunicationsIdentity")
        .LogInformation(
            "Communications Calls SDK bot identity is Microsoft App Id prefix {AppIdPrefix} (MicrosoftAppId root key, else Graph:ClientId via binding).",
            Prefix(appSettings.MicrosoftAppId));
}

app.UseRouting();

app.MapControllers();

await app.RunAsync().ConfigureAwait(false);
