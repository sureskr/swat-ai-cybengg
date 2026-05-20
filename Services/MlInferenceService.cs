using Microsoft.Extensions.Hosting;

namespace TeamsCallingBot.Services;

/// <summary>Placeholder ingestion path when ML.Enabled + SwatAssistant:EnableMlInference are true.</summary>
public sealed class MlInferenceService : IHostedService, IChunkMlSink
{
    private readonly ILogger<MlInferenceService> _logger;

    public MlInferenceService(ILogger<MlInferenceService> logger) => _logger = logger;

    public Task StartAsync(CancellationToken cancellationToken)
    {
        _logger.LogInformation("MlInferenceService started (minimal SWAT scaffold; enqueue from capture not wired beyond interface).");

        return Task.CompletedTask;
    }

    public Task StopAsync(CancellationToken cancellationToken) => Task.CompletedTask;

    /// <inheritdoc />
    public void OnChunkWavWritten(string pathToChunkWav, int chunkOneBasedIndex) =>
        _logger.LogTrace("MlInferenceService skipped chunk ingest (scaffold): {Path}", pathToChunkWav);
}
