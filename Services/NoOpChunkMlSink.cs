namespace TeamsCallingBot.Services;

/// <summary>Used when ML is disabled (<c>Ml.Enabled=false</c> or <c>SwatAssistant:EnableMlInference=false</c>).</summary>
public sealed class NoOpChunkMlSink : IChunkMlSink
{
    public void OnChunkWavWritten(string pathToChunkWav, int chunkOneBasedIndex)
    {
    }
}
