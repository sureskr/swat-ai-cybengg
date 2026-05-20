namespace TeamsCallingBot.Services;

/// <summary>Receives WAV chunk artifacts from meeting capture pipeline.</summary>
public interface IChunkMlSink
{
    void OnChunkWavWritten(string pathToChunkWav, int chunkOneBasedIndex);
}
