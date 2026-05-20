using System.Text;

namespace TeamsCallingBot.Services;

/// <summary>Minimal mono PCM16 WAV writer (16 kHz) for chunked / debug capture.</summary>
internal sealed class CallWavWriter : IDisposable
{
    private const int WaveHeaderReservation = 44;
    private readonly FileStream _stream;
    private readonly BinaryWriter _writer;
    private long _dataBytes;

    internal CallWavWriter(string destinationPath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);

        var dir = Path.GetDirectoryName(destinationPath);
        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        _stream = new FileStream(destinationPath, FileMode.Create, FileAccess.ReadWrite, FileShare.Read);
        _writer = new BinaryWriter(_stream);
        _stream.Position = WaveHeaderReservation;
    }

    public void WritePcm(ReadOnlySpan<byte> pcmLittleEndianMono16Bit)
    {
        _stream.Write(pcmLittleEndianMono16Bit);

        _dataBytes += pcmLittleEndianMono16Bit.Length;
    }

    public void Dispose()
    {
        try
        {
            RewriteHeader(sampleRateHz: 16000, channels: 1);

            _writer.Flush();
        }
        catch
        {
            //
        }

        _writer.Dispose();
        _stream.Dispose();
        GC.SuppressFinalize(this);
    }

    private void RewriteHeader(int sampleRateHz, int channels)
    {
        var byteRate = sampleRateHz * channels * (16 / 8);

        var blockAlign = (short)(channels * (16 / 8));

        _stream.Position = 0;

        _writer.Write("RIFF"u8.ToArray());

        _writer.Write((uint)(WaveHeaderReservation - 8 + _dataBytes));

        _writer.Write("WAVE"u8.ToArray());

        _writer.Write("fmt "u8.ToArray());

        _writer.Write(16); // pcm fmt chunk length

        _writer.Write((short)1); // PCM

        _writer.Write((short)channels);

        _writer.Write(sampleRateHz);

        _writer.Write(byteRate);

        _writer.Write(blockAlign);

        _writer.Write((short)16); // bits per sample

        _writer.Write("data"u8.ToArray());

        _writer.Write((uint)_dataBytes);

        _stream.Flush();
    }

    internal void Close() => Dispose();
}
