using System.Buffers.Binary;
using System.Text;
using YMM4McpPlugin;

static void Check(bool condition, string message)
{
    if (!condition) throw new Exception(message);
}

var chunks = new OrderedAudioChunks();
var reusedBuffer = new byte[] { 1, 2, 9 };
chunks.Add(reusedBuffer, 2);
reusedBuffer[0] = 8;
chunks.Add(new byte[] { 3, 4 }, 2);
Check(chunks.ToArray().SequenceEqual(new byte[] { 1, 2, 3, 4 }),
    "WASAPI chunks must preserve callback order and copy reusable buffers");

static byte[] Wave(short[] samples, int channels = 2, int rate = 8000)
{
    byte[] data = new byte[samples.Length * 2];
    for (int i = 0; i < samples.Length; i++)
        BinaryPrimitives.WriteInt16LittleEndian(data.AsSpan(i * 2, 2), samples[i]);
    var bytes = new byte[44 + data.Length];
    Encoding.ASCII.GetBytes("RIFF").CopyTo(bytes, 0);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(4, 4), (uint)(bytes.Length - 8));
    Encoding.ASCII.GetBytes("WAVEfmt ").CopyTo(bytes, 8);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(16, 4), 16);
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(20, 2), 1);
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(22, 2), (ushort)channels);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(24, 4), (uint)rate);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(28, 4), (uint)(rate * channels * 2));
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(32, 2), (ushort)(channels * 2));
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(34, 2), 16);
    Encoding.ASCII.GetBytes("data").CopyTo(bytes, 36);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(40, 4), (uint)data.Length);
    data.CopyTo(bytes, 44);
    return bytes;
}

static byte[] FloatWave(float[] samples, bool extensible = false, int channels = 2, int rate = 8000)
{
    int fmtSize = extensible ? 40 : 16;
    int offset = 20 + fmtSize;
    byte[] bytes = new byte[offset + 8 + samples.Length * 4];
    Encoding.ASCII.GetBytes("RIFF").CopyTo(bytes, 0);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(4, 4), (uint)(bytes.Length - 8));
    Encoding.ASCII.GetBytes("WAVEfmt ").CopyTo(bytes, 8);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(16, 4), (uint)fmtSize);
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(20, 2), (ushort)(extensible ? 0xfffe : 3));
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(22, 2), (ushort)channels);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(24, 4), (uint)rate);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(28, 4), (uint)(rate * channels * 4));
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(32, 2), (ushort)(channels * 4));
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(34, 2), 32);
    if (extensible)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(36, 2), 22);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(38, 2), 32);
        new Guid("00000003-0000-0010-8000-00aa00389b71").TryWriteBytes(bytes.AsSpan(44, 16));
    }
    Encoding.ASCII.GetBytes("data").CopyTo(bytes, offset);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(offset + 4, 4), (uint)(samples.Length * 4));
    for (int i = 0; i < samples.Length; i++)
        BinaryPrimitives.WriteInt32LittleEndian(bytes.AsSpan(offset + 8 + i * 4, 4), BitConverter.SingleToInt32Bits(samples[i]));
    return bytes;
}

static byte[] PcmWave(int[] samples, int bits, bool extensible = false, int rate = 8000)
{
    int sampleBytes = bits / 8, fmtSize = extensible ? 40 : 16, offset = 20 + fmtSize;
    var bytes = new byte[offset + 8 + samples.Length * sampleBytes];
    Encoding.ASCII.GetBytes("RIFF").CopyTo(bytes, 0);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(4, 4), (uint)(bytes.Length - 8));
    Encoding.ASCII.GetBytes("WAVEfmt ").CopyTo(bytes, 8);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(16, 4), (uint)fmtSize);
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(20, 2), (ushort)(extensible ? 0xfffe : 1));
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(22, 2), 1);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(24, 4), (uint)rate);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(28, 4), (uint)(rate * sampleBytes));
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(32, 2), (ushort)sampleBytes);
    BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(34, 2), (ushort)bits);
    if (extensible)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(36, 2), 22);
        BinaryPrimitives.WriteUInt16LittleEndian(bytes.AsSpan(38, 2), (ushort)bits);
        new Guid("00000001-0000-0010-8000-00aa00389b71").TryWriteBytes(bytes.AsSpan(44, 16));
    }
    Encoding.ASCII.GetBytes("data").CopyTo(bytes, offset);
    BinaryPrimitives.WriteUInt32LittleEndian(bytes.AsSpan(offset + 4, 4), (uint)(samples.Length * sampleBytes));
    for (int i = 0; i < samples.Length; i++)
        for (int b = 0; b < sampleBytes; b++)
            bytes[offset + 8 + i * sampleBytes + b] = (byte)(samples[i] >> (b * 8));
    return bytes;
}

string path = Path.GetTempFileName();
try
{
    var samples = new short[8000 * 3 * 2];
    for (int frame = 8000 * 2; frame < 8000 * 3; frame++) samples[frame * 2] = 32767;
    File.WriteAllBytes(path, Wave(samples));
    var qa = WavAudioInspector.Inspect(path, 1.5);
    Check(qa.Success && !qa.Passed && qa.DurationSeconds == 3, "valid PCM detection failed");
    Check(qa.Issues.Any(i => i.Code == "LONG_SILENCE" && i.EndSeconds == 2), "silence missing");
    Check(qa.Issues.Any(i => i.Code == "AUDIO_CLIPPING"), "clipping missing");
    Check(qa.Issues.Any(i => i.Code == "CHANNEL_IMBALANCE"), "channel imbalance missing");

    var clean = new short[8000 * 2];
    for (int frame = 0; frame < 8000; frame++)
    {
        clean[frame * 2] = 2000;
        clean[frame * 2 + 1] = 2000;
    }
    File.WriteAllBytes(path, Wave(clean));
    Check(WavAudioInspector.Inspect(path).Passed, "clean stereo should pass");
    File.WriteAllBytes(path, Wave(new short[8000 * 2]));
    var shortSilence = WavAudioInspector.Inspect(path, 2);
    Check(shortSilence.Success && !shortSilence.Passed &&
        shortSilence.Issues.Any(i => i.Code == "AUDIO_SILENT"),
        "a fully silent clip shorter than min_silence_seconds must fail");
    Check(WavAudioInspector.GetContainerError(path) == null,
        "silent PCM is structurally valid even when it fails sound QA");
    var multichannel = Wave([0, 0, 0], channels: 3);
    File.WriteAllBytes(path, multichannel);
    Check(WavAudioInspector.GetContainerError(path) == null,
        "container verification must accept complete PCM with more than two channels");
    var noAudio = Wave([0, 0]);
    Encoding.ASCII.GetBytes("JUNK").CopyTo(noAudio, 36);
    File.WriteAllBytes(path, noAudio);
    Check(WavAudioInspector.GetContainerError(path) != null,
        "a RIFF/WAVE header and fmt chunk cannot certify missing audio");
    var truncatedFrames = Wave([0, 0]);
    BinaryPrimitives.WriteUInt32LittleEndian(truncatedFrames.AsSpan(40, 4), 3);
    File.WriteAllBytes(path, truncatedFrames);
    Check(WavAudioInspector.GetContainerError(path) != null,
        "a WAV data chunk ending in a partial PCM frame must be rejected");
    File.WriteAllBytes(path, Wave([0, 0])[..^1]);
    Check(WavAudioInspector.GetContainerError(path) != null,
        "a WAV with fewer bytes than its RIFF size must be rejected");
    var inverted = new short[8000 * 2];
    for (int frame = 0; frame < 8000; frame++)
    {
        inverted[frame * 2] = (short)(frame % 2 == 0 ? 8000 : -8000);
        inverted[frame * 2 + 1] = (short)-inverted[frame * 2];
    }
    File.WriteAllBytes(path, Wave(inverted));
    var phaseQa = WavAudioInspector.Inspect(path);
    Check(phaseQa.Passed && phaseQa.Issues.Any(i => i.Code == "CHANNEL_PHASE_INVERSION"),
        "opposite-phase stereo should be flagged as a warning");
    Array.Fill(inverted, (short)12000);
    File.WriteAllBytes(path, Wave(inverted));
    Check(WavAudioInspector.Inspect(path).Issues.Any(i => i.Code == "DC_OFFSET"),
        "large DC offset should be flagged");
    File.WriteAllBytes(path, Wave(clean)[..20]);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID", "truncated WAV accepted");
    var unsupported = Wave(clean);
    BinaryPrimitives.WriteUInt16LittleEndian(unsupported.AsSpan(20, 2), 3);
    File.WriteAllBytes(path, unsupported);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FORMAT_UNSUPPORTED", "mismatched float format accepted");

    // RIFF fmt metadata must be self-consistent; otherwise audio QA could accept corrupt input.
    var invalidByteRate = Wave(clean);
    BinaryPrimitives.WriteUInt32LittleEndian(invalidByteRate.AsSpan(28, 4), 1);
    File.WriteAllBytes(path, invalidByteRate);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID",
        "inconsistent WAV byte rate accepted");
    var invalidSampleRate = Wave(clean);
    BinaryPrimitives.WriteUInt32LittleEndian(invalidSampleRate.AsSpan(24, 4), 16000);
    File.WriteAllBytes(path, invalidSampleRate);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID",
        "sample rate changed without matching byte rate accepted");
    var originalWave = Wave(clean);
    var fmtChunk = originalWave.AsSpan(12, 24).ToArray();
    var duplicateFmt = new byte[originalWave.Length + fmtChunk.Length];
    originalWave.CopyTo(duplicateFmt, 0);
    fmtChunk.CopyTo(duplicateFmt, originalWave.Length);
    BinaryPrimitives.WriteUInt32LittleEndian(duplicateFmt.AsSpan(4, 4), (uint)(duplicateFmt.Length - 8));
    File.WriteAllBytes(path, duplicateFmt);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID",
        "duplicate fmt chunk accepted");

    // A 17-byte fmt chunk has an incomplete cbSize field. An 18-byte
    // WAVEFORMATEX header may not claim nonexistent extension bytes.
    var basePcm = Wave(clean);
    var extendedPcm = new byte[basePcm.Length + 2];
    Array.Copy(basePcm, 0, extendedPcm, 0, 36);
    Array.Copy(basePcm, 36, extendedPcm, 38, basePcm.Length - 36);
    BinaryPrimitives.WriteUInt32LittleEndian(extendedPcm.AsSpan(4, 4),
        (uint)(extendedPcm.Length - 8));
    BinaryPrimitives.WriteUInt32LittleEndian(extendedPcm.AsSpan(16, 4), 17);
    File.WriteAllBytes(path, extendedPcm);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID",
        "incomplete WAVEFORMATEX cbSize accepted");
    BinaryPrimitives.WriteUInt32LittleEndian(extendedPcm.AsSpan(16, 4), 18);
    BinaryPrimitives.WriteUInt16LittleEndian(extendedPcm.AsSpan(36, 2), 1);
    File.WriteAllBytes(path, extendedPcm);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID",
        "WAVEFORMATEX extension length beyond fmt accepted");
    BinaryPrimitives.WriteUInt16LittleEndian(extendedPcm.AsSpan(36, 2), 0);
    File.WriteAllBytes(path, extendedPcm);
    Check(WavAudioInspector.Inspect(path).Passed,
        "valid WAVEFORMATEX cbSize=0 must remain supported");

    // A second data chunk cannot be silently excluded from the QA duration.
    var duplicateData = new byte[basePcm.Length + 10];
    basePcm.CopyTo(duplicateData, 0);
    Encoding.ASCII.GetBytes("data").CopyTo(duplicateData, basePcm.Length);
    BinaryPrimitives.WriteUInt32LittleEndian(duplicateData.AsSpan(basePcm.Length + 4, 4), 2);
    BinaryPrimitives.WriteInt16LittleEndian(duplicateData.AsSpan(basePcm.Length + 8, 2), 1000);
    BinaryPrimitives.WriteUInt32LittleEndian(duplicateData.AsSpan(4, 4),
        (uint)(duplicateData.Length - 8));
    File.WriteAllBytes(path, duplicateData);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID",
        "duplicate data chunk was silently ignored");


    // Extensible fmt cbSize must describe bytes actually present in the fmt chunk.
    var invalidExtensibleLength = PcmWave(new[] { 1, 2, 3, 4 }, 24, extensible: true);
    BinaryPrimitives.WriteUInt16LittleEndian(invalidExtensibleLength.AsSpan(36, 2), 23);
    File.WriteAllBytes(path, invalidExtensibleLength);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID",
        "extensible fmt claiming missing extension bytes accepted");

    // RIFF payload must not silently ignore 1..7 trailing bytes of a chunk header.
    var partialHeader = Wave(clean);
    Array.Resize(ref partialHeader, partialHeader.Length + 3);
    BinaryPrimitives.WriteUInt32LittleEndian(partialHeader.AsSpan(4, 4), (uint)(partialHeader.Length - 8));
    File.WriteAllBytes(path, partialHeader);
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID",
        "truncated trailing RIFF chunk header accepted");

    foreach (int bits in new[] { 24, 32 })
        foreach (bool extensible in new[] { false, true })
        {
            int halfScale = bits == 24 ? 4194304 : 1073741824;
            var pcmSamples = Enumerable.Range(0, 8000).Select(i => i % 2 == 0 ? halfScale : -halfScale).ToArray();
            File.WriteAllBytes(path, PcmWave(pcmSamples, bits, extensible));
            var pcmQa = WavAudioInspector.Inspect(path);
            Check(pcmQa.Passed && pcmQa.Peak == 0.5 && pcmQa.Rms == 0.5,
                $"PCM {bits}-bit extensible={extensible} QA failed");
        }
    var floatSamples = new float[8000 * 2];
    Array.Fill(floatSamples, 0.25f);
    foreach (bool extensible in new[] { false, true })
    {
        File.WriteAllBytes(path, FloatWave(floatSamples, extensible));
        var floatQa = WavAudioInspector.Inspect(path);
        Check(floatQa.Passed && floatQa.Peak == 0.25 && floatQa.Rms == 0.25,
            "IEEE float mono/stereo QA failed");
    }
    floatSamples[0] = float.NaN;
    File.WriteAllBytes(path, FloatWave(floatSamples));
    Check(WavAudioInspector.Inspect(path).ErrorCode == "AUDIO_FILE_INVALID", "NaN float accepted");
}
finally { File.Delete(path); }

Console.WriteLine("WAV audio QA tests passed");
