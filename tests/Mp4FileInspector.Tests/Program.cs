using System.Buffers.Binary;
using System.Text;
using YMM4McpPlugin;

static byte[] Box(string type, params byte[][] parts)
{
    int length = 8 + parts.Sum(p => p.Length);
    var result = new byte[length];
    BinaryPrimitives.WriteUInt32BigEndian(result.AsSpan(0, 4), (uint)length);
    Encoding.ASCII.GetBytes(type).CopyTo(result, 4);
    int offset = 8;
    foreach (var part in parts) { part.CopyTo(result, offset); offset += part.Length; }
    return result;
}

static void U32(byte[] data, int offset, uint value)
    => BinaryPrimitives.WriteUInt32BigEndian(data.AsSpan(offset, 4), value);

static void Check(bool condition, string message)
{
    if (!condition) throw new Exception(message);
}

var ftyp = Box("ftyp", Encoding.ASCII.GetBytes("isom"), new byte[4]); // major_brand + minor_version
var mvhd = new byte[20];
U32(mvhd, 12, 1000); U32(mvhd, 16, 2000);
var tkhd = new byte[84];
U32(tkhd, 76, 1920u << 16); U32(tkhd, 80, 1080u << 16);
static byte[] Handler(string type)
{
    var hdlr = new byte[12];
    Encoding.ASCII.GetBytes(type).CopyTo(hdlr, 8);
    return Box("mdia", Box("hdlr", hdlr));
}
var mdhd = new byte[20];
U32(mdhd, 12, 30000);
var stts = new byte[16];
U32(stts, 4, 1); U32(stts, 8, 60); U32(stts, 12, 1000);
var timedMedia = Box("mdia", Box("hdlr", new byte[] { 0, 0, 0, 0, 0, 0, 0, 0, (byte)'v', (byte)'i', (byte)'d', (byte)'e' }),
    Box("mdhd", mdhd), Box("minf", Box("stbl", Box("stts", stts))));
var video = Box("trak", Box("tkhd", tkhd), timedMedia);
var sample = new byte[28];
BinaryPrimitives.WriteUInt16BigEndian(sample.AsSpan(16, 2), 2);
U32(sample, 24, 48000u << 16);
var stsd = new byte[8];
U32(stsd, 4, 1);
var audio = Box("trak", Box("mdia", Box("hdlr", new byte[] {
    0, 0, 0, 0, 0, 0, 0, 0, (byte)'s', (byte)'o', (byte)'u', (byte)'n' }),
    Box("minf", Box("stbl", Box("stsd", stsd, Box("mp4a", sample))))));
var moov = Box("moov", Box("mvhd", mvhd), video, audio);
var mdat = Box("mdat", new byte[] { 1, 2, 3, 4 });
var path = Path.GetTempFileName();
try
{
    void Write(params byte[][] parts) => File.WriteAllBytes(path, parts.SelectMany(p => p).ToArray());
    Write(ftyp, mdat, moov); // moov at end is common for non-fast-start files.
    var valid = Mp4FileInspector.Inspect(path);
    Check(valid.Verified && valid.HasAudio && valid.Brand == "isom", "valid MP4 rejected");
    Check(valid.DurationSeconds == 2 && valid.Width == 1920 && valid.Height == 1080, "metadata mismatch");
    Check(valid.AverageFps == 30, "stts average FPS mismatch");
    Check(valid.AudioSampleRate == 48000 && valid.AudioChannels == 2, "mp4a audio metadata mismatch");

    Write(Box("ftyp", Encoding.ASCII.GetBytes("isom")), mdat, moov);
    Check(!Mp4FileInspector.Inspect(path).Verified, "ftyp without minor_version accepted");
    Write(Box("ftyp", Encoding.ASCII.GetBytes("isom"), new byte[5]), mdat, moov);
    Check(!Mp4FileInspector.Inspect(path).Verified, "ftyp with incomplete compatible brand accepted");

    Write(ftyp, mdat, Box("moov", Box("mvhd", mvhd), video, Box("trak", Handler("soun"))));
    var unknownAudio = Mp4FileInspector.Inspect(path);
    Check(unknownAudio.Verified && unknownAudio.HasAudio && unknownAudio.AudioSampleRate is null,
        "missing sample description should not invent audio metadata");

    var badStts = (byte[])stts.Clone();
    U32(badStts, 4, 2);
    var badVideo = Box("trak", Box("tkhd", tkhd), Box("mdia", Box("hdlr", new byte[] {
        0, 0, 0, 0, 0, 0, 0, 0, (byte)'v', (byte)'i', (byte)'d', (byte)'e' }),
        Box("mdhd", mdhd), Box("minf", Box("stbl", Box("stts", badStts)))));
    Write(ftyp, Box("moov", Box("mvhd", mvhd), badVideo), mdat);
    var unknownFps = Mp4FileInspector.Inspect(path);
    Check(unknownFps.Verified && unknownFps.AverageFps is null, "bad stts should leave FPS unknown");

    Write(ftyp, mdat, ftyp, moov);
    Check(!Mp4FileInspector.Inspect(path).Verified, "duplicate ftyp accepted");
    Write(ftyp, mdat, moov, moov);
    Check(!Mp4FileInspector.Inspect(path).Verified, "duplicate moov accepted");
    Write(Box("ftyp", new byte[] { 0, (byte)'s', (byte)'o', (byte)'m' }, new byte[4]), mdat, moov);
    Check(!Mp4FileInspector.Inspect(path).Verified, "non-printable major brand accepted");
    Write(Box("ftyp", Encoding.ASCII.GetBytes("    "), new byte[4]), mdat, moov);
    Check(!Mp4FileInspector.Inspect(path).Verified, "blank major brand accepted");

    Write(ftyp, mdat);
    Check(!Mp4FileInspector.Inspect(path).Verified, "missing moov accepted");
    Write(ftyp, moov);
    Check(!Mp4FileInspector.Inspect(path).Verified, "missing mdat accepted");
    Write(ftyp, Box("moov", Box("mvhd", mvhd), audio), mdat);
    Check(!Mp4FileInspector.Inspect(path).Verified, "audio-only MP4 accepted");
    Write(ftyp, moov, mdat[..^1]);
    Check(!Mp4FileInspector.Inspect(path).Verified, "truncated box accepted");
    Write(ftyp, moov, mdat);
    File.WriteAllBytes(path, File.ReadAllBytes(path).AsSpan(0, 11).ToArray());
    Check(!Mp4FileInspector.Inspect(path).Verified, "truncated ftyp accepted");

    // Compatible brands are part of the verified container identity.
    Write(Box("ftyp", Encoding.ASCII.GetBytes("isom"), new byte[4], new byte[4]), mdat, moov);
    Check(!Mp4FileInspector.Inspect(path).Verified, "non-printable compatible brand accepted");
    Write(Box("ftyp", Encoding.ASCII.GetBytes("isom"), new byte[4],
        Encoding.ASCII.GetBytes("    ")), mdat, moov);
    Check(!Mp4FileInspector.Inspect(path).Verified, "blank compatible brand accepted");
    Write(Box("ftyp", Encoding.ASCII.GetBytes("isom"), new byte[4],
        Encoding.ASCII.GetBytes("iso2")), mdat, moov);
    Check(Mp4FileInspector.Inspect(path).Verified, "valid compatible brand rejected");

    // Conflicting duplicate movie and track metadata must not be resolved by
    // silently choosing the first or last box.
    Write(ftyp, mdat, Box("moov", Box("mvhd", mvhd), Box("mvhd", mvhd), video));
    Check(!Mp4FileInspector.Inspect(path).Verified, "duplicate mvhd accepted");
    Write(ftyp, mdat, Box("moov", Box("mvhd", mvhd),
        Box("trak", Box("tkhd", tkhd), Box("tkhd", tkhd), timedMedia)));
    Check(!Mp4FileInspector.Inspect(path).Verified, "duplicate tkhd accepted");
    var videoHandler = new byte[12];
    Encoding.ASCII.GetBytes("vide").CopyTo(videoHandler, 8);
    Write(ftyp, mdat, Box("moov", Box("mvhd", mvhd),
        Box("trak", Box("tkhd", tkhd),
            Box("mdia", Box("hdlr", videoHandler), Box("hdlr", videoHandler)))));
    Check(!Mp4FileInspector.Inspect(path).Verified, "duplicate hdlr accepted");
    Write(ftyp, mdat, Box("moov", Box("mvhd", mvhd),
        Box("trak", Box("tkhd", tkhd),
            Box("mdia", Box("hdlr", videoHandler), Box("mdhd", mdhd),
                Box("mdhd", mdhd)))));
    Check(!Mp4FileInspector.Inspect(path).Verified, "duplicate mdhd accepted");
    Write(ftyp, mdat, Box("moov", Box("mvhd", mvhd),
        Box("trak", Box("tkhd", tkhd),
            Box("mdia", Box("hdlr", videoHandler), Box("minf"),
                Box("minf")))));
    Check(!Mp4FileInspector.Inspect(path).Verified, "duplicate minf accepted");

    bool Matches(string format, params byte[][] parts)
    {
        Write(parts);
        return ExportContainerInspector.Matches(path, format);
    }

    foreach (var format in new[] { "avi", "mov", "mkv", "webm" })
        Check(!Matches(format, new byte[128]), $"{format} accepted arbitrary bytes as an export");

    static byte[] RiffChunk(string type, params byte[][] parts)
    {
        int size = parts.Sum(part => part.Length);
        var chunk = new byte[8 + size + (size & 1)];
        Encoding.ASCII.GetBytes(type).CopyTo(chunk, 0);
        BinaryPrimitives.WriteInt32LittleEndian(chunk.AsSpan(4), size);
        int offset = 8;
        foreach (var part in parts)
        {
            part.CopyTo(chunk, offset);
            offset += part.Length;
        }
        return chunk;
    }

    var aviHeader = RiffChunk("LIST", "hdrl"u8.ToArray(), RiffChunk("avih", new byte[56]));
    var aviMedia = RiffChunk("LIST", "movi"u8.ToArray(), RiffChunk("00dc", new byte[3]));
    var avi = RiffChunk("RIFF", "AVI "u8.ToArray(), aviHeader, aviMedia);
    Check(Matches("avi", avi), "AVI with a padded media chunk was rejected");
    Check(!Matches("avi", avi[..^1]), "truncated AVI RIFF accepted");
    Check(!Matches("avi", RiffChunk("RIFF", "WAVE"u8.ToArray(), aviHeader, aviMedia)), "WAV accepted as AVI");
    Check(!Matches("avi", RiffChunk("RIFF", "AVI "u8.ToArray(), aviHeader)), "AVI without movi accepted");
    var aviExtension = RiffChunk("RIFF", "AVIX"u8.ToArray(), aviMedia);
    Check(Matches("avi", avi, aviExtension), "AVI with a complete OpenDML extension was rejected");
    Check(!Matches("avi", avi, aviExtension[..^1]), "AVI with a truncated OpenDML extension was accepted");
    Check(!Matches("avi", avi, aviExtension[..8]), "AVI with a partial AVIX header was accepted");
    Check(!Matches("avi", avi, RiffChunk("RIFF", "AVIX"u8.ToArray(), aviHeader)),
        "AVI with an extension missing movi was accepted");
    Check(!Matches("avi", avi, avi), "a second initial AVI segment was accepted");

    var qt = Box("ftyp", "qt  "u8.ToArray(), new byte[4]);
    Check(Matches("mov", qt, mdat, moov), "QuickTime file with trailing movie metadata was rejected");
    Check(Matches("mov", mdat, moov), "legacy QuickTime file without ftyp was rejected");
    Check(!Matches("mov", ftyp, mdat, moov), "MP4 without a QuickTime brand accepted as MOV");
    Check(!Matches("mov", qt, moov), "QuickTime without mdat accepted");
    Check(!Matches("mov", qt, moov, mdat[..^1]), "truncated QuickTime atom accepted");

    static byte[] EbmlHeader(params byte[][] children) =>
        [0x1A, 0x45, 0xDF, 0xA3, (byte)(0x80 | children.Sum(child => child.Length)), ..children.SelectMany(child => child)];

    byte[] matroska = [0x42, 0x82, 0x88, .. "matroska"u8];
    byte[] webm = [0x42, 0x82, 0x84, .. "webm"u8];
    static byte[] EbmlSegment(bool unknownSize, params byte[][] children) =>
        [0x18, 0x53, 0x80, 0x67, unknownSize ? (byte)0xFF : (byte)(0x80 | children.Sum(child => child.Length)),
            ..children.SelectMany(child => child)];

    static byte[] Tracks(params byte[][] entries) =>
        [0x16, 0x54, 0xAE, 0x6B, (byte)(0x80 | entries.Sum(entry => entry.Length)),
            ..entries.SelectMany(entry => entry)];

    byte[] entry = [0xAE, 0x83, 0xD7, 0x81, 0x01];
    byte[] tracks = Tracks(entry);
    byte[] cluster = [0x1F, 0x43, 0xB6, 0x75, 0x8A, 0xE7, 0x81, 0x00, 0xA3, 0x85, 0x81, 0x00, 0x00, 0x80, 0x01];
    byte[] clusterWithoutBlocks = [0x1F, 0x43, 0xB6, 0x75, 0x83, 0xE7, 0x81, 0x00];
    byte[] streamingCluster = [.. cluster];
    streamingCluster[4] = 0xFF;
    byte[] segment = EbmlSegment(false, tracks, cluster);
    byte[] streamingSegment = EbmlSegment(true, tracks, streamingCluster);
    Check(Matches("MKV", EbmlHeader(matroska), segment), "valid Matroska container rejected");
    Check(Matches("webm", EbmlHeader(webm), streamingSegment), "streaming WebM container rejected");
    Check(!Matches("webm", EbmlHeader(matroska), segment), "Matroska DocType accepted as WebM");
    Check(!Matches("mkv", EbmlHeader(matroska), segment[..^1]), "truncated Matroska Segment accepted");
    Check(!Matches("webm", EbmlHeader(webm)), "WebM without a Segment accepted");
    Check(!Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, tracks, clusterWithoutBlocks)),
        "a Matroska file with no media blocks was accepted");
    Check(!Matches("webm", EbmlHeader(webm), EbmlSegment(true, tracks)),
        "a streaming WebM file with track metadata but no Cluster was accepted");
    Check(!Matches("webm", EbmlHeader(webm), EbmlSegment(true, tracks, streamingCluster[..^1])),
        "a media block truncated in an unknown-size Cluster was accepted");
    Check(!Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, cluster)),
        "a Matroska file with media blocks but no Tracks was accepted");
    byte[] groupedCluster = [0x1F, 0x43, 0xB6, 0x75, 0x89, 0xA0, 0x87, 0xA1, 0x85, 0x81, 0x00, 0x00, 0x00, 0x01];
    byte[] groupWithoutBlock = [.. groupedCluster];
    groupWithoutBlock[7] = 0x9B; // BlockDuration, not a Block.
    Check(Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, tracks, groupedCluster)),
        "a Matroska Cluster containing a BlockGroup was rejected");
    Check(!Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, tracks, groupWithoutBlock)),
        "a Matroska BlockGroup containing metadata but no Block was accepted");
    byte[] orphanBlock = [.. cluster];
    orphanBlock[10] = 0x82; // The Segment declares track 1 only.
    Check(!Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, tracks, cluster, orphanBlock)),
        "a Matroska file with a block pointing to an undeclared track was accepted");
    byte[] zeroTrackBlock = [.. cluster];
    zeroTrackBlock[10] = 0x80;
    Check(!Matches("webm", EbmlHeader(webm), EbmlSegment(true, tracks, zeroTrackBlock)),
        "a WebM block with track number zero was accepted");
    Check(!Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, Tracks([0xAE, 0x80]), cluster)),
        "a TrackEntry without TrackNumber was accepted");
    Check(!Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, Tracks(entry, entry), cluster)),
        "duplicate Matroska track numbers were accepted");
    byte[] orphanGroupedBlock = [.. groupedCluster];
    orphanGroupedBlock[9] = 0x82;
    Check(!Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, tracks, orphanGroupedBlock)),
        "a BlockGroup pointing to an undeclared track was accepted");

    byte[] wideTrack = Tracks([0xAE, 0x83, 0xD7, 0x81, 0x81]);
    byte[] wideBlock = [0x1F, 0x43, 0xB6, 0x75, 0x88, 0xA3, 0x86, 0x40, 0x81, 0x00, 0x00, 0x80, 0x01];
    Check(Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, wideBlock, wideTrack)),
        "a two-byte track reference with Tracks after the Cluster was rejected");
    wideBlock[4] = 0x87;
    wideBlock[6] = 0x85;
    Check(!Matches("mkv", EbmlHeader(matroska), EbmlSegment(false, wideTrack, wideBlock[..^1])),
        "a block containing only the track reference, timestamp, and flags was accepted");

    byte[] cues = [0x1C, 0x53, 0xBB, 0x6B, 0x80];
    Check(Matches("webm", EbmlHeader(webm), EbmlSegment(true, tracks, streamingCluster, cues)),
        "a top-level element after an unknown-size Cluster was rejected");
    Check(!Matches("webm", EbmlHeader(webm, webm), segment), "duplicate EBML DocType accepted");
    byte[] voidWithDocType = [0xEC, 0x87, .. webm];
    Check(!Matches("webm", EbmlHeader(voidWithDocType), segment), "DocType bytes inside a Void were accepted");
}
finally { File.Delete(path); }

Console.WriteLine("MP4 inspection tests passed");
