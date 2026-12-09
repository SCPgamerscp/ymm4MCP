using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.IO;

namespace YMM4McpPlugin
{
    internal static class ExportContainerInspector
    {
        private const ulong EbmlTracks = 0x1654AE6B;
        private const ulong EbmlCluster = 0x1F43B675;
        private const int MaxEbmlElements = 1_000_000;

        internal static bool Matches(string path, string format)
        {
            try
            {
                using var file = File.OpenRead(path);
                return format.ToLowerInvariant() switch
                {
                    "avi" => HasAviLists(file),
                    "mov" => HasQuickTimeAtoms(file),
                    "mkv" => HasEbmlSegment(file, "matroska"u8),
                    "webm" => HasEbmlSegment(file, "webm"u8),
                    _ => false
                };
            }
            catch (Exception ex) when (ex is IOException or InvalidDataException or UnauthorizedAccessException)
            {
                return false;
            }
        }

        private static bool HasAviLists(Stream file)
        {
            Span<byte> header = stackalloc byte[12];
            int chunks = 0;
            bool first = true;
            do
            {
                file.ReadExactly(header);
                long size = BinaryPrimitives.ReadUInt32LittleEndian(header[4..8]);
                long remaining = size - 4; // the form type is part of the RIFF payload
                long padding = size & 1;
                if (!header[..4].SequenceEqual("RIFF"u8) ||
                    !header[8..].SequenceEqual(first ? "AVI "u8 : "AVIX"u8) ||
                    remaining < 0 || remaining + padding > file.Length - file.Position)
                    return false;

                long end = file.Position + remaining;
                if (!HasAviMediaList(file, end, requiresHeader: first, ref chunks))
                    return false;
                file.Position = end + padding;
                first = false;
            } while (file.Position < file.Length);
            return true;
        }

        private static bool HasAviMediaList(Stream file, long end, bool requiresHeader, ref int chunks)
        {
            Span<byte> header = stackalloc byte[8];
            bool hasHeader = !requiresHeader, hasMedia = false;
            while (file.Position < end)
            {
                if (++chunks > 4096 || end - file.Position < 8) return false;
                file.ReadExactly(header);
                long size = BinaryPrimitives.ReadUInt32LittleEndian(header[4..8]);
                long paddedSize = size + (size & 1);
                if (paddedSize > end - file.Position) return false;
                long next = file.Position + paddedSize;
                if (header[..4].SequenceEqual("LIST"u8))
                {
                    if (size < 4) return false;
                    file.ReadExactly(header[..4]);
                    if (requiresHeader && header[..4].SequenceEqual("hdrl"u8)) hasHeader = size > 4;
                    if (header[..4].SequenceEqual("movi"u8)) hasMedia = hasHeader && size > 4;
                }
                file.Position = next;
            }
            return hasHeader && hasMedia;
        }

        private static bool HasQuickTimeAtoms(Stream file)
        {
            bool hasMovie = false, hasMedia = false, hasFileType = false;
            Span<byte> brand = stackalloc byte[4];
            for (int atom = 0; file.Position < file.Length; atom++)
            {
                if (atom == 4096) return false;
                var box = Mp4FileInspector.ReadBox(file, file.Length);
                if (box.Type == "ftyp")
                {
                    if (hasFileType || box.PayloadLength is < 8 or > 4096 || box.PayloadLength % 4 != 0)
                        return false;
                    hasFileType = true;
                    file.ReadExactly(brand);
                    bool isQuickTime = brand.SequenceEqual("qt  "u8);
                    file.Position += 4; // minor version
                    while (file.Position < box.End)
                    {
                        file.ReadExactly(brand);
                        isQuickTime |= brand.SequenceEqual("qt  "u8);
                    }
                    if (!isQuickTime) return false;
                }
                if (box.Type == "moov") hasMovie |= box.PayloadLength > 0;
                if (box.Type == "mdat") hasMedia |= box.PayloadLength > 0;
                file.Position = box.End;
            }
            return hasMovie && hasMedia;
        }

        private static bool HasEbmlSegment(Stream file, ReadOnlySpan<byte> expectedDocType)
        {
            // Bound the header read; skip media payloads by seeking over their declared lengths.
            Span<byte> prefix = stackalloc byte[4096];
            int read = file.ReadAtLeast(prefix, prefix.Length, false);
            ReadOnlySpan<byte> elements = prefix[..read];
            if (!ReadEbmlElement(ref elements, out ulong id, out ulong? size) ||
                id != 0x1A45DFA3 || size is not ulong headerLength || headerLength > (ulong)elements.Length)
                return false;

            var header = elements[..(int)headerLength];
            elements = elements[(int)headerLength..];
            bool foundDocType = false;
            while (!header.IsEmpty)
            {
                if (!ReadEbmlElement(ref header, out id, out size) ||
                    size is not ulong length || length > (ulong)header.Length)
                    return false;
                if (id == 0x4282)
                {
                    if (foundDocType || !header[..(int)length].SequenceEqual(expectedDocType))
                        return false;
                    foundDocType = true;
                }
                header = header[(int)length..];
            }

            if (!foundDocType || !ReadEbmlElement(ref elements, out id, out size) || id != 0x18538067)
                return false;
            file.Position = read - elements.Length;
            long available = file.Length - file.Position;
            if (size > (ulong)available) return false;
            long segmentEnd = size is ulong segmentSize ? file.Position + (long)segmentSize : file.Length;
            int remainingElements = MaxEbmlElements;
            var declaredTracks = new HashSet<ulong>();
            var blockTracks = new HashSet<ulong>();
            while (file.Position < segmentEnd)
            {
                if (--remainingElements < 0 || !ReadEbmlElement(file, segmentEnd, out id, out size)
                    || size > (ulong)(segmentEnd - file.Position))
                    return false;

                if (id == EbmlCluster)
                {
                    long clusterEnd = size is ulong clusterSize ? file.Position + (long)clusterSize : segmentEnd;
                    if (!ReadCluster(file, clusterEnd, size is null, ref remainingElements, blockTracks))
                        return false;
                }
                else
                {
                    if (size is not ulong childSize) return false;
                    long childEnd = file.Position + (long)childSize;
                    if (id == EbmlTracks && !ReadTracks(file, childEnd, ref remainingElements, declaredTracks))
                        return false;
                    file.Position = childEnd;
                }
            }
            // A SeekHead may locate Tracks after the first Cluster, so check
            // all references once both the declarations and blocks are known.
            return blockTracks.Count > 0 && blockTracks.IsSubsetOf(declaredTracks);
        }

        private static bool ReadTracks(Stream file, long end, ref int remainingElements, HashSet<ulong> declaredTracks)
        {
            int previousCount = declaredTracks.Count;
            while (file.Position < end)
            {
                if (--remainingElements < 0 || !ReadEbmlElement(file, end, out ulong id, out ulong? size)
                    || size is not ulong length || length > (ulong)(end - file.Position))
                    return false;
                long childEnd = file.Position + (long)length;
                if (id == 0xAE && // TrackEntry
                    (!ReadTrackNumber(file, childEnd, ref remainingElements, out ulong track)
                     || !declaredTracks.Add(track)))
                    return false;
                file.Position = childEnd;
            }
            return declaredTracks.Count > previousCount;
        }

        private static bool ReadTrackNumber(Stream file, long end, ref int remainingElements, out ulong track)
        {
            track = 0;
            Span<byte> number = stackalloc byte[8];
            while (file.Position < end)
            {
                if (--remainingElements < 0 || !ReadEbmlElement(file, end, out ulong id, out ulong? size)
                    || size is not ulong length || length > (ulong)(end - file.Position))
                    return false;
                if (id == 0xD7) // TrackNumber is a big-endian unsigned integer, not a VINT.
                {
                    if (track != 0 || length is < 1 or > 8) return false;
                    number.Clear();
                    file.ReadExactly(number[(8 - (int)length)..]);
                    track = BinaryPrimitives.ReadUInt64BigEndian(number);
                    if (track == 0) return false;
                }
                else
                {
                    file.Position += (long)length;
                }
            }
            return track != 0;
        }

        private static bool ReadCluster(Stream file, long end, bool unknownSize, ref int remainingElements,
            HashSet<ulong> blockTracks)
        {
            while (file.Position < end)
            {
                long headerStart = file.Position;
                if (--remainingElements < 0 || !ReadEbmlElement(file, end, out ulong id, out ulong? size))
                    return false;
                // An unknown-size Cluster ends at the next Segment-level element.
                // Void and CRC-32 are global and can belong to the Cluster.
                if (unknownSize && id is EbmlCluster or EbmlTracks or 0x114D9B74 or 0x1549A966
                    or 0x1C53BB6B or 0x1941A469 or 0x1043A770 or 0x1254C367)
                {
                    file.Position = headerStart;
                    return true;
                }
                if (size is not ulong length || length > (ulong)(end - file.Position))
                    return false;
                long childEnd = file.Position + (long)length;
                if (id == 0xA0) // BlockGroup
                {
                    while (file.Position < childEnd)
                    {
                        if (--remainingElements < 0
                            || !ReadEbmlElement(file, childEnd, out ulong childId, out ulong? childSize)
                            || childSize is not ulong blockLength || blockLength > (ulong)(childEnd - file.Position))
                            return false;
                        long blockEnd = file.Position + (long)blockLength;
                        if (childId == 0xA1 && !ReadBlockTrack(file, blockLength, blockTracks))
                            return false;
                        file.Position = blockEnd;
                    }
                }
                else if (id == 0xA3 && !ReadBlockTrack(file, length, blockTracks)) // SimpleBlock
                {
                    return false;
                }
                file.Position = childEnd;
            }
            return true;
        }

        private static bool ReadBlockTrack(Stream file, ulong length, HashSet<ulong> blockTracks)
        {
            Span<byte> buffer = stackalloc byte[8];
            int count = (int)Math.Min((ulong)buffer.Length, length);
            file.ReadExactly(buffer[..count]);
            ReadOnlySpan<byte> bytes = buffer[..count];
            if (!ReadEbmlInteger(ref bytes, 8, false, out ulong track) || track == 0
                || length < (ulong)(count - bytes.Length + 4)) // timestamp, flags, and at least one payload byte
                return false;
            blockTracks.Add(track);
            return true;
        }

        private static bool ReadEbmlElement(Stream file, long end, out ulong id, out ulong? size)
        {
            Span<byte> buffer = stackalloc byte[12]; // ID (4) and size (8).
            int count = (int)Math.Min(buffer.Length, end - file.Position);
            file.ReadExactly(buffer[..count]);
            ReadOnlySpan<byte> bytes = buffer[..count];
            if (!ReadEbmlElement(ref bytes, out id, out size)) return false;
            file.Position -= bytes.Length;
            return true;
        }

        private static bool ReadEbmlElement(ref ReadOnlySpan<byte> bytes, out ulong id, out ulong? size)
        {
            size = null;
            if (!ReadEbmlInteger(ref bytes, 4, true, out id) ||
                !ReadEbmlInteger(ref bytes, 8, false, out ulong length, elementSize: true))
                return false;
            if (length != ulong.MaxValue) size = length;
            return true;
        }

        private static bool ReadEbmlInteger(ref ReadOnlySpan<byte> bytes, int maxWidth, bool keepMarker,
            out ulong value, bool elementSize = false)
        {
            value = 0;
            if (bytes.IsEmpty || bytes[0] == 0) return false;
            int marker = 128, width = 1;
            while ((bytes[0] & marker) == 0)
            {
                marker >>= 1;
                width++;
            }
            if (width > maxWidth || width > bytes.Length) return false;
            value = keepMarker ? bytes[0] : (ulong)(bytes[0] & (marker - 1));
            for (int i = 1; i < width; i++)
                value = (value << 8) | bytes[i];
            if (elementSize && value == (1UL << (7 * width)) - 1)
                value = ulong.MaxValue; // EBML unknown-size marker
            bytes = bytes[width..];
            return true;
        }
    }
}
