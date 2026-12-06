using System;
using System.Buffers.Binary;
using System.IO;

namespace YMM4McpPlugin
{
    internal static class ExportContainerInspector
    {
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
            file.ReadExactly(header);
            long end = 8L + BinaryPrimitives.ReadUInt32LittleEndian(header[4..8]);
            if (!header[..4].SequenceEqual("RIFF"u8) || !header[8..].SequenceEqual("AVI "u8) ||
                end < file.Position || end > file.Length)
                return false;

            bool hasHeader = false, hasMedia = false;
            for (int chunk = 0; file.Position < end; chunk++)
            {
                if (chunk == 4096 || end - file.Position < 8) return false;
                file.ReadExactly(header[..8]);
                long size = BinaryPrimitives.ReadUInt32LittleEndian(header[4..8]);
                long paddedSize = size + (size & 1);
                if (paddedSize > end - file.Position) return false;
                long next = file.Position + paddedSize;
                if (header[..4].SequenceEqual("LIST"u8))
                {
                    if (size < 4) return false;
                    file.ReadExactly(header[..4]);
                    if (header[..4].SequenceEqual("hdrl"u8)) hasHeader = size > 4;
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
            // Bound the metadata prefix read. The Segment payload is never loaded here.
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
            long available = file.Length - (read - elements.Length);
            return available > 0 && (size is null || (size.Value > 0 && size.Value <= (ulong)available));
        }

        private static bool ReadEbmlElement(ref ReadOnlySpan<byte> bytes, out ulong id, out ulong? size)
        {
            size = null;
            if (!ReadEbmlInteger(ref bytes, 4, true, out id) ||
                !ReadEbmlInteger(ref bytes, 8, false, out ulong length))
                return false;
            if (length != ulong.MaxValue) size = length;
            return true;
        }

        private static bool ReadEbmlInteger(ref ReadOnlySpan<byte> bytes, int maxWidth, bool keepMarker, out ulong value)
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
            if (!keepMarker && value == (1UL << (7 * width)) - 1)
                value = ulong.MaxValue; // EBML unknown-size marker
            bytes = bytes[width..];
            return true;
        }
    }
}
