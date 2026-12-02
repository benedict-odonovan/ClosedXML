using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Linq;
using System.Text;
using System.Xml;

namespace ClosedXML.Excel.IO;

/// <summary>
/// A <see cref="Package"/> for saving a new workbook, without keeping every part uncompressed
/// in memory.
/// <para>
/// <c>SpreadsheetDocument.Create</c> opens a <c>ZipPackage</c> with <see cref="FileAccess.ReadWrite"/>,
/// which puts its <see cref="ZipArchive"/> into <see cref="ZipArchiveMode.Update"/>. In that mode
/// every entry is kept as an uncompressed <see cref="MemoryStream"/> until the archive is disposed,
/// so saving a large workbook holds the whole uncompressed package (often 5-10x the size of the
/// .xlsx) in memory, and a part over 2 GB fails with "Stream was too long" (dotnet/runtime#1544,
/// dotnet/Open-XML-SDK#807).
/// </para>
/// <para>
/// This package keeps each part deflate-compressed in memory while it is written, and writes the
/// zip in <see cref="ZipArchiveMode.Create"/> (which streams) when the package is disposed. It
/// still reports <see cref="FileAccess.ReadWrite"/>, because the SDK refuses write-only packages.
/// <c>[Content_Types].xml</c> is written the same way <c>ZipPackage</c> writes it.
/// </para>
/// </summary>
[Janitor.SkipWeaving]
internal sealed class DeferredZipPackage : Package
{
    private const string ContentTypesNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";

    private readonly Stream _output;

    /// <summary>
    /// Parts in the order they were created, which is the order they are written to the zip.
    /// </summary>
    private readonly Dictionary<string, DeferredZipPackagePart> _parts = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Like <c>ZipPackage</c>: the first part with an extension makes a default content type for
    /// it, and parts with a different content type for the same extension get an override.
    /// </summary>
    private readonly Dictionary<string, string> _defaultContentTypes = new(StringComparer.OrdinalIgnoreCase);

    private readonly Dictionary<string, string> _overrideContentTypes = new(StringComparer.OrdinalIgnoreCase);

    private bool _written;

    internal DeferredZipPackage(Stream output)
        : base(FileAccess.ReadWrite)
    {
        _output = output ?? throw new ArgumentNullException(nameof(output));
    }

    protected override PackagePart CreatePartCore(Uri partUri, string contentType, CompressionOption compressionOption)
    {
        var part = new DeferredZipPackagePart(this, partUri, contentType, compressionOption);
        _parts[part.PartName] = part;

        var extension = GetExtension(part.PartName);
        if (extension.Length == 0 || (_defaultContentTypes.TryGetValue(extension, out var defaultContentType) && defaultContentType != contentType))
            _overrideContentTypes[part.PartName] = contentType;
        else
            _defaultContentTypes[extension] = contentType;

        return part;
    }

    protected override PackagePart? GetPartCore(Uri partUri)
    {
        return _parts.TryGetValue(partUri.OriginalString, out var part) ? part : null;
    }

    protected override void DeletePartCore(Uri partUri)
    {
        _parts.Remove(partUri.OriginalString);
        _overrideContentTypes.Remove(partUri.OriginalString);
    }

    protected override PackagePart[] GetPartsCore()
    {
        return _parts.Values.ToArray<PackagePart>();
    }

    protected override void FlushCore()
    {
        // Nothing to do: the zip can only be written once, on dispose.
    }

    /// <summary>
    /// The base class has already flushed relationships and closed every open part stream
    /// by the time this is called, so every part's content is final.
    /// </summary>
    protected override void Dispose(bool disposing)
    {
        try
        {
            if (disposing && !_written)
            {
                _written = true;
                WriteArchive();
            }
        }
        finally
        {
            base.Dispose(disposing);
        }
    }

    private void WriteArchive()
    {
        using var archive = new ZipArchive(_output, ZipArchiveMode.Create, leaveOpen: true);

        foreach (var part in _parts.Values)
        {
            var entry = archive.CreateEntry(GetEntryName(part.PartName), ToCompressionLevel(part.PartCompression));
            using (var entryStream = entry.Open())
            {
                part.WriteContentTo(entryStream);
            }

            // Drop each part as soon as it is in the zip, so the compressed copies don't all
            // outlive the save.
            part.ReleaseContent();
        }

        var contentTypesEntry = archive.CreateEntry("[Content_Types].xml", CompressionLevel.Optimal);
        using var contentTypesStream = contentTypesEntry.Open();
        WriteContentTypes(contentTypesStream);
    }

    private void WriteContentTypes(Stream stream)
    {
        using var xml = XmlWriter.Create(stream, new XmlWriterSettings { Encoding = Encoding.UTF8 });
        xml.WriteStartDocument();
        xml.WriteStartElement("Types", ContentTypesNamespace);

        foreach (var defaultContentType in _defaultContentTypes)
        {
            xml.WriteStartElement("Default");
            xml.WriteAttributeString("Extension", defaultContentType.Key);
            xml.WriteAttributeString("ContentType", defaultContentType.Value);
            xml.WriteEndElement();
        }

        foreach (var overrideContentType in _overrideContentTypes)
        {
            xml.WriteStartElement("Override");
            xml.WriteAttributeString("PartName", overrideContentType.Key);
            xml.WriteAttributeString("ContentType", overrideContentType.Value);
            xml.WriteEndElement();
        }

        xml.WriteEndElement();
        xml.WriteEndDocument();
    }

    private static string GetExtension(string partName)
    {
        var lastSegment = partName.Substring(partName.LastIndexOf('/') + 1);
        var dot = lastSegment.LastIndexOf('.');
        return dot < 0 ? string.Empty : lastSegment.Substring(dot + 1);
    }

    private static string GetEntryName(string partName)
    {
        return Uri.UnescapeDataString(partName).TrimStart('/');
    }

    private static CompressionLevel ToCompressionLevel(CompressionOption option)
    {
        return option switch
        {
            CompressionOption.NotCompressed => CompressionLevel.NoCompression,
            CompressionOption.Fast => CompressionLevel.Fastest,
            CompressionOption.SuperFast => CompressionLevel.Fastest,
            _ => CompressionLevel.Optimal,
        };
    }
}

/// <summary>
/// A part of <see cref="DeferredZipPackage"/>. Its content is held deflate-compressed.
/// </summary>
internal sealed class DeferredZipPackagePart : PackagePart
{
    /// <summary>
    /// Deflate-compressed content, or null when the part has no content.
    /// </summary>
    private ChunkedBuffer? _compressed;

    internal DeferredZipPackagePart(Package package, Uri partUri, string contentType, CompressionOption compressionOption)
        : base(package, partUri, contentType, compressionOption)
    {
        PartName = partUri.OriginalString;
        PartCompression = compressionOption;
    }

    // Own copies of the part's identity: by the time the package writes the zip, the base class
    // has closed every part, and PackagePart's own properties throw once closed.
    internal string PartName { get; }

    internal CompressionOption PartCompression { get; }

    protected override Stream GetStreamCore(FileMode mode, FileAccess access)
    {
        var discardExisting = mode == FileMode.Create || mode == FileMode.CreateNew || mode == FileMode.Truncate;

        if (access == FileAccess.Read)
            return new MemoryStream(Decompress(), writable: false);

        // Writers that start from an empty part (worksheets, shared strings, pivot cache
        // records - everything large) write sequentially, so compress as they write.
        // Anything that needs the existing content gets a buffered stream.
        if (discardExisting || _compressed is null)
            return new CompressingPartStream(this);

        var buffer = new MemoryStream();
        var existing = Decompress();
        buffer.Write(existing, 0, existing.Length);
        buffer.Position = mode == FileMode.Append ? buffer.Length : 0;
        return new BufferedPartStream(this, buffer);
    }

    internal void SetCompressedContent(ChunkedBuffer compressed)
    {
        _compressed = compressed;
    }

    internal void SetUncompressedContent(MemoryStream uncompressed)
    {
        var compressed = new ChunkedBuffer();
        using (var deflate = new DeflateStream(compressed, CompressionLevel.Fastest, leaveOpen: true))
        {
            uncompressed.Position = 0;
            uncompressed.CopyTo(deflate);
        }

        _compressed = compressed;
    }

    internal void WriteContentTo(Stream target)
    {
        if (_compressed is null)
            return;

        using var input = new DeflateStream(_compressed.OpenRead(), CompressionMode.Decompress);
        input.CopyTo(target);
    }

    internal void ReleaseContent()
    {
        _compressed = null;
    }

    private byte[] Decompress()
    {
        if (_compressed is null)
            return Array.Empty<byte>();

        using var output = new MemoryStream();
        WriteContentTo(output);
        return output.ToArray();
    }
}

/// <summary>
/// Compresses sequential writes straight into the part. If a caller seeks, reads or sets the
/// length, it falls back to an uncompressed buffer holding what has been written so far.
/// </summary>
[Janitor.SkipWeaving]
internal sealed class CompressingPartStream : Stream
{
    private readonly DeferredZipPackagePart _part;
    private ChunkedBuffer? _compressed = new();
    private DeflateStream? _deflate;
    private MemoryStream? _buffer;
    private long _written;
    private bool _closed;

    internal CompressingPartStream(DeferredZipPackagePart part)
    {
        _part = part;
        _deflate = new DeflateStream(_compressed, CompressionLevel.Fastest, leaveOpen: true);
    }

    public override bool CanRead => !_closed;

    public override bool CanSeek => !_closed;

    public override bool CanWrite => !_closed;

    public override long Length => _buffer?.Length ?? _written;

    public override long Position
    {
        get => _buffer?.Position ?? _written;
        set => Materialize().Position = value;
    }

    public override void Write(byte[] buffer, int offset, int count)
    {
        if (_buffer is not null)
        {
            _buffer.Write(buffer, offset, count);
            return;
        }

        _deflate!.Write(buffer, offset, count);
        _written += count;
    }

    public override int Read(byte[] buffer, int offset, int count) => Materialize().Read(buffer, offset, count);

    public override long Seek(long offset, SeekOrigin origin) => Materialize().Seek(offset, origin);

    public override void SetLength(long value) => Materialize().SetLength(value);

    public override void Flush()
    {
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && !_closed)
        {
            _closed = true;
            if (_buffer is not null)
            {
                _part.SetUncompressedContent(_buffer);
            }
            else
            {
                _deflate!.Dispose();
                _part.SetCompressedContent(_compressed!);
            }

            _deflate = null;
            _compressed = null;
            _buffer = null;
        }

        base.Dispose(disposing);
    }

    private MemoryStream Materialize()
    {
        if (_buffer is not null)
            return _buffer;

        _deflate!.Dispose();
        _deflate = null;
        _buffer = new MemoryStream();
        using (var inflate = new DeflateStream(_compressed!.OpenRead(), CompressionMode.Decompress))
        {
            inflate.CopyTo(_buffer);
        }

        _compressed = null;
        _buffer.Position = _written;
        return _buffer;
    }
}

/// <summary>
/// An uncompressed, seekable stream over a copy of a part's content, compressed back into the
/// part when disposed. Used for writers that update a part in place.
/// </summary>
[Janitor.SkipWeaving]
internal sealed class BufferedPartStream : Stream
{
    private readonly DeferredZipPackagePart _part;
    private readonly MemoryStream _buffer;
    private bool _closed;

    internal BufferedPartStream(DeferredZipPackagePart part, MemoryStream buffer)
    {
        _part = part;
        _buffer = buffer;
    }

    public override bool CanRead => !_closed;

    public override bool CanSeek => !_closed;

    public override bool CanWrite => !_closed;

    public override long Length => _buffer.Length;

    public override long Position
    {
        get => _buffer.Position;
        set => _buffer.Position = value;
    }

    public override void Flush()
    {
    }

    public override int Read(byte[] buffer, int offset, int count) => _buffer.Read(buffer, offset, count);

    public override long Seek(long offset, SeekOrigin origin) => _buffer.Seek(offset, origin);

    public override void SetLength(long value) => _buffer.SetLength(value);

    public override void Write(byte[] buffer, int offset, int count) => _buffer.Write(buffer, offset, count);

    protected override void Dispose(bool disposing)
    {
        if (disposing && !_closed)
        {
            _closed = true;
            _part.SetUncompressedContent(_buffer);
        }

        base.Dispose(disposing);
    }
}

/// <summary>
/// An append-only buffer kept as 64 KB chunks, each below the 85 KB large object heap threshold.
/// A <see cref="MemoryStream"/> grows by doubling one array, and every doubling past 85 KB leaves
/// a large array for a full GC to collect.
/// </summary>
internal sealed class ChunkedBuffer : Stream
{
    private const int ChunkSize = 64 * 1024;
    private readonly List<byte[]> _chunks = new();
    private int _lastChunkUsed = ChunkSize;
    private long _length;

    public override bool CanRead => false;

    public override bool CanSeek => false;

    public override bool CanWrite => true;

    public override long Length => _length;

    public override long Position
    {
        get => _length;
        set => throw new NotSupportedException();
    }

    public override void Write(byte[] buffer, int offset, int count)
    {
        while (count > 0)
        {
            if (_lastChunkUsed == ChunkSize)
            {
                _chunks.Add(new byte[ChunkSize]);
                _lastChunkUsed = 0;
            }

            var toCopy = Math.Min(count, ChunkSize - _lastChunkUsed);
            Buffer.BlockCopy(buffer, offset, _chunks[_chunks.Count - 1], _lastChunkUsed, toCopy);
            _lastChunkUsed += toCopy;
            _length += toCopy;
            offset += toCopy;
            count -= toCopy;
        }
    }

    /// <summary>
    /// A forward-only reader over the content written so far.
    /// </summary>
    internal Stream OpenRead() => new Reader(this);

    public override void Flush()
    {
    }

    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

    public override void SetLength(long value) => throw new NotSupportedException();

    private sealed class Reader : Stream
    {
        private readonly ChunkedBuffer _source;
        private long _position;

        internal Reader(ChunkedBuffer source)
        {
            _source = source;
        }

        public override bool CanRead => true;

        public override bool CanSeek => false;

        public override bool CanWrite => false;

        public override long Length => _source._length;

        public override long Position
        {
            get => _position;
            set => throw new NotSupportedException();
        }

        public override int Read(byte[] buffer, int offset, int count)
        {
            var remaining = _source._length - _position;
            if (remaining <= 0 || count <= 0)
                return 0;

            var chunk = (int)(_position / ChunkSize);
            var inChunk = (int)(_position % ChunkSize);
            var toCopy = (int)Math.Min(Math.Min(count, ChunkSize - inChunk), remaining);
            Buffer.BlockCopy(_source._chunks[chunk], inChunk, buffer, offset, toCopy);
            _position += toCopy;
            return toCopy;
        }

        public override void Flush()
        {
        }

        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();

        public override void SetLength(long value) => throw new NotSupportedException();

        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
