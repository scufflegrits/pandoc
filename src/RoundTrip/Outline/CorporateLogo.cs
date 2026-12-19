using System.Buffers.Binary;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using D = DocumentFormat.OpenXml.Drawing.Wordprocessing;

namespace RoundTrip.Outline;

sealed record CorporateLogo(byte[] Bytes, bool Png, long Width, long Height)
{
    static D.Inline Slot(WordprocessingDocument doc)
    {
        var body = doc.MainDocumentPart!.Document.Body!;
        var front = body.Elements<Paragraph>().Last(p => p.Descendants<PageNumberType>()
            .Any(n => n.Format?.Value == NumberFormatValues.LowerRoman));
        var slots = front.ElementsBefore().Append(front).SelectMany(b => b.Descendants<D.Inline>())
            .Where(d => d.DocProperties?.Name?.Value == "CorporateLogo").ToArray();
        if (slots.Length != 1 || slots[0].Descendants<A.Blip>().Count() != 1 ||
            slots[0].Descendants<A.Blip>().Single().Embed == null ||
            slots[0].Descendants<A.Extents>().Count() != 1 || slots[0].Descendants<A.SourceRectangle>().Any() ||
            slots[0].Extent?.Cx?.Value is not > 0 || slots[0].Extent?.Cy?.Value is not > 0)
            throw new InvalidDataException("Expected one uncropped inline cover picture named CorporateLogo.");
        return slots[0];
    }

    public static CorporateLogo Read(ProjectReader reader, Setting setting)
    {
        string name = setting.Value.Replace('\\','/');
        if (name.StartsWith("//") || name.Contains("://"))
            throw new InvalidDataException("Save the logo locally. Network paths and URLs are unsupported.");
        if (Path.IsPathRooted(name))
        {
            string? folder = Environment.GetEnvironmentVariable("ROUNDTRIP_BRANDING");
            if (folder == null || !Path.IsPathFullyQualified(folder) || folder.Replace('\\','/').StartsWith("//") ||
                !Path.IsPathFullyQualified(name))
                throw new InvalidDataException("Choose a local ROUNDTRIP_BRANDING directory for external logos.");
            string root = Path.GetPathRoot(folder)!;
            if (OperatingSystem.IsWindows() && new DriveInfo(root).DriveType != DriveType.Fixed)
                throw new InvalidDataException("Choose a local fixed drive for branding.");
            string full = Path.GetFullPath(folder);
            if (full == root) throw new InvalidDataException("Choose a branding subdirectory.");
            for (var d = new DirectoryInfo(full); d != null; d = d.Parent)
                if ((d.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new InvalidDataException("The branding directory must exist without links or junctions.");
            reader = new ProjectReader(full);
            name = Path.GetRelativePath(full, name).Replace('\\','/');
        }
        string file = reader.ResolveFile(name, setting.Origin ?? new("document.md", 1));
        using var stream = File.OpenRead(file);
        if (stream.Length is < 33 or > 16777216) throw new InvalidDataException("Invalid logo size.");
        byte[] bytes = new byte[stream.Length];
        stream.ReadExactly(bytes);
        bool png = Path.GetExtension(file).ToLowerInvariant() == ".png";
        var (w,h) = Dimensions(bytes, png);
        if (w <= 0 || h <= 0 || (long)w*h > 40000000 ||
            (!png && Path.GetExtension(file).ToLowerInvariant() is not (".jpg" or ".jpeg")))
            throw new InvalidDataException("Expected a valid PNG or JPEG logo up to 40 megapixels.");
        return new(bytes, png, w, h);
    }

    static bool ValidChunks(ReadOnlySpan<byte> bytes)
    {
        bool data = false;
        while (bytes.Length >= 12)
        {
            int length = BinaryPrimitives.ReadInt32BigEndian(bytes);
            if (length < 0 || length > bytes.Length-12) return false;
            var chunk = bytes.Slice(4, length+4);
            uint crc = uint.MaxValue;
            foreach (byte b in chunk)
            {
                crc ^= b;
                for (int i = 0; i < 8; i++)
                    crc = (crc >> 1) ^ ((crc & 1) == 1 ? 0xedb88320u : 0);
            }
            if (~crc != BinaryPrimitives.ReadUInt32BigEndian(bytes[(length+8)..])) return false;
            if (chunk.StartsWith("IDAT"u8) && length > 0) data = true;
            if (chunk.StartsWith("IEND"u8)) return data && length == 0 && bytes.Length == 12;
            bytes = bytes[(length+12)..];
        }
        return false;
    }

    static (int, int) Dimensions(ReadOnlySpan<byte> bytes, bool png)
    {
        if (png)
        {
            if (bytes.StartsWith(Convert.FromHexString("89504E470D0A1A0A0000000D49484452")) &&
                ValidChunks(bytes[8..]))
                return (BinaryPrimitives.ReadInt32BigEndian(bytes[16..]), BinaryPrimitives.ReadInt32BigEndian(bytes[20..]));
            return default;
        }
        if (bytes[0] != 255 || bytes[1] != 216 || bytes[^2] != 255 || bytes[^1] != 217) return default;
        (int, int) size = default;
        for (int i = 2; i+4 <= bytes.Length && bytes[i] == 255;)
        {
            int length = BinaryPrimitives.ReadUInt16BigEndian(bytes[(i+2)..]);
            if (length < 2 || i+2+length > bytes.Length) return default;
            if (bytes[i+1] == 218) return size;
            if (bytes[i+1] is 192 or 193 or 194 && length >= 8)
                size = (BinaryPrimitives.ReadUInt16BigEndian(bytes[(i+7)..]),
                        BinaryPrimitives.ReadUInt16BigEndian(bytes[(i+5)..]));
            i += 2+length;
        }
        return default;
    }

    public static void Validate(WordprocessingDocument doc) => Slot(doc);

    public void Apply(WordprocessingDocument doc, bool verify)
    {
        var picture = Slot(doc);
        var main = doc.MainDocumentPart!;
        var blip = picture.Descendants<A.Blip>().Single();
        var box = picture.Extent!;
        var shape = picture.Descendants<A.Extents>().Single();
        if (verify)
        {
            using var input = main.GetPartById(blip.Embed!.Value!).GetStream(FileMode.Open, FileAccess.Read);
            using var buffer = new MemoryStream();
            input.CopyTo(buffer);
            if (!Bytes.AsSpan().SequenceEqual(buffer.ToArray()) ||
                box.Cx!.Value != shape.Cx!.Value || box.Cy!.Value != shape.Cy!.Value)
                throw new InvalidDataException("Embedded corporate_logo verification failed.");
            return;
        }
        double scale = Math.Min((double)box.Cx!.Value/Width, (double)box.Cy!.Value/Height);
        box.Cx = shape.Cx = Math.Max(1, (long)(Width*scale));
        box.Cy = shape.Cy = Math.Max(1, (long)(Height*scale));
        var part = main.AddImagePart(Png ? ImagePartType.Png : ImagePartType.Jpeg);
        using var data = new MemoryStream(Bytes);
        part.FeedData(data);
        blip.Embed = main.GetIdOfPart(part);
        blip.Link = null;
    }
}
