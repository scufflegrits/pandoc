using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace RoundTrip.Outline;

record SourceSection(string Id, string Path, string? Parent, string Group, string Sha256,
    string[]? Headings = null, string[]? Captions = null, string[]? References = null)
{
    public IEnumerable<string> Children => (Headings ?? []).Concat(Captions ?? []);
}

record SourceInventory(int FormatVersion, string SourceSha256, Dictionary<string, string> Settings,
    SourceSection[] Sections, Dictionary<string, string> Media, string[] Locked,
    Dictionary<string,string[]>? CoverMappings = null,
    [property: System.Text.Json.Serialization.JsonIgnore(Condition=System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    HeaderIdentity? HeaderIdentity = null)
{
    public static string Digest(string path)
    {
        using var stream = File.OpenRead(path);
        return Convert.ToHexString(SHA256.HashData(stream));
    }

    static readonly JsonSerializerOptions Options = new(JsonSerializerDefaults.Web)
    {
        RespectNullableAnnotations = true,
        RespectRequiredConstructorParameters = true,
        AllowDuplicateProperties = false,
        PropertyNameCaseInsensitive = false
    };

    public static SourceInventory? Load(ProjectReader reader, string root, bool final)
    {
        var at = new Location(".roundtrip/document.map.json", 1);
        if (!Directory.EnumerateFileSystemEntries(root).Any(p =>
            string.Equals(Path.GetFileName(p), ".roundtrip", StringComparison.OrdinalIgnoreCase)))
        {
            if (final) throw at.Error("Final checks require the source snapshot, checksum and source map.");
            return null;
        }

        string mapFile = reader.ResolveFile(at.File, at);
        var checksum = new Location(".roundtrip/source.sha256", 1);
        var doc = new Location(".roundtrip/source.docx", 1);
        string expected = File.ReadAllText(reader.ResolveFile(checksum.File, checksum)).Trim();
        string actual = Digest(reader.ResolveFile(doc.File, doc));
        if (!actual.Equals(expected, StringComparison.OrdinalIgnoreCase))
            throw checksum.Error("The source DOCX does not match its saved SHA-256 checksum.");

        SourceInventory? map;
        try
        {
            using var stream = File.OpenRead(mapFile);
            map = JsonSerializer.Deserialize<SourceInventory>(stream, Options);
        }
        catch (JsonException e)
        {
            throw new Location(at.File, (int)(e.LineNumber ?? 0) + 1).Error("Invalid source map JSON or missing required data.");
        }
        if (map == null || map.FormatVersion != 1) throw at.Error("Expected a version 1 source map.");
        if (!actual.Equals(map.SourceSha256, StringComparison.OrdinalIgnoreCase))
            throw at.Error("The source map belongs to a different DOCX.");
        map.Validate(at);
        if (map.CoverMappings != null)
        {
            try
            {
                using var package = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(
                    reader.ResolveFile(doc.File, doc), false);
                // Match the accepted view used during export, in memory only.
                Review.AcceptStories(package.MainDocumentPart!);
                CoverProfile.Check(package, map, map.Settings);
            }
            catch (Exception e) when (e is InvalidDataException or DocumentFormat.OpenXml.Packaging.OpenXmlPackageException)
            {
                throw doc.Error(e.Message);
            }
        }
        return map;
    }

    void Validate(Location at)
    {
        static bool Hash(string? s) => s != null && Regex.IsMatch(s, @"\A[0-9a-fA-F]{64}\z");
        HashSet<string> ids = [], parents = [];
        HashSet<string> paths = new(StringComparer.OrdinalIgnoreCase);
        if (Sections.Length == 0 || Settings.Any(p => p.Value == null) ||
            Media.Any(p => !Hash(p.Value)) || Locked.Any(string.IsNullOrWhiteSpace) ||
            Locked.Distinct().Count() != Locked.Length)
            throw at.Error("Invalid source map settings, sections, media or locked identities.");
        foreach (string path in Media.Keys) ProjectReader.ValidatePath(path, at);
        foreach (var s in Sections)
        {
            if (s == null || string.IsNullOrWhiteSpace(s.Id) || !ids.Add(s.Id) ||
                string.IsNullOrWhiteSpace(s.Path) || !paths.Add(s.Path) || !Hash(s.Sha256) ||
                s.Group is not ("Chapters" or "Appendices") ||
                (s.Parent != null && !parents.Contains(s.Parent)) ||
                s.Children.Any(id => string.IsNullOrWhiteSpace(id) || !ids.Add(id)))
                throw at.Error("Invalid or duplicate section, parent, path, digest or target in source map.");
            ProjectReader.ValidatePath(s.Path, at);
            parents.Add(s.Id);
        }
    }
}
