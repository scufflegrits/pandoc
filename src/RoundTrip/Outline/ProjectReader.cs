using System.Text;
using System.Text.RegularExpressions;
using System.Text.Json;

namespace RoundTrip.Outline;

record Location(string File, int Line)
{
    public override string ToString() => $"{File}:{Line}";
    public OutlineError Error(string message) => new(this, message);
}

sealed class OutlineError(Location origin, string message) : Exception(message)
{
    public Location Origin { get; } = origin;
}

record Diagnostic(string Code, string Severity, Location? Origin, string Message, string Fix,
    string? Section = null, Location[]? Related = null);
record Setting(string Value, Location? Origin);
record Include(string Path, string Label, string Group, int Depth, Location Origin);
record Project(Dictionary<string, Setting> Settings, List<Include> Files, List<Diagnostic> Warnings);

sealed class ProjectReader(string root)
{
    const string manifest = "document.md";
    static readonly string[] groups = ["Chapters", "Appendices", "Excluded"];
    static readonly string[] keys = ["format_version","mode","template","title","subtitle","document_number",
        "revision","revision_date","status","organization","cage_code","author","prepared_by","approved_by","marking","header_marking","footer_marking","cover_header_marking","cover_footer_marking","corporate_logo"];
    static readonly UTF8Encoding utf8 = new(false, true);
    readonly Dictionary<string, Include> included = new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string, string[]> directories = new(StringComparer.Ordinal);
    readonly List<Diagnostic> warnings = [];

    string[] Entries(string dir)
    {
        if (!directories.TryGetValue(dir, out var entries))
            directories[dir] = entries = Directory.GetFileSystemEntries(dir);
        return entries;
    }

    // Check every component before descending, including on case-insensitive hosts.
    string Resolve(string path, Location at)
    {
        if (!path.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
            throw at.Error($"Expected a local Markdown file: {path}");
        return ResolveFile(path, at);
    }

    public static void ValidatePath(string path, Location at)
    {
        foreach (var part in path.Split('/'))
        {
            if (part.Length == 0 || part.EndsWith('.') || part.EndsWith(' ') ||
                part.Any(char.IsControl) || part.IndexOfAny("<>:\"\\|?*".ToCharArray()) >= 0 ||
                Regex.IsMatch(part, @"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.|$)", RegexOptions.IgnoreCase))
                throw at.Error($"Invalid project path: {path}");
        }
    }

    public string ResolveFile(string path, Location at)
    {
        ValidatePath(path, at);
        string dir = root;
        foreach (var part in path.Split('/'))
        {
            if (!Directory.Exists(dir)) throw at.Error($"Missing directory for {path}");
            var matches = Entries(dir).Where(f => string.Equals(Path.GetFileName(f), part, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length == 0) throw at.Error($"Missing file or folder: {path}");
            if (matches.Length > 1 || Path.GetFileName(matches[0]) != part)
                throw at.Error($"Check spelling and case of {path} against {Path.GetFileName(matches[0])}");
            dir = matches[0];
            if (File.GetAttributes(dir).HasFlag(FileAttributes.ReparsePoint))
                throw at.Error($"Links and junctions are not allowed in includes: {path}");
        }
        if (!File.Exists(dir)) throw at.Error($"Expected a file: {path}");
        return dir;
    }

    // Document settings are a flat subset of YAML. Reject unsupported structures.
    static string Scalar(string text, Location at)
    {
        var m = Regex.Match(text, """^("(?:[^"\\]|\\.)*"|'(?:[^']|'')*'|[^\s"'\[\]{}&*!|>@`%,#][^\r\n]*?)(?:\s+#.*)?$""");
        if (!m.Success) throw at.Error("Expected a single text value. Quote special characters.");
        var value = m.Groups[1].Value;
        if (value.StartsWith('"'))
        {
            try { return JsonSerializer.Deserialize<string>(value)!; }
            catch (JsonException) { throw at.Error("Invalid quoted string. Use single quotes for Windows paths."); }
        }
        if (value.StartsWith('\'')) return value[1..^1].Replace("''", "'");
        if (Regex.IsMatch(value, @"(:\s|:$|^-\s)")) throw at.Error("Quote this value.");
        return value;
    }

    static Dictionary<string, Setting> ReadSettings(string[] lines, out int first)
    {
        var settings = new Dictionary<string, Setting>();
        first = 0;
        if (lines.FirstOrDefault()?.TrimEnd() == "---")
        {
            for (first = 1; first < lines.Length && lines[first].TrimEnd() != "---"; first++)
            {
                var line = lines[first].TrimEnd();
                if (line.Length == 0 || line.TrimStart().StartsWith('#')) continue;
                var at = new Location(manifest, first + 1);
                var pair = Regex.Match(line, @"^([a-z_]+):\s+(.+)$");
                if (!pair.Success) throw at.Error("Expected a setting such as title: Handbook");
                string key = pair.Groups[1].Value;
                if (!keys.Contains(key)) throw at.Error($"Unknown setting {key}");
                if (settings.TryGetValue(key, out var prior)) throw at.Error($"Duplicate {key}, first set at {prior.Origin}");
                string raw = pair.Groups[2].Value;
                var value = Scalar(raw, at);
                if (value.Any(char.IsControl)) throw at.Error($"Invalid control character in {key}");
                if (key == "format_version" && (value != "1" || raw[0] != '1'))
                    throw at.Error("Only format_version: 1 is supported. Use a compatible reader.");
                if (key == "mode" && value is not ("normalize" or "restructure"))
                    throw at.Error($"Unsupported mode {value}. Use normalize or restructure.");
                settings.Add(key, new(value, at));
            }
            if (first == lines.Length) throw new Location(manifest, 1).Error("Missing closing ---");
            first++;
        }
        settings.TryAdd("format_version", new("1", null));
        settings.TryAdd("mode", new("normalize", null));
        return settings;
    }

    public Project Read()
    {
        var start = new Location(manifest, 1);
        if (Entries(root).Any(p => Path.GetFileName(p).Equals("body.md", StringComparison.OrdinalIgnoreCase)))
            throw start.Error("Use separate folders for body.md and document.md projects.");
        var lines = File.ReadAllLines(Resolve(manifest, start), utf8);
        var settings = ReadSettings(lines, out int first);
        var files = new List<Include>();
        int group = -1, previous = -1, comment = 0;
        for (int i = first; i < lines.Length; i++)
        {
            var at = new Location(manifest, i + 1);
            string line = lines[i].TrimEnd();
            if (line.Length == 0) continue;
            if (comment != 0 || line.TrimStart().StartsWith("<!--", StringComparison.Ordinal))
            {
                if (comment == 0) comment = i + 1;
                int end = line.IndexOf("-->", StringComparison.Ordinal);
                if (end < 0) continue;
                if (end + 3 != line.Length) throw at.Error("Put comments on separate lines.");
                comment = 0;
                continue;
            }
            if (line.StartsWith("# ", StringComparison.Ordinal))
            {
                int next = Array.IndexOf(groups, line[2..]);
                if (next <= group || (group == -1 && next != 0))
                    throw at.Error("Use # Chapters, then optional # Appendices and # Excluded, each once.");
                group = next;
                previous = -1;
                continue;
            }
            var item = Regex.Match(line, @"^( *)- \[([^\]]+)\]\(([^()]+)\)$");
            if (!item.Success || group < 0) throw at.Error("Expected # Chapters and a list of local Markdown links.");
            int spaces = item.Groups[1].Length, depth = spaces / 2;
            if (spaces % 2 != 0 || depth > previous + 1 || depth >= 6)
                throw at.Error("Invalid nesting. Use two spaces per level without skipping levels (maximum six).");
            previous = depth;
            string path = item.Groups[3].Value;
            if (Path.GetFileName(path).Equals(manifest, StringComparison.OrdinalIgnoreCase))
                throw at.Error("Recursive include of document.md");
            if (included.TryGetValue(path, out var prior))
                throw at.Error($"Duplicate include {path}, first listed at {prior.Origin}");
            Resolve(path, at);
            var file = new Include(path, item.Groups[2].Value, groups[group], depth, at);
            included.Add(path, file);
            files.Add(file);
        }
        if (comment != 0) throw new Location(manifest, comment).Error("Unclosed comment.");
        if (!files.Any(f => f.Group == "Chapters")) throw start.Error("Include at least one file under # Chapters.");
        var folders = files.Select(f => f.Path.Split('/')[0]).Concat(["chapters", "appendices"]).Distinct().Order(StringComparer.Ordinal);
        foreach (string folder in folders)
        {
            var dir = Path.Combine(root, folder);
            if (Directory.Exists(dir) && !File.GetAttributes(dir).HasFlag(FileAttributes.ReparsePoint))
                FindUnlisted(dir);
        }
        return new(settings, files, warnings);
    }

    void FindUnlisted(string dir)
    {
        foreach (var entry in Entries(dir).Order(StringComparer.Ordinal))
        {
            var attr = File.GetAttributes(entry);
            if (attr.HasFlag(FileAttributes.ReparsePoint)) continue;
            if (attr.HasFlag(FileAttributes.Directory)) FindUnlisted(entry);
            else if (entry.EndsWith(".md", StringComparison.OrdinalIgnoreCase))
            {
                string path = Path.GetRelativePath(root, entry).Replace(Path.DirectorySeparatorChar, '/');
                if (included.TryGetValue(path, out var prior))
                {
                    if (prior.Path != path) throw prior.Origin.Error($"Case collision: {path} and {prior.Path}");
                }
                else warnings.Add(new("OUT101", "warning", new(path, 1), $"Unlisted file {path}.", "Include it or move its link under # Excluded."));
            }
        }
    }

    public string ReadText(Include file) => File.ReadAllText(Resolve(file.Path, file.Origin), utf8)
        .ReplaceLineEndings("\n");

    public string[] ReadModule(Include file) => File.ReadAllLines(Resolve(file.Path, file.Origin), utf8);
}
