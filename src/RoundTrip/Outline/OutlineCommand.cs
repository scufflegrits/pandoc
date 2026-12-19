using System.Text.Json;
using System.Text.RegularExpressions;

namespace RoundTrip.Outline;

record Heading(int Level, string Title, Location Origin);
record NumberedHeading(string Number, string Title, Location Origin);

static class OutlineCommand
{
    static IEnumerable<Heading> Headings(Include file, string[] lines)
    {
        int previous = 0, comment = 0, fence = 0;
        string delimiter = "";
        for (int i = 0; i < lines.Length; i++)
        {
            var at = new Location(file.Path, i + 1);
            string line = lines[i].TrimEnd();
            if (line.Length == 0) continue;
            if (fence != 0)
            {
                var end = line.TrimStart();
                if (line.Length - end.Length <= 3 && end.Length >= delimiter.Length && end.All(c => c == delimiter[0]))
                    fence = 0;
                continue;
            }
            if (comment != 0 || line.TrimStart().StartsWith("<!--", StringComparison.Ordinal))
            {
                if (comment == 0) comment = i + 1;
                if (line.Contains("-->")) comment = 0;
                continue;
            }
            var match = Regex.Match(line, @"^ {0,3}(#{1,6})[ \t]+(.+)$");
            if (previous == 0 && (!match.Success || match.Groups[1].Length != 1))
                throw at.Error("Start the file with one # heading.");
            var code = Regex.Match(line, @"^ {0,3}(`{3,}|~{3,})");
            if (code.Success)
            {
                delimiter = code.Groups[1].Value;
                fence = i + 1;
                continue;
            }
            if (!match.Success)
            {
                if (Regex.IsMatch(line, @"^ {0,3}#+(?:\s|$)")) throw at.Error("Use a nonempty heading at level 1 through 6.");
                continue;
            }
            int level = match.Groups[1].Length;
            if (previous != 0 && level == 1) throw at.Error("Only one # title is allowed per file.");
            if (level > previous + 1 || level + file.Depth > 6)
                throw at.Error($"Invalid heading level after nesting at {file.Origin}. Use consecutive levels up to 6.");
            previous = level;
            string title = Regex.Replace(match.Groups[2].Value.Trim(), @"\s+#+$", "");
            title = Regex.Replace(title, @"(?:^|\s+)\{#[^{}\s]+\}$", "");
            if (title.Length == 0) throw at.Error("A heading needs a title.");
            yield return new(level + file.Depth, title, at);
        }
        if (comment != 0) throw new Location(file.Path, comment).Error("Unclosed comment.");
        if (fence != 0) throw new Location(file.Path, fence).Error("Unclosed code fence.");
        if (previous == 0) throw new Location(file.Path, 1).Error("Missing # title.");
    }

    static List<NumberedHeading> Number(ProjectReader reader, Project project)
    {
        var headings = new List<NumberedHeading>();
        int[] counts = new int[6];
        string? current = null;
        foreach (var file in project.Files)
        {
            if (file.Group == "Excluded") continue;
            if (current != file.Group)
            {
                Array.Clear(counts);
                current = file.Group;
            }
            foreach (var h in Headings(file, reader.ReadModule(file)))
            {
                if (h.Level == file.Depth + 1 && file.Label != h.Title)
                    project.Warnings.Add(new("OUT102", "warning", file.Origin,
                        $"Label '{file.Label}' differs from '{h.Title}' at {h.Origin}.", "Update the outline label."));
                counts[h.Level - 1]++;
                Array.Clear(counts, h.Level, counts.Length - h.Level);
                string number;
                if (current == "Appendices")
                {
                    if (counts[0] > 26) throw h.Origin.Error("Appendix letters beyond Z are unsupported.");
                    number = (char)('A' + counts[0] - 1) + string.Join(".", counts[1..h.Level]);
                }
                else number = string.Join(".", counts[..h.Level]);
                headings.Add(new(number, h.Title, h.Origin));
            }
        }
        return headings;
    }

    static bool FileError(Exception e) => e is IOException or InvalidDataException
        or ArgumentException or UnauthorizedAccessException or NotSupportedException;

    public static int Run(string[] args)
    {
        if (args is ["-h" or "--help"] || args is not ([_] or [_, "--report", _]))
        {
            Console.WriteLine("RoundTrip outline <project-folder> [--report result.json]");
            return args is ["-h" or "--help"] ? 0 : 2;
        }
        string? report = args.Length == 3 ? args[2] : null;
        if (report != null && !report.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
        {
            Console.Error.WriteLine("Choose a new .json report file.");
            return 2;
        }
        List<NumberedHeading> headings = [];
        List<Include> excluded = [];
        List<Diagnostic> findings = [];
        Dictionary<string, Setting> settings = [];
        int active = 0;
        try
        {
            string root = Path.GetFullPath(args[0]);
            if (!Directory.Exists(root)) throw new InvalidDataException("Choose a project folder containing document.md.");
            var reader = new ProjectReader(root);
            var project = reader.Read();
            headings = Number(reader, project);
            settings = project.Settings;
            excluded = project.Files.Where(f => f.Group == "Excluded").ToList();
            active = project.Files.Count - excluded.Count;
            findings = project.Warnings;
        }
        catch (OutlineError e)
        {
            findings.Add(new("OUT001", "error", e.Origin, e.Message, "Correct the indicated line and retry."));
        }
        catch (Exception e) when (FileError(e))
        {
            findings.Add(new("OUT002", "error", null, e.Message, "Check the project folder, permissions and UTF-8 encoding."));
        }
        bool failed = findings.Any(x => x.Severity == "error");
        if (report != null)
        {
            try
            {
                var result = new
                {
                    formatVersion = 1,
                    operation = "outline",
                    outcome = failed ? "error" : "ok",
                    outputs = new[] { Path.GetFileName(report) },
                    settings,
                    headings,
                    excluded,
                    counts = new { files = active, headings = headings.Count, excluded = excluded.Count },
                    findings
                };
                var data = JsonSerializer.SerializeToUtf8Bytes(result, JsonSerializerOptions.Web);
                using var stream = new FileStream(report, FileMode.CreateNew, FileAccess.Write);
                stream.Write(data);
            }
            catch (Exception e) when (FileError(e))
            {
                Console.Error.WriteLine($"Cannot write report: {e.Message}");
                return 2;
            }
        }
        foreach (var h in headings) Console.WriteLine($"{h.Number} {h.Title}  {h.Origin}");
        foreach (var file in excluded) Console.WriteLine($"Excluded: {file.Path}  {file.Origin}");
        foreach (var (key, item) in settings)
            Console.WriteLine($"{key}: {item.Value}  ({item.Origin?.ToString() ?? "default"})");
        foreach (var f in findings)
        {
            var output = f.Severity == "error" ? Console.Error : Console.Out;
            output.WriteLine($"{f.Severity} {f.Code} {f.Origin}: {f.Message} {f.Fix}");
        }
        if (failed) return 1;
        static string Count(int n, string noun) => $"{n} {noun}{(n == 1 ? "" : "s")}";
        Console.WriteLine($"{Count(active, "file")}, {Count(headings.Count, "heading")}, {excluded.Count} excluded, {Count(findings.Count, "warning")}");
        return 0;
    }
}
