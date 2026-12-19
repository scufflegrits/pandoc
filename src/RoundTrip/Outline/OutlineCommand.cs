using System.Text.Json;

namespace RoundTrip.Outline;

record NumberedHeading(string Number, string Title, Location Origin);

static class OutlineCommand
{
    static bool FileError(Exception e) => e is IOException or InvalidDataException
        or System.Text.RegularExpressions.RegexMatchTimeoutException or ArgumentException or UnauthorizedAccessException or NotSupportedException;

    public static int Run(string[] args, bool check)
    {
        string operation = check ? "check" : "outline";
        bool final = check && args is [_, .., "-Final"];
        if (final) args = args[..^1];
        if (args is ["-h" or "--help"] || args is not ([_] or [_, "--report", _]))
        {
            Console.WriteLine($"RoundTrip {operation} <project-folder> [--report result.json]{(check ? " [-Final]" : "")}");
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
        List<Change> changes = [];
        int active = 0;
        try
        {
            string root = Path.GetFullPath(args[0]);
            if (!Directory.Exists(root)) throw new InvalidDataException("Choose a project folder containing document.md.");
            var reader = new ProjectReader(root);
            var project = reader.Read();
            var modules = ProjectLayout.Read(reader, project).ToList();
            headings = modules
                .SelectMany(module => module.Headings)
                .Select(item => new NumberedHeading(item.Number, item.Heading.Title, item.Heading.Origin))
                .ToList();
            settings = project.Settings;
            excluded = project.Files.Where(f => f.Group == "Excluded").ToList();
            active = project.Files.Count - excluded.Count;
            findings.AddRange(project.Warnings);
            if (check)
            {
                Dictionary<string, Location> media = [];
                findings.AddRange(ProjectChecks.Validate(reader, project, modules, root, media, changes));
                Workflow.Check(reader, project, modules, root, final, media, changes, findings);
            }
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
                    operation,
                    final,
                    outcome = failed ? "error" : "ok",
                    outputs = new[] { Path.GetFileName(report) },
                    settings,
                    changes,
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
        foreach (var change in changes.Where(c => c.Kind != "preserved"))
            Console.WriteLine($"{change.Kind}: {change.Target}");
        foreach (var f in findings)
        {
            var output = f.Severity == "error" ? Console.Error : Console.Out;
            string section = f.Section == null ? "" : $" ({f.Section})";
            output.WriteLine($"{f.Severity} {f.Code} {f.Origin}{section}: {f.Message} {f.Fix}");
            foreach (var at in f.Related ?? []) output.WriteLine($"  Related: {at}");
        }
        if (failed) return 1;
        static string Count(int n, string noun) => $"{n} {noun}{(n == 1 ? "" : "s")}";
        Console.WriteLine($"{Count(active, "file")}, {Count(headings.Count, "heading")}, {excluded.Count} excluded, {Count(findings.Count, "warning")}");
        return 0;
    }
}
