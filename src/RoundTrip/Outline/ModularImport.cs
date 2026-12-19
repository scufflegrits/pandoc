using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace RoundTrip.Outline;

record WordHeading(string Title, string Id, string Number, string Style);

sealed class ModularImport(string root, string output)
{
    readonly List<Change> changes = [];
    readonly List<Diagnostic> findings = [];
    readonly string report = Path.ChangeExtension(output, ".report.md");
    readonly Dictionary<string,string> originalRefs = [];
    readonly Dictionary<string,string> media = [];
    Project project = null!;
    SourceInventory source = null!;
    List<BodyLine> lines = [];
    bool canReport;
    string stageName = "project validation";
    string pandoc = "unavailable";
    public List<WordHeading> Headings { get; } = [];

    public void Prepare(string temp, bool final)
    {
        string parent = Path.GetDirectoryName(output)!;
        if (!Directory.Exists(parent) || Path.GetRelativePath(root, output)
                .Split(Path.DirectorySeparatorChar)[0].Equals(".roundtrip", StringComparison.OrdinalIgnoreCase))
            throw new IOException("Choose an existing output folder outside the source snapshot.");
        if (!output.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
            File.Exists(output) || Directory.Exists(output) || File.Exists(report) || Directory.Exists(report))
            throw new IOException("Choose a new .docx and an unused .report.md destination.");
        canReport = true;
        if (File.Exists(Path.Combine(root, "body.md")))
            throw new InvalidDataException("Ambiguous project: found both document.md and body.md.");
        var reader = new ProjectReader(root);
        project = reader.Read();
        var modules = ProjectLayout.Read(reader, project).ToList();
        findings.AddRange(project.Warnings);
        Dictionary<string, Location> images = [];
        findings.AddRange(ProjectChecks.Validate(reader, project, modules, root, images, changes));
        var inventory = Workflow.Check(reader, project, modules, root, final, images, changes, findings);
        var errors = findings.Where(f => f.Severity == "error").ToList();
        if (errors.Count != 0)
            throw new InvalidDataException(string.Join(Environment.NewLine, errors.Select(e => $"{e.Origin}: {e.Message} {e.Fix}")));
        source = inventory ?? throw new InvalidDataException("Import requires the original .roundtrip snapshot and map.");
        string copy = Path.Combine(temp, "source.docx");
        File.Copy(reader.ResolveFile(".roundtrip/source.docx", new("document.md",1)), copy);
        if (!SourceInventory.Digest(copy).Equals(source.SourceSha256, StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("The source changed during import.");
        foreach (var (file, at) in images)
            media[file] = SourceInventory.Digest(reader.ResolveFile(file, at));

        foreach (var module in modules)
        foreach (var item in module.Headings)
        {
            var h = item.Heading;
            string raw = module.Lines[h.Origin.Line - 1];
            string id = ProjectChecks.Identifier.Match(raw).Groups[1].Value;
            if (id.Length == 0)
                id = Regex.Replace(h.Title.ToLowerInvariant(), @"[^\p{L}\p{N} _-]", "").Replace(' ', '-');
            string style = module.File.Group != "Appendices" ? "Heading"+h.Level :
                h.Level == 1 ? "SupplementTitle" : $"Supplement{item.Number[0]}Level{h.Level-1}";
            Headings.Add(new(h.Title, id, item.Number, style));
        }
        lines = MarkdownAssembly.Lines(modules, root, root).ToList();
        File.WriteAllLines(Path.Combine(temp, "body.md"), lines.Select(l => l.Text));
        stageName = "Word reconstruction";
        var info = new System.Diagnostics.ProcessStartInfo(Environment.GetEnvironmentVariable("PANDOC") ?? "pandoc", "--version")
            { UseShellExecute = false, RedirectStandardOutput = true };
        using var proc = System.Diagnostics.Process.Start(info)!;
        var version = proc.StandardOutput.ReadToEndAsync();
        if (!proc.WaitForExit(5000)) proc.Kill(true);
        else if (proc.ExitCode == 0) pandoc = version.GetAwaiter().GetResult().Split('\n')[0].Trim();
    }

    Dictionary<string,string> protectedBlocks = [];

    public void CaptureLocked(Locked locked, MainDocumentPart main)
    {
        if (!locked.Keys.ToHashSet().SetEquals(source.Locked))
            throw new InvalidDataException("The locked identities in the source map do not match the snapshot.");
        protectedBlocks = locked.Inventory(main);
    }

    public void ApplyCover(WordprocessingDocument doc, Body body, Paragraph front)
    {
        foreach (var field in body.Descendants<SimpleField>())
        {
            var match = Regex.Match(field.Instruction?.Value ?? "", @"^\s*REF\s+Rt_(\w+)");
            if (match.Success) originalRefs[match.Groups[1].Value] = field.InnerText;
        }
        if (source.CoverMappings != null)
        {
            CoverProfile.Check(doc, source, source.Settings, project.Settings);
            return;
        }
        var cover = body.Elements<Paragraph>().TakeWhile(p => p != front).Append(front).ToList();
        var edits = new Dictionary<Text,string>();
        foreach (var (key, setting) in project.Settings)
        {
            if (key is "mode" or "format_version") continue;
            if (source.Settings.TryGetValue(key, out var old) && old == setting.Value) continue;
            if (key is not ("title" or "document_number" or "revision" or "marking" or "cage_code") ||
                string.IsNullOrWhiteSpace(old) || string.IsNullOrWhiteSpace(setting.Value))
                throw new InvalidDataException($"Cannot apply cover setting {key}.");
            var matches = cover.Where(p => p.InnerText == old ||
                (key == "cage_code" && p.InnerText.EndsWith(old, StringComparison.Ordinal) &&
                 Regex.IsMatch(p.InnerText[..^old.Length], @"(?i)^CAGE(?: +Code)? *: *$"))).ToList();
            if (matches.Count != 1 || matches[0].Descendants<Text>().Count() != 1 ||
                !edits.TryAdd(matches[0].Descendants<Text>().Single(), matches[0].InnerText[..^old.Length] + setting.Value))
                throw new InvalidDataException($"Cannot identify a unique plain cover value for {key}.");
        }
        foreach (var (node, value) in edits) node.Text = value;
    }

    public void Publish(string scratch)
    {
        string stage = Path.Combine(Path.GetDirectoryName(output)!, $".roundtrip-{Guid.NewGuid():N}.tmp");
        stageName = "staged Word verification";
        using var input = File.OpenRead(scratch);
        var staged = new FileStream(stage, FileMode.CreateNew, FileAccess.Write);
        try
        {
            using (staged) input.CopyTo(staged);
            using (var doc = WordprocessingDocument.Open(stage, false))
            {
                if (source.CoverMappings != null)
                    CoverProfile.Check(doc, source, project.Settings.ToDictionary(x => x.Key, x => x.Value.Value));
                WordVerification.Check(doc.MainDocumentPart!, lines, Headings, media, originalRefs, changes, protectedBlocks);
            }
            stageName = "publication";
            using var stream = new FileStream(report, FileMode.CreateNew, FileAccess.Write);
            canReport = false;
            try
            {
                WriteReport(stream, "Published", null);
                File.Move(stage, output, false);
            }
            catch (Exception e)
            {
                stream.SetLength(0);
                stream.Position = 0;
                WriteReport(stream, "Blocked", e.Message);
                throw;
            }
        }
        finally { File.Delete(stage); }
    }

    public void ReportFailure(Exception error)
    {
        if (!canReport) return;
        try
        {
            using var stream = new FileStream(report, FileMode.CreateNew, FileAccess.Write);
            WriteReport(stream, "Blocked", error.Message);
        }
        catch (Exception e) { Console.Error.WriteLine($"Cannot write report: {e.Message}"); }
    }

    void WriteReport(Stream stream, string outcome, string? error)
    {
        using var writer = new StreamWriter(stream, leaveOpen:true);
        writer.WriteLine($"# Word import — {outcome}");
        writer.WriteLine();
        writer.WriteLine($"Stage: {stageName}  ");
        writer.WriteLine($"Build: {typeof(ModularImport).Assembly.ManifestModule.ModuleVersionId}  ");
        writer.WriteLine($"Runtime: {Environment.OSVersion}, {pandoc}  ");
        writer.WriteLine($"Template: {project?.Settings.GetValueOrDefault("template")?.Value ?? "unavailable"} (version unavailable)  ");
        writer.WriteLine($"Project format: {project?.Settings.GetValueOrDefault("format_version")?.Value ?? "unknown"}  ");
        writer.WriteLine($"Mode: {project?.Settings["mode"].Value ?? "unknown"}");
        writer.WriteLine($"Source SHA-256: {source?.SourceSha256 ?? "unverified"}");
        writer.WriteLine("Word field refresh and pagination pending.");
        writer.WriteLine();
        foreach (var c in changes) writer.WriteLine($"- {c.Description} {c.Origin}");
        foreach (var f in findings) writer.WriteLine($"- {f.Code} {f.Origin} {f.Message} {f.Fix}");
        if (error != null) writer.WriteLine(error);
    }
}
