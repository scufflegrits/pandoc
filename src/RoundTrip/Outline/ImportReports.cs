using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace RoundTrip.Outline;

sealed partial class ModularImport
{
    readonly List<Mutex> locks = [];
    List<Heading> sections = [];
    bool published, isFinal;
    string? json;

    void CheckDestinations()
    {
        json = jsonPath == null ? null : Path.GetFullPath(jsonPath);
        if (!output.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
            (json != null && !json.EndsWith(".json", StringComparison.OrdinalIgnoreCase)))
            throw new IOException("Choose a new .docx and an unused .json report name.");
        foreach (string path in json == null ? new[] { output, report } : new[] { output, report, json })
        {
            string parent = Path.GetDirectoryName(path)!;
            if (!Directory.Exists(parent) || Path.GetRelativePath(root, path)
                    .Split(Path.DirectorySeparatorChar)[0].Equals(".roundtrip", StringComparison.OrdinalIgnoreCase))
                throw new IOException($"Choose an existing output folder outside the source snapshot for {path}.");
            string name = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
                Encoding.UTF8.GetBytes(path.ToUpperInvariant())));
            var gate = new Mutex(false, "RoundTrip-"+name);
            bool acquired;
            try { acquired = gate.WaitOne(0); }
            catch (AbandonedMutexException) { acquired = true; }
            if (!acquired)
            {
                gate.Dispose();
                throw new IOException($"Another import is writing {path}. Choose another name.");
            }
            locks.Add(gate);
            if (File.Exists(path) || Directory.Exists(path))
                throw new IOException($"Destination already exists: {path}. Close it and choose a new name.");
        }
    }

    public void Dispose()
    {
        foreach (var gate in locks)
        {
            gate.ReleaseMutex();
            gate.Dispose();
        }
    }

    // Every file gets its own sibling stage. Never expose a success report
    // until the verified document has been moved into place without replacement.
    sealed class Reports : IDisposable
    {
        readonly List<(string Temp, string Path)> files = [];
        public void Add(string path, string content)
        {
            var temp = Path.Combine(Path.GetDirectoryName(path)!, $".roundtrip-{Guid.NewGuid():N}.tmp");
            using var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write);
            files.Add((temp, path));
            stream.Write(Encoding.UTF8.GetBytes(content));
            stream.Flush(true);
        }
        public void Publish()
        {
            foreach (var f in files) File.Move(f.Temp, f.Path, false);
        }
        public void Dispose()
        {
            foreach (var f in files) File.Delete(f.Temp);
        }
    }

    string? Section(Location? at) => at == null ? null :
        sections.LastOrDefault(h => h.Origin.File == at.File && h.Origin.Line <= at.Line)?.Title;

    Diagnostic Detail(string code, string severity, string message, string fix, Location? origin = null)
    {
        var match = Regex.Match(message, @"^Line (\d+): (.*)$");
        if (match.Success && int.TryParse(match.Groups[1].Value, out var line) && line > 0 && line <= lines.Count)
        {
            origin = lines[line-1].Origin;
            message = match.Groups[2].Value;
        }
        return new(code, severity, origin, message, fix, Section(origin));
    }

    public void DraftWarning(string warning)
    {
        var item = Detail("IMP101", isFinal ? "error" : "warning", warning,
            "Resolve the draft warning in the indicated module before final import.");
        findings.Add(item);
        Console.Error.WriteLine($"{item.Origin} {item.Section}: {item.Message}");
    }

    public void ReportFailure(Exception error)
    {
        if (!canReport) return;
        if (published)
        {
            Console.Error.WriteLine($"The verified DOCX was published at {output}, but report publication failed. Check {report}.");
            return;
        }
        if (!findings.Any(f => f.Severity == "error"))
        {
            var at = (error as OutlineError)?.Origin ?? changes.LastOrDefault(c => c.Kind == "unresolved")?.Origin;
            string fix = error is IOException or UnauthorizedAccessException
                ? "Check available space and permissions. Choose a writable folder and unused names."
                : "Correct the indicated project content and retry. Keep the original snapshot intact.";
            string detail = error.Message.Replace(root+Path.DirectorySeparatorChar, "")
                .Replace(Path.GetDirectoryName(output)!+Path.DirectorySeparatorChar, "");
            var item = Detail("IMP001", "error", detail, fix, at);
            findings.Add(item);
            Console.Error.WriteLine($"{item.Origin} {item.Section}: {item.Message} {fix}");
        }
        try
        {
            using var reports = StageReports(false);
            reports.Publish();
        }
        catch (Exception e) { Console.Error.WriteLine($"Cannot write report {report}: {e.Message}"); }
    }

    Reports StageReports(bool success)
    {
        var files = new Reports();
        try
        {
            var entries = changes.Select(c => new
            {
                c.Kind, c.Target, c.Origin, c.Before, c.After,
                from = c.From ?? (c.Kind == "added" ? "absent" : c.Before != null ? "source settings" : c.Origin?.ToString() ?? c.Target),
                to = c.To ?? (c.Kind == "removed" ? "absent" : c.Origin?.ToString() ?? c.Target),
                severity = c.Kind == "unresolved" ? (success ? "warning" : "error") :
                    (project?.Settings["mode"].Value == "normalize" && c.Kind is "edited" or "relocated" or "added" or "removed") ? "error" : "info",
                reason = c.Reason ?? c.Kind switch
                {
                    "preserved" => "Matches the source inventory.",
                    "corrected" => "Refreshed the displayed value for the same reference target.",
                    "added" => "New in the active project.",
                    "edited" => c.After != null ? "Changed frontmatter setting." : "Content digest changed.",
                    "removed" => "No longer used by the active project.",
                    "relocated" => "Outline order, group, parent or path changed.",
                    _ => "Target or protected content could not be verified."
                },
                c.Description
            }).ToArray();
            var metadata = new Dictionary<string,string>
            {
                ["Stage"] = stageName,
                ["RoundTrip"] = typeof(ModularImport).Assembly.GetName().Version?.ToString() ?? "unavailable",
                ["Build"] = typeof(ModularImport).Assembly.ManifestModule.ModuleVersionId.ToString(),
                ["Operating system"] = Environment.OSVersion.ToString(),
                ["Pandoc"] = pandoc,
                ["Template"] = project?.Settings.GetValueOrDefault("template")?.Value ?? "unavailable",
                ["Template version"] = "unavailable",
                ["Project format"] = project?.Settings.GetValueOrDefault("format_version")?.Value ?? "unavailable",
                ["Mode"] = project?.Settings.GetValueOrDefault("mode")?.Value ?? "unavailable",
                ["Validation"] = isFinal ? "final" : "draft",
                ["Source SHA-256"] = source?.SourceSha256 ?? "unverified",
                ["Word"] = "not run. Field refresh and pagination pending."
            };
            var md = new StringBuilder().AppendLine(success ? "# Word import — Published" : "# Word import — Blocked");
            md.AppendLine();
            foreach (var (key,value) in metadata) md.AppendLine($"- {key}: {value}");
            md.AppendLine().AppendLine(success ? "## Verified changes" : "## Proposed changes").AppendLine();
            md.AppendLine($"Preserved items: {entries.Count(c => c.Kind == "preserved")}").AppendLine();
            foreach (var c in entries)
                md.AppendLine($"- [{c.severity}] {c.Description} — {c.from} → {c.to}. {c.reason}");
            md.AppendLine().AppendLine("## Findings").AppendLine();
            if (findings.Count == 0) md.AppendLine("No findings.");
            foreach (var f in findings)
            {
                md.AppendLine($"- [{f.Severity}] {f.Code} {f.Origin} {f.Section} — {f.Message} {f.Fix}");
                foreach (var at in f.Related ?? []) md.AppendLine($"  - Related: {at}");
            }
            files.Add(report, md.ToString());
            if (json != null)
            {
                List<string> outputs = [Path.GetFileName(report), Path.GetFileName(json)];
                if (success) outputs.Insert(0, Path.GetFileName(output));
                files.Add(json, JsonSerializer.Serialize(new
                {
                    formatVersion = 1, operation = "import", outcome = success ? "ok" : "error",
                    outputs, metadata, changes = entries, findings
                }, JsonSerializerOptions.Web));
            }
            return files;
        }
        catch { files.Dispose(); throw; }
    }
}
