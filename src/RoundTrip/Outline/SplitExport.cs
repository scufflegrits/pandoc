using System.Text.Json;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace RoundTrip.Outline;

sealed class SplitExport(int depth)
{
    readonly Dictionary<string, string> settings = [];
    readonly Dictionary<string, string[]> mappings = [];
    string? coverWarning;
    public void ReadCover(WordprocessingDocument doc, Paragraph front, StyleProfile profile)
    {
        var tags = front.ElementsBefore().Append(front).SelectMany(p => p.Descendants<Tag>())
            .Select(t => t.Val?.Value).ToHashSet();
        if (!tags.Contains("Title"))
        {
            if (profile.Mapped("CoverTitle") is string title)
                mappings.Add("title", ["coverStyle:" + title]);
            if (profile.Mapped("CoverColumnLabels") is string labels)
            {
                mappings.Add("document_number", ["numberColumn:" + labels]);
                mappings.Add("revision", ["revisionColumn:" + labels]);
            }
            var marking = new List<string>();
            foreach (var role in new[] { "HeaderMarking", "FooterMarking", "AlternateFooterMarking" })
                if (profile.Mapped(role) is string style)
                    marking.Add((role == "HeaderMarking" ? "headerStyle:" : "footerStyle:") + style);
            if (marking.Count > 0)
                mappings.Add("marking", marking.ToArray());
            if (mappings.Count != 0)
            {
                try
                {
                    CoverProfile.Check(doc, new(1, "", settings, [], [], [], mappings), settings, extract:true);
                }
                catch (CoverProfile.MarkingConflict)
                {
                    mappings.Remove("marking");
                    settings.Remove("marking");
                    coverWarning = "Conflicting marking values in mapped headers or footers. Review each section in Word and export again before final import.";
                }
            }
            return;
        }
        settings.Add("template", "handbook");
        mappings.Add("title", ["coverTag:Title", "headerTag:Title", "coreTitle"]);
        mappings.Add("document_number", ["coverCell:Document number", "headerTag:Number"]);
        mappings.Add("revision", ["coverTag:Revision", "headerTag:Revision", "property:PilotRevision", "footerField:PilotRevision"]);
        mappings.Add("marking", ["coverTag:Marking", "footerTag:Marking"]);
        if (tags.Contains("CompanyCode"))
            mappings.Add("cage_code", ["coverTag:CompanyCode", "headerTag:CompanyCode"]);
        CoverProfile.Check(doc, new(1, "", settings, [], [], [], mappings), settings, extract:true);
    }

    public void Write(string root, string hash, string[] locked, Queue<string> headings)
    {
        if (coverWarning != null)
            File.AppendAllText(Path.Combine(root, "export-report.md"), "\n- " + coverWarning + "\n");
        string body = Path.Combine(root, "body.md");
        var lines = File.ReadAllLines(body);
        Dictionary<string, string> names = [];
        string media = Path.Combine(root, "media");
        if (Directory.Exists(media))
        {
            string original = media + ".original";
            Directory.Move(media, original);
            Directory.CreateDirectory(media);
            foreach (var path in Directory.GetFiles(original))
            {
                string name = SourceInventory.Digest(path).ToLowerInvariant() + Path.GetExtension(path).ToLowerInvariant();
                names.Add(Path.GetFileName(path), name);
                if (!File.Exists(Path.Combine(media, name))) File.Move(path, Path.Combine(media, name));
                else File.Delete(path);
            }
            Directory.Delete(original);
        }
        int end = Array.IndexOf(lines, "<!-- toc:end -->");
        if (end < 0) throw new InvalidDataException("Missing generated contents boundary.");
        List<string> outline = ["---", "format_version: 1", "mode: normalize"];
        outline.AddRange(settings.Select(s => $"{s.Key}: {JsonSerializer.Serialize(s.Value)}"));
        outline.AddRange(["---", "", "# Chapters", ""]);
        // The appendix title occupies one outline level. At split depth
        // one, give numbered sections their own files only when necessary
        // to keep the deepest local heading within Markdown's six levels.
        int appendixDepth = depth;
        string group = "chapters";
        string? file = null;
        int baseLevel = 0;
        bool landscape = false;
        List<string> section = [];
        void Flush()
        {
            if (file == null) return;
            while (section.Count > 0 && section[^1] == "") section.RemoveAt(section.Count-1);
            File.WriteAllText(Path.Combine(root, file), string.Join("\n", section) + "\n");
            section.Clear();
        }

        for (int i=end+1; i<lines.Length; i++)
        {
            string line=lines[i];
            var h = HeadingIds.Heading.Match(line);
            if (!h.Success)
            {
                if (file == null && string.IsNullOrWhiteSpace(line)) continue;
                if (file == null) throw new InvalidDataException("Move body text under the first chapter before splitting.");
                if (line == "<!-- section:start orientation=landscape -->") landscape = true;
                if (line == "<!-- section:end -->") landscape = false;
                section.Add(Regex.Replace(line, @"(!\[[^\]]*\]\()(?:\./)?media/([^)]+)\)",
                    m => m.Groups[1].Value + "../media/" + names[Uri.UnescapeDataString(m.Groups[2].Value)] + ")"));
                continue;
            }
            if (!headings.TryDequeue(out string? id)) throw new InvalidDataException("Unexpected projected heading: " + line);
            string title = h.Groups[2].Value;
            bool appendix = h.Groups[3].Value == "appendix-title";
            if (appendix && group == "chapters")
            {
                group = "appendices";
                outline.AddRange(["", "# Appendices", ""]);
            }
            int level = h.Groups[1].Length + (group == "appendices" && !appendix ? 1 : 0);
            if (appendix && depth == 1)
                appendixDepth = lines.Skip(i+1)
                    .TakeWhile(l => !Regex.IsMatch(l, @"^# .+ \{appendix-title=[A-Z]\}$"))
                    .Any(l => l.StartsWith("###### ")) ? 2 : 1;
            if (level <= (group == "appendices" ? appendixDepth : depth))
            {
                if (landscape) throw new InvalidDataException($"Split at {title} crosses landscape boundaries. Choose a coarser split.");
                Flush();
                baseLevel = level;
                Directory.CreateDirectory(Path.Combine(root, group));
                string name = Regex.IsMatch(id, "^(con|prn|aux|nul|com[1-9]|lpt[1-9])$", RegexOptions.IgnoreCase)
                    ? "section-" + id : id;
                file = $"{group}/{name}.md";
                ProjectReader.ValidatePath(file, new("body.md", 1));
                if (File.Exists(Path.Combine(root, file))) throw new InvalidDataException("Duplicate section path " + file);
                outline.Add(new string(' ', 2*(level-1)) + $"- [{title}]({file})");
            }
            if (file == null) throw new InvalidDataException("Start with a chapter heading.");
            section.Add(new string('#', level-baseLevel+1) + $" {title} {{#{id}}}");
        }
        Flush();
        if (headings.Count != 0) throw new InvalidDataException("A source heading was lost during projection.");
        File.WriteAllText(Path.Combine(root, "document.md"), string.Join("\n", outline) + "\n");
        File.Delete(body);
        string state = Directory.CreateDirectory(Path.Combine(root, ".roundtrip")).FullName;
        foreach (var name in new[]{"source.docx","source.sha256"})
            File.Move(Path.Combine(root, name), Path.Combine(state, name));
        Validate(root, state, hash, locked);
    }

    void Validate(string root, string state, string hash, string[] locked)
    {
        var reader = new ProjectReader(root);
        var project = reader.Read();
        var modules = ProjectLayout.Read(reader, project).ToList();
        List<SourceSection> sections = [];
        string[] parents = new string[6];
        foreach (var module in modules)
        {
            var f = module.File;
            string[] ids = module.Headings.Select(h =>
                ProjectChecks.Identifier.Match(module.Lines[h.Heading.Origin.Line-1]).Groups[1].Value).ToArray();
            parents[f.Depth] = ids[0];
            var captions = module.Lines.Where(l => ProjectChecks.Caption.IsMatch(l))
                .Select(l => ProjectChecks.Identifier.Match(l).Groups[1].Value).Where(id => id.Length > 0);
            var refs = Regex.Matches(string.Join("\n",module.Lines), @"\]\(#([^)]+)\)").Select(m => m.Groups[1].Value);
            sections.Add(new(ids[0], f.Path, f.Depth == 0 ? null : parents[f.Depth-1], f.Group,
                module.Digest, ids[1..], captions.ToArray(), refs.ToArray()));
        }
        Dictionary<string, Location> images = [];
        List<Change> changes = [];
        var findings = ProjectChecks.Validate(reader, project, modules, root, images, changes);
        var media = images.ToDictionary(x => x.Key, x => SourceInventory.Digest(reader.ResolveFile(x.Key, x.Value)));
        var inventory = new SourceInventory(1, hash, settings, sections.ToArray(), media, locked, mappings);
        File.WriteAllText(Path.Combine(state,"document.map.json"), JsonSerializer.Serialize(inventory,
            new JsonSerializerOptions(JsonSerializerDefaults.Web) { WriteIndented = true }));
        Workflow.Check(new ProjectReader(root), project, modules, root, false, images, changes, findings);
        foreach (var finding in findings)
        {
            string message = $"{finding.Origin}: {finding.Message} {finding.Fix}";
            if (finding.Severity == "error") throw new InvalidDataException(message);
            File.AppendAllText(Path.Combine(root,"export-report.md"), "\n" + message);
        }
    }
}
