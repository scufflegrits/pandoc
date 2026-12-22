using System.Text.RegularExpressions;

namespace RoundTrip.Outline;

record Change(string Kind, string Target, Location? Origin = null,
    string? Before = null, string? After = null, string? From = null, string? To = null, string? Reason = null)
{
    public string Description => $"{Kind} {Target}" +
        (After == null ? "" : $" from '{Before ?? "(unset)"}' to '{After}'");
}

static class Workflow
{
    public static SourceInventory? Check(ProjectReader reader, Project project, List<Module> modules, string root,
        bool final, Dictionary<string, Location> media, List<Change> changes, List<Diagnostic> findings,
        Action<CorporateLogo>? captureLogo = null)
    {
        if (final)
            for (int i = 0; i < findings.Count; i++)
                if (findings[i].Code == "OUT101") findings[i] = findings[i] with { Severity = "error" };
        SourceInventory? map;
        try { map = SourceInventory.Load(reader, root, final); }
        catch (OutlineError e)
        {
            findings.Add(new("SRC001", "error", e.Origin, e.Message, "Restore the matching original snapshot and map."));
            return null;
        }
        CheckMarkers(modules, map?.Locked ?? [], final, findings, changes);
        if (map == null)
        {
            findings.Add(new("SRC002", "warning", new("document.md", 1),
                "Draft only. No source inventory was compared.", "Restore .roundtrip before final validation."));
            return null;
        }

        foreach (var (key, value) in map.Settings)
        {
            if (key is "format_version" or "mode") continue;
            project.Settings.TryAdd(key, new(value, new(".roundtrip/document.map.json", 1)));
        }
        foreach (var (key, setting) in project.Settings)
        {
            if (key is "format_version" or "mode") continue;
            if (!map.Settings.TryGetValue(key, out var old) || old != setting.Value)
                changes.Add(new("edited", key, setting.Origin, old, setting.Value));
            if (key == "corporate_logo")
            {
                if (project.Settings["mode"].Value == "normalize") continue;
                try
                {
                    var logo = CorporateLogo.Read(reader, setting);
                    using var doc = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(
                        reader.ResolveFile(".roundtrip/source.docx", setting.Origin ?? new("document.md", 1)), false);
                    CorporateLogo.Validate(doc);
                    captureLogo?.Invoke(logo);
                }
                catch (Exception e) when (e is IOException or InvalidDataException or ArgumentException
                        or UnauthorizedAccessException or OutlineError or InvalidOperationException)
                {
                    findings.Add(new("META003", "error", setting.Origin, "corporate_logo: " + e.Message,
                        "Use a local PNG or JPEG and a named cover slot, or omit corporate_logo."));
                }
                continue;
            }
            if (map.CoverMappings != null && old != setting.Value &&
                ((!map.CoverMappings.ContainsKey(key) &&
                  !(key=="marking" && map.CoverMappings.Keys.Any(CoverProfile.IsPageKey))) ||
                  string.IsNullOrWhiteSpace(setting.Value)))
                findings.Add(new("META002", "error", setting.Origin,
                    $"Cannot apply blank or unmapped setting {key}.", "Restore the source value or use a mapped nonblank field."));
        }
        foreach (var key in new[] { "title", "document_number", "revision", "marking" })
        {
            var setting = project.Settings.GetValueOrDefault(key);
            if (string.IsNullOrWhiteSpace(setting?.Value))
                findings.Add(new("META001", final ? "error" : "warning", setting?.Origin ?? new("document.md", 1),
                    $"Missing or blank {key}.", "Supply a nonblank value or inherit a valid source value."));
        }

        CompareSections(project, modules, map, changes, final, findings);
        foreach (var (path, at) in media)
        {
            if (!map.Media.TryGetValue(path, out var hash)) changes.Add(new("added", path, at));
            else if (!SourceInventory.Digest(reader.ResolveFile(path, at)).Equals(hash, StringComparison.OrdinalIgnoreCase))
                changes.Add(new("edited", path, at));
        }
        foreach (var path in map.Media.Keys.Except(media.Keys)) changes.Add(new("removed", path));

        if (project.Settings["mode"].Value == "normalize")
            foreach (var c in changes.Where(c => c.Kind is "added" or "removed" or "edited" or "relocated"))
                findings.Add(new("MODE001", "error", c.Origin ?? new("document.md", 1),
                    $"Normalization cannot accept {c.Kind} content or settings ({c.Target}).",
                    "Restore the original or choose mode: restructure for intentional edits."));
        return map;
    }

    static void CheckMarkers(List<Module> modules, string[] locked, bool final,
        List<Diagnostic> findings, List<Change> changes)
    {
        HashSet<string> seen = [];
        foreach (var module in modules)
        {
            Location? start = null;
            void Error(Location at, string token, string fix)
            {
                var heading = module.Headings.LastOrDefault(h => h.Heading.Origin.Line <= at.Line);
                findings.Add(new("MARK001", "error", at, token, fix, heading?.Heading.Title ?? module.File.Label));
            }
            foreach (int index in module.Directives)
            {
                string text = module.Lines[index].Trim();
                var at = new Location(module.File.Path, index + 1);
                if (text.StartsWith("<!-- section:", StringComparison.Ordinal))
                {
                    if (text == "<!-- section:start orientation=landscape -->" && start == null) start = at;
                    else if (text == "<!-- section:end -->" && start != null) start = null;
                    else Error(at, "Unexpected section marker.", "Pair landscape markers within one file without nesting.");
                }
                if (text.StartsWith("<!-- locked:", StringComparison.Ordinal))
                {
                    var m = Regex.Match(text, @"^<!-- locked:(\S+) -->$");
                    string id = m.Groups[1].Value;
                    if (!m.Success || !locked.Contains(id) || !seen.Add(id))
                        Error(at, $"Unknown or duplicate locked marker '{id}'.", "Restore the original marker exactly once.");
                }
            }
            if (start != null) Error(start, "Unclosed landscape section.", "Add <!-- section:end --> in this file.");
        }
        foreach (string id in locked.Except(seen))
        {
            changes.Add(new("unresolved", id));
            findings.Add(new("MARK002", final ? "error" : "warning", new("document.md", 1),
                $"Missing locked marker '{id}'.", "Restore the original marker before final output."));
        }
    }

    static void CompareSections(Project project, List<Module> modules, SourceInventory map,
        List<Change> changes, bool final, List<Diagnostic> findings)
    {
        var original = map.Sections.ToDictionary(s => s.Id);
        var excluded = project.Files.Where(f => f.Group == "Excluded").ToDictionary(f => f.Path);
        var current = new List<(Module Module, string Id, string? Parent)>();
        var ancestors = new Dictionary<int, string>();
        foreach (var module in modules)
        {
            var file = module.File;
            var title = module.Headings[0].Heading;
            string id = ProjectChecks.Identifier.Match(module.Lines[title.Origin.Line - 1]).Groups[1].Value;
            if (id.Length == 0) id = file.Path;
            current.Add((module, id, file.Depth == 0 ? null : ancestors[file.Depth - 1]));
            ancestors[file.Depth] = id;
        }

        var active = current.Select(c => c.Id).ToHashSet();
        var oldOrder = map.Sections.Where(s => active.Contains(s.Id)).Select(s => s.Id).ToArray();
        var newOrder = current.Where(c => original.ContainsKey(c.Id)).Select(c => c.Id).ToArray();
        var moved = oldOrder.Zip(newOrder).Where(pair => pair.First != pair.Second)
            .Select(pair => pair.First).ToHashSet();
        var activePaths = modules.Select(m => m.File.Path).ToHashSet();
        foreach (var source in map.Sections.Where(s => !active.Contains(s.Id)))
        {
            bool omitted = excluded.TryGetValue(source.Path, out var entry);
            var at = entry?.Origin ?? new Location(source.Path, 1);
            bool unexplained = !omitted && !activePaths.Contains(source.Path);
            string kind = unexplained ? "unresolved" : "removed";
            string reason = omitted ? "Explicitly excluded in the outline." :
                unexplained ? "Source section is missing from the outline." : "Section identity changed.";
            foreach (var id in source.Children.Prepend(source.Id))
                changes.Add(new(kind, id, at, From:source.Path, To:omitted ? $"Excluded at {at}" : "absent", Reason:reason));
            if (unexplained && !project.Warnings.Any(w => w.Code == "OUT101" && w.Origin?.File == source.Path))
                findings.Add(new("SRC003", final ? "error" : "warning", at,
                    $"Unaccounted source section '{source.Id}'.", "Restore it or explicitly list it under Excluded."));
        }

        foreach (var (module, id, parent) in current)
        {
            var file = module.File;
            var at = module.Headings[0].Heading.Origin;
            if (!original.TryGetValue(id, out var source))
            {
                changes.Add(new("added", id, at));
                continue;
            }
            bool relocated = source.Parent != parent || source.Group != file.Group ||
                source.Path != file.Path || moved.Contains(id);
            if (relocated) changes.Add(new("relocated", id, file.Origin,
                From:$"{source.Group}/{source.Parent ?? "root"} #{Array.IndexOf(map.Sections, source)+1} ({source.Path})",
                To:$"{file.Group}/{parent ?? "root"} #{current.FindIndex(c => c.Module == module)+1} ({file.Path})"));
            if (!module.Digest.Equals(source.Sha256, StringComparison.OrdinalIgnoreCase))
                changes.Add(new("edited", id, at));
            else if (!relocated) changes.Add(new("preserved", id, at));
        }
    }
}
