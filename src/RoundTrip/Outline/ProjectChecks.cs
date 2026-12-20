using System.Text.RegularExpressions;

namespace RoundTrip.Outline;

static class ProjectChecks
{
    record Target(string Id, string Kind, Location At);
    record Link(string Id, string Label, Location At, string Section);

    static string Slug(string title) =>
        Regex.Replace(title.ToLowerInvariant(), @"[^\p{L}\p{N} _-]", "").Replace(' ', '-');

    internal static readonly Regex Identifier = new(@"\s\{#([^{}\s]+)\}(?:\s+#+)?\s*$");
    internal static readonly Regex Caption = new(@"^ {0,3}(Table|Figure):\s");

    public static List<Diagnostic> Validate(ProjectReader reader, Project project,
        List<Module> modules, string root,
        Dictionary<string, Location>? media = null, List<Change>? changes = null)
    {
        List<Diagnostic> errors = [];
        List<Link> links = [];
        Dictionary<string, Target> bookmarks = new(StringComparer.OrdinalIgnoreCase);
        Dictionary<string, List<Target>> targets = [];
        Dictionary<string, Location> excluded = [];

        void Register(string id, Target target)
        {
            if (id.Length == 0) return;
            if (!targets.TryGetValue(id, out var options)) targets[id] = options = [];
            if (!options.Contains(target)) options.Add(target);
        }

        foreach (var module in modules)
        {
            var headings = module.Headings.ToDictionary(h => h.Heading.Origin.Line, h => h.Heading);
            string folder = Path.GetDirectoryName(Path.Combine(root, module.File.Path))!;
            string section = module.File.Label;
            for (int i = 0; i < module.Lines.Length; i++)
            {
                if (module.Literal[i]) continue;
                var at = new Location(module.File.Path, i + 1);
                string text = module.Lines[i];
                headings.TryGetValue(i + 1, out var heading);
                if (heading != null) section = heading.Title;
                string kind = heading != null ? "Section" : Caption.Match(text).Groups[1].Value;
                if (kind.Length > 0)
                {
                    string id = Identifier.Match(text).Groups[1].Value;
                    var target = new Target(id, kind, at);
                    if (heading != null) Register(Slug(section), target);
                    if (id.Length > 0)
                    {
                        Register(id, target);
                        // Word bookmarks reserve three characters for the Rt_ prefix.
                        string key = id.Replace('-', '_');
                        if (key.Length > 37) key = key[..37];
                        if (!bookmarks.TryAdd(key, target))
                        {
                            var first = bookmarks[key];
                            errors.Add(new("REF001", "error", at,
                                $"ID '{id}' conflicts with '{first.Id}' at {first.At}.",
                                "Assign distinct Word bookmark names and update links.", section, [first.At]));
                        }
                    }
                }
                foreach (Match token in MarkdownAssembly.Tokens.Matches(text))
                {
                    if (token.Groups["id"].Success)
                        links.Add(new(token.Groups["id"].Value, token.Groups["label"].Value, at, section));
                    if (!token.Groups["path"].Success) continue;
                    string raw = token.Groups["path"].Value;
                    try
                    {
                        string path = MarkdownAssembly.ImagePath(raw, folder, root, at);
                        string relative = Path.GetRelativePath(root, path).Replace('\\', '/');
                        reader.ResolveFile(relative, at);
                        media?.TryAdd(relative, at);
                    }
                    catch (Exception e) when (e is OutlineError or ArgumentException or IOException
                                               or UnauthorizedAccessException or NotSupportedException)
                    {
                        errors.Add(new("IMG001", "error", at, $"Image '{raw}': {e.Message}",
                            "Link to an existing project file relative to this module.", section));
                    }
                }
            }
        }

        // Excluded files supply context for missing targets, never active links.
        foreach (var file in project.Files.Where(f => f.Group == "Excluded"))
        {
            string[] lines = reader.ReadModule(file);
            foreach (int i in ProjectLayout.ContentLines(file, lines, new bool[lines.Length]))
            {
                string line = lines[i];
                var title = Regex.Match(line, @"^ {0,3}#{1,6}\s+(.+)$");
                if (!title.Success && !Caption.IsMatch(line)) continue;
                var id = Identifier.Match(line);
                if (id.Success) excluded.TryAdd(id.Groups[1].Value, file.Origin);
                if (title.Success) excluded.TryAdd(Slug(Identifier.Replace(title.Groups[1].Value, "")), file.Origin);
            }
        }

        // A title alias must not hide a real bookmark with the same
        // spelling. Keep ambiguous aliases when there is no explicit ID.
        foreach (var (key, options) in targets)
            if (options.Any(o => o.Id == key))
                options.RemoveAll(o => o.Id != key && o.Id.Length > 0 && o.Kind == "Section");

        foreach (var link in links)
        {
            int before = errors.Count;
            if (!targets.TryGetValue(link.Id, out var options))
            {
                var other = excluded.GetValueOrDefault(link.Id);
                string reason = other == null ? "Missing target" : $"Target excluded at {other}:";
                errors.Add(new("REF002", "error", link.At, $"{reason} '{link.Id}'.",
                    "Correct the link or include the target in the outline.", link.Section,
                    other == null ? [] : [other]));
            }
            else if (options.Count > 1)
                errors.Add(new("REF003", "error", link.At, $"Ambiguous target '{link.Id}'.",
                    "Use a unique explicit ID.", link.Section, options.Select(o => o.At).ToArray()));
            else if (link.Label is "Section" or "Table" or "Figure" && link.Label != options[0].Kind)
                errors.Add(new("REF004", "error", link.At,
                    $"'{link.Id}' identifies a {options[0].Kind}, not a {link.Label}.",
                    "Correct the link label or target.", link.Section, [options[0].At]));
            if (errors.Count > before) changes?.Add(new("unresolved", link.Id, link.At));
        }
        return errors;
    }
}
