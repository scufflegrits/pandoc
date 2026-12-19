using System.Text.RegularExpressions;

namespace RoundTrip.Outline;

record BodyLine(string Text, Location? Origin);

static class MarkdownAssembly
{
    // Keep original locations for validation. Only a generated separator has no source.
    public static IEnumerable<BodyLine> Lines(IEnumerable<Module> modules, string root, string destination)
    {
        bool first = true;
        foreach (var module in modules)
        {
            if (!first) yield return new("", null);
            first = false;
            var headings = module.Headings.ToDictionary(h => h.Heading.Origin.Line);
            string folder = Path.GetDirectoryName(Path.Combine(root, module.File.Path))!;
            int start = 0, end = module.Lines.Length;
            while (start < end && string.IsNullOrWhiteSpace(module.Lines[start])) start++;
            while (end > 0 && string.IsNullOrWhiteSpace(module.Lines[end - 1])) end--;
            for (int i = start; i < end; i++)
            {
                string text = module.Lines[i];
                var at = new Location(module.File.Path, i + 1);
                if (headings.TryGetValue(i + 1, out var item))
                    text = RenderHeading(text, item, module.File.Group == "Appendices");
                if (!module.Literal[i] && text.Contains("![", StringComparison.Ordinal))
                    text = RebaseImages(text, folder, root, destination, at);
                yield return new(text, at);
            }
        }
    }

    static string RenderHeading(string text, ResolvedHeading item, bool appendix)
    {
        int level = item.Heading.Level;
        if (appendix && level <= 2)
        {
            string marker = level == 1 ? "appendix-title" : "appendix";
            return $"# {item.Heading.Title} {{{marker}={item.Number[0]}}}";
        }
        // Appendix sections are H1 in the existing single-file format.
        string hashes = new('#', appendix ? level - 1 : level);
        return Regex.Replace(text, @"^ {0,3}#+", hashes);
    }

    // Leave inline code spans alone. Image files remain in the project.
    internal static readonly Regex Tokens = new(
        @"<!--.*?-->|(?<ticks>`+)[^`]*?\k<ticks>|(?<!\\)!\[[^\]]*\]\((?<path>[^()\s]+)\)|(?<![!\\])\[(?<label>[^\]]*)\]\(#(?<id>[^()\s]+)\)",
        RegexOptions.None, TimeSpan.FromSeconds(1));

    internal static string ImagePath(string raw, string folder, string root, Location at)
    {
        string decoded = Uri.UnescapeDataString(raw);
        if (decoded.Contains(':') || decoded.Contains('\\') || Path.IsPathRooted(decoded))
            throw at.Error($"Expected a local project image: {raw}");
        string source = Path.GetFullPath(decoded, folder);
        string relative = Path.GetRelativePath(root, source);
        if (relative == ".." || relative.StartsWith(".." + Path.DirectorySeparatorChar, StringComparison.Ordinal))
            throw at.Error($"Image outside project: {raw}");
        return source;
    }

    static string RebaseImages(string text, string folder, string root, string destination, Location at)
    {
        return Tokens.Replace(text, match =>
        {
            var part = match.Groups["path"];
            if (!part.Success) return match.Value;
            string source = ImagePath(part.Value, folder, root, at);
            string path = Path.GetRelativePath(destination, source);
            if (Path.IsPathRooted(path)) throw at.Error("Choose an output location on the same drive as the media.");
            string link = string.Join("/", path.Split(Path.DirectorySeparatorChar).Select(Uri.EscapeDataString));
            return match.Value[..(part.Index - match.Index)] + link + ")";
        });
    }
}
