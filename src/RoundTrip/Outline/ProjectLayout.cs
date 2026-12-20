using System.Text.RegularExpressions;

namespace RoundTrip.Outline;

record Heading(int Level, string Title, Location Origin);
record ResolvedHeading(Heading Heading, string Number);
record Module(Include File, string[] Lines, bool[] Literal, List<ResolvedHeading> Headings,
    string Digest, List<int> Directives);

// Preview and assembly must use the same title, level and appendix decisions.
static class ProjectLayout
{
    public static IEnumerable<int> ContentLines(Include file, string[] lines, bool[] literal, List<int>? directives = null)
    {
        int comment = 0, fence = 0;
        string delimiter = "";
        for (int i = 0; i < lines.Length; i++)
        {
            string line = lines[i].TrimEnd();
            if (line.Length == 0) continue;
            if (fence != 0)
            {
                literal[i] = true;
                var end = line.TrimStart();
                if (line.Length - end.Length <= 3 && end.Length >= delimiter.Length && end.All(c => c == delimiter[0]))
                    fence = 0;
                continue;
            }
            if (comment != 0 || line.TrimStart().StartsWith("<!--", StringComparison.Ordinal))
            {
                literal[i] = true;
                if (comment == 0)
                {
                    directives?.Add(i);
                    comment = i + 1;
                }
                if (line.Contains("-->")) comment = 0;
                continue;
            }
            var code = Regex.Match(line, @"^ {0,3}(`{3,}|~{3,})");
            if (code.Success)
            {
                literal[i] = true;
                delimiter = code.Groups[1].Value;
                fence = i + 1;
                if (file.Group != "Excluded") yield return i;
                continue;
            }
            yield return i;
        }
        if (file.Group == "Excluded") yield break;
        if (comment != 0) throw new Location(file.Path, comment).Error("Unclosed comment.");
        if (fence != 0) throw new Location(file.Path, fence).Error("Unclosed code fence.");
    }

    static IEnumerable<Heading> Headings(Include file, string[] lines, bool[] literal, List<int> directives)
    {
        int previous = 0;
        foreach (int i in ContentLines(file, lines, literal, directives))
        {
            var at = new Location(file.Path, i + 1);
            string line = lines[i].TrimEnd();
            var match = Regex.Match(line, @"^ {0,3}(#{1,6})[ \t]+(.+)$");
            if (previous == 0 && (!match.Success || match.Groups[1].Length != 1))
                throw at.Error("Start the file with one # heading.");
            if (literal[i]) continue;
            if (!match.Success)
            {
                if (Regex.IsMatch(line, @"^ {0,3}#+(?:\s|$)")) throw at.Error("Use a nonempty heading at level 1 through 6.");
                continue;
            }
            int level = match.Groups[1].Length;
            if (previous != 0 && level == 1) throw at.Error("Only one # title is allowed per file.");
            if (level > previous + 1 || level + file.Depth > (file.Group == "Appendices" ? 7 : 6))
                throw at.Error($"Invalid heading level after nesting at {file.Origin}. Use consecutive levels up to 6 within a chapter or below an appendix title.");
            previous = level;
            string title = Regex.Replace(match.Groups[2].Value.Trim(), @"\s+#+$", "");
            title = Regex.Replace(title, @"(?:^|\s+)\{#[^{}\s]+\}$", "");
            if (title.Length == 0) throw at.Error("A heading needs a title.");
            yield return new(level + file.Depth, title, at);
        }
        if (previous == 0) throw new Location(file.Path, 1).Error("Missing # title.");
    }

    public static IEnumerable<Module> Read(ProjectReader reader, Project project)
    {
        int[] counts = new int[7];
        string? current = null;
        foreach (var file in project.Files)
        {
            if (file.Group == "Excluded") continue;
            if (current != file.Group)
            {
                Array.Clear(counts);
                current = file.Group;
            }
            string text = reader.ReadText(file);
            var lines = text.Split('\n');
            if (text.EndsWith('\n')) lines = lines[..^1];
            List<int> directives = [];
            string digest = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(
                System.Text.Encoding.UTF8.GetBytes(text)));
            var literal = new bool[lines.Length];
            var headings = new List<ResolvedHeading>();
            foreach (var h in Headings(file, lines, literal, directives))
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
                headings.Add(new(h, number));
            }
            yield return new(file, lines, literal, headings, digest, directives);
        }
    }
}
