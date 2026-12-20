using System.Security.Cryptography;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Blip = DocumentFormat.OpenXml.Drawing.Blip;

namespace RoundTrip.Outline;

// Walk the saved package in authored order. Unsupported blocks fail closed.
static class WordVerification
{
    public static void Check(MainDocumentPart main, List<BodyLine> lines, List<WordHeading> headings, StyleProfile profile,
        Dictionary<string,string> media, Dictionary<string,string> originalRefs, List<Change> changes,
        Dictionary<string,string> protectedBlocks)
    {
        var body = main.Document.Body!;
        var front = body.Elements<Paragraph>().Last(p => p.Descendants<PageNumberType>()
            .Any(n => n.Format?.Value == NumberFormatValues.LowerRoman));
        var source = body.ChildElements
            .SkipWhile(x => x != front).Skip(1).Where(x => x is not SectionProperties).ToArray();
        var structural = new HashSet<DocumentFormat.OpenXml.OpenXmlElement>();
        foreach(var end in source.OfType<BookmarkEnd>())
        {
            if(BodyBookmark.Read(body,source,end)?.Boundary is not {} boundary) continue;
            structural.Add(boundary.Blank);
            structural.Add(boundary.Break);
        }
        var blocks = new Queue<DocumentFormat.OpenXml.OpenXmlElement>(source.Where(x=>x is not BookmarkEnd && !structural.Contains(x)));
        string Key(string id) => "Rt_" + id.Replace('-', '_');
        var bookmarks = blocks.SelectMany(b => b.Descendants<BookmarkStart>())
            .ToDictionary(b => b.Name!.Value!, b => b.Parent);
        int heading = 0;
        string? tableId = null;
        for (int i = 0; i < lines.Count; i++)
        {
            string text = lines[i].Text.Trim();
            if (text.Length == 0) continue;
            var at = lines[i].Origin!;
            void Require(bool ok, string item)
            {
                if (ok) return;
                changes.Add(new("unresolved", item, at));
                throw new InvalidDataException($"{at}: staged Word content differs at {item}.");
            }
            var marker = Regex.Match(text, @"^<!-- locked:(\S+) -->$");
            if (marker.Success)
            {
                string id = marker.Groups[1].Value;
                Require(blocks.Count > 0 && protectedBlocks.TryGetValue(id, out var digest) &&
                    Locked.Fingerprint(main, blocks.Dequeue()) == digest, id);
                changes.Add(new("preserved", id, at));
                tableId = null;
                continue;
            }
            if (text == "<!-- no caption -->")
            {
                Require(tableId == null && blocks.TryPeek(out var nextTable) && nextTable is Table &&
                    lines.Skip(i+1).FirstOrDefault(l=>l.Text.Trim().Length>0)?.Text.TrimStart().StartsWith('|') == true,
                    "uncaptioned table");
                continue;
            }
            if (text.StartsWith('|'))
            {
                string id = tableId ?? "table";
                Require(blocks.TryPeek(out var next) && next is Table, id);
                var table = (Table)blocks.Dequeue();
                var rows = table.Elements<TableRow>().ToArray();
                int row = 0;
                for (; i < lines.Count && lines[i].Text.TrimStart().StartsWith('|'); i++)
                {
                    var cells = lines[i].Text.Trim().Trim('|').Split('|', StringSplitOptions.TrimEntries);
                    if (cells.All(c => Regex.IsMatch(c, @"^:?-+:?$"))) continue;
                    Require(row < rows.Length && cells.SequenceEqual(rows[row++].Elements<TableCell>()
                        .Select(c => c.InnerText)), id);
                }
                Require(row == rows.Length, id);
                i--;
                tableId = null;
                continue;
            }
            Require(blocks.TryPeek(out var block) && block is Paragraph, "paragraph");
            var p = (Paragraph)blocks.Dequeue();
            if (text.StartsWith('#'))
            {
                var h = headings[heading++];
                string value = h.Style == "SupplementTitle" ? $"Appendix {h.Number[0]} – {h.Title}" : h.Title;
                Require(p.ParagraphProperties?.ParagraphStyleId?.Val?.Value == profile.Actual(h.Style) &&
                    p.InnerText == value && bookmarks.GetValueOrDefault(Key(h.Id)) == p, h.Id);
            }
            else if (text.StartsWith("!["))
            {
                string path = Uri.UnescapeDataString(MarkdownAssembly.Tokens.Match(text).Groups["path"].Value);
                var blip = p.Descendants<Blip>().Single();
                using var input = main.GetPartById(blip.Embed!.Value!).GetStream(FileMode.Open,FileAccess.Read);
                Require(media.GetValueOrDefault(path) == Convert.ToHexString(SHA256.HashData(input)), path);
            }
            else if (ProjectChecks.Caption.IsMatch(text))
            {
                string id = ProjectChecks.Identifier.Match(text).Groups[1].Value;
                string kind = text.Split(':')[0];
                if (kind == "Table") tableId = id;
                string title = ProjectChecks.Identifier.Replace(text, "")[(kind.Length+1)..].Trim();
                Require(bookmarks.GetValueOrDefault(Key(id)) == p && p.InnerText.EndsWith("  "+title, StringComparison.Ordinal)
                    && p.Elements<SimpleField>().Any(f => f.Instruction?.Value?.TrimStart().StartsWith("SEQ "+kind+" ") == true), id);
            }
            else
            {
                var fields = new Queue<SimpleField>(p.Elements<SimpleField>());
                string expected = MarkdownAssembly.Tokens.Replace(text, m =>
                {
                    if (!m.Groups["id"].Success) return m.Value;
                    string id = m.Groups["id"].Value;
                    string key = Key(id);
                    Require(fields.Count > 0 && bookmarks.ContainsKey(key), id);
                    var field = fields.Dequeue();
                    Require(Regex.IsMatch(field.Instruction?.Value ?? "", @"^\s*REF\s+"+Regex.Escape(key)+@"(\s|$)"), id);
                    if (originalRefs.TryGetValue(key[3..], out var old) && field.InnerText != old)
                        changes.Add(new("corrected", id, at));
                    return (m.Groups["label"].Value == "Section" ? "Section " : "") + field.InnerText;
                });
                CheckInline(main, p, expected, Require);
                Require(fields.Count == 0, "unexpected field");
            }
        }
        if (blocks.Count != 0 || heading != headings.Count)
            throw new InvalidDataException("Unexpected staged Word blocks or missing headings.");
    }

    static void CheckInline(MainDocumentPart main, Paragraph p, string markdown, Action<bool,string> require)
    {
        var item = Regex.Match(markdown, @"^(?:([-+*])|[0-9]+[.)])\s+");
        var num = p.ParagraphProperties?.NumberingProperties;
        if (item.Success)
        {
            var numbering = main.NumberingDefinitionsPart!.Numbering!;
            var instance = numbering.Elements<NumberingInstance>()
                .SingleOrDefault(n => n.NumberID?.Value == num?.NumberingId?.Val?.Value);
            var id = instance?.AbstractNumId?.Val?.Value;
            var level = numbering.Elements<AbstractNum>().SingleOrDefault(n => n.AbstractNumberId?.Value == id)?
                .Elements<Level>().SingleOrDefault(l => l.LevelIndex?.Value == (num?.NumberingLevelReference?.Val?.Value ?? 0));
            var expected = item.Groups[1].Success ? NumberFormatValues.Bullet : NumberFormatValues.Decimal;
            require(level?.NumberingFormat?.Val?.Value == expected, "list numbering");
            markdown = markdown[item.Length..];
        }
        else require(num == null, "unexpected numbering");

        // Compare formatting by character range so run splitting cannot hide lost emphasis.
        var plain = new System.Text.StringBuilder();
        List<(int Start, int End, bool Bold)> spans = [];
        int previous = 0;
        foreach (Match m in Regex.Matches(markdown, @"(?<!\*)\*\*([^*]+)\*\*(?!\*)|(?<!\*)\*([^*]+)\*(?!\*)"))
        {
            plain.Append(markdown, previous, m.Index - previous);
            int start = plain.Length;
            plain.Append(m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value);
            spans.Add((start, plain.Length, m.Groups[1].Success));
            previous = m.Index + m.Length;
        }
        plain.Append(markdown, previous, markdown.Length - previous);
        require(p.InnerText == plain.ToString(), "paragraph text");
        if (spans.Count == 0) return;
        int offset = 0;
        foreach (var run in p.Descendants<Run>())
        {
            int end = offset + run.InnerText.Length;
            foreach (var span in spans.Where(s => s.Start < end && s.End > offset))
            {
                OnOffType? property = span.Bold ? run.RunProperties?.Bold : run.RunProperties?.Italic;
                require(property != null && property.Val?.Value != false, "inline emphasis");
            }
            offset = end;
        }
    }
}
