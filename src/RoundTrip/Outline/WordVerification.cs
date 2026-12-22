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
        // Word cannot attach a section break to a table. Sections.Rebuild
        // inserts a properties-only paragraph immediately before the appendix.
        for(int i=1;i+1<source.Length;i++)
            if(source[i-1] is Table && source[i] is Paragraph spacer && spacer.ChildElements.Count==1 &&
               spacer.ParagraphProperties is {SectionProperties:not null} props && props.ChildElements.Count==1 &&
               source[i+1] is Paragraph title &&
               title.ParagraphProperties?.ParagraphStyleId?.Val?.Value==profile.Actual("SupplementTitle"))
                structural.Add(spacer);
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
        string? tableId = null, marking = null;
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
            var mark = Regex.Match(text, @"^<!-- marking-rows: (.+) -->$");
            if (mark.Success)
            {
                Require(marking == null && lines.Skip(i+1).FirstOrDefault(l=>l.Text.Trim().Length>0)?
                    .Text.TrimStart().StartsWith("Table: ") == true, "marking rows");
                marking = mark.Groups[1].Value;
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
                if (marking != null)
                {
                    int width = table.GetFirstChild<TableGrid>()!.Elements<GridColumn>().Count();
                    foreach (var edge in new[] {rows.First(),rows.Last()})
                        Require(edge.Elements<TableCell>().Count()==1 && edge.InnerText==marking &&
                            edge.Descendants<GridSpan>().SingleOrDefault()?.Val?.Value==width, "marking rows");
                    rows = rows[1..^1];
                    marking = null;
                }
                // Pandoc writes an empty header before the separator for
                // headerless tables. Every row below it is still required.
                int first = i, row = 0;
                for (; i < lines.Count && lines[i].Text.TrimStart().StartsWith('|'); i++)
                {
                    var cells = lines[i].Text.Trim().Trim('|').Split('|', StringSplitOptions.TrimEntries);
                    if (i == first && cells.All(c => c.Length == 0))
                    {
                        Require(cells.Length == table.GetFirstChild<TableGrid>()!.Elements<GridColumn>().Count(), id);
                        continue;
                    }
                    if (i == first+1 && cells.All(c => Regex.IsMatch(c, @"^:?-+:?$"))) continue;
                    Require(row < rows.Length, id);
                    var actual = rows[row++].Elements<TableCell>().ToArray();
                    Require(cells.Length == actual.Length, id);
                    for (int column = 0; column < cells.Length; column++)
                    {
                        var paragraphs = actual[column].Elements<Paragraph>().ToArray();
                        string[] segments = cells[column].StartsWith("- ") ?
                            Regex.Split(cells[column], @"<br>(?=- )") :
                            paragraphs.Length == 1 ? [cells[column]] : cells[column].Split("<br>");
                        Require(paragraphs.Length == segments.Length, id);
                        for (int n = 0; n < segments.Length; n++)
                            CheckInline(main, paragraphs[n], segments[n], Require, true);
                    }
                }
                Require(row == rows.Length, id);
                i--;
                tableId = null;
                continue;
            }
            Require(blocks.TryPeek(out var block) && block is Paragraph, "paragraph");
            var p = (Paragraph)blocks.Dequeue();
            if (text == "<!-- page-break -->")
            {
                Require(p.InnerText.Length == 0 && p.Descendants<Break>().SingleOrDefault()?.Type?.Value == BreakValues.Page, "page break");
            }
            else if (text.StartsWith('#'))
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
        if (marking != null || blocks.Count != 0 || heading != headings.Count)
            throw new InvalidDataException("Unexpected staged Word blocks or missing headings.");
    }

    static void CheckInline(MainDocumentPart main, Paragraph p, string markdown, Action<bool,string> require, bool cell = false)
    {
        var item = Regex.Match(markdown, @"^(?:([-+*])|[0-9]+[.)])\s+");
        var num = p.ParagraphProperties?.NumberingProperties;
        if (item.Success && (!cell || markdown.StartsWith("- ")))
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
        List<(int Start, int End, string Style)> spans = [];
        // Pandoc can nest emphasis and underline within a highlight.
        // Decode only supported markup and verify every enclosing style.
        void Parse(string value, int depth)
        {
            if (depth > 12) throw new InvalidDataException("Inline formatting nested too deeply.");
            int previous = 0;
            const string pattern = @"\\([*#().])|(?<!\*)(\*{1,3})(?!\*)([^*]+)\2(?!\*)|\[((?:[^\[\]]|\[[^\[\]]*\])+)\]\{\.(mark|underline)\}";
            foreach (Match m in Regex.Matches(value, pattern, RegexOptions.None, TimeSpan.FromSeconds(1)))
            {
                plain.Append(value, previous, m.Index - previous);
                previous = m.Index + m.Length;
                if (m.Groups[1].Success) { plain.Append(m.Groups[1].Value); continue; }
                int start = plain.Length;
                int stars = m.Groups[2].Length;
                Parse(m.Groups[stars == 0 ? 4 : 3].Value, depth + 1);
                if (stars == 0) spans.Add((start, plain.Length, m.Groups[5].Value));
                if (stars >= 2) spans.Add((start, plain.Length, "bold"));
                if (stars is 1 or 3) spans.Add((start, plain.Length, "italic"));
            }
            plain.Append(value, previous, value.Length - previous);
        }
        Parse(markdown, 0);
        string Visible(DocumentFormat.OpenXml.OpenXmlElement node) => cell
            ? string.Concat(node.Descendants().Select(n => n is Break ? "<br>" : n is Text t ? t.Text : ""))
            : node.InnerText;
        require(Visible(p) == plain.ToString(), "paragraph text");
        if (spans.Count == 0) return;
        int offset = 0;
        foreach (var run in p.Descendants<Run>())
        {
            int end = offset + Visible(run).Length;
            foreach (var span in spans.Where(s => s.Start < end && s.End > offset))
            {
                var props = run.RunProperties;
                if (span.Style == "mark")
                    require(props?.Highlight?.Val?.Value == HighlightColorValues.Yellow, "highlight");
                else if (span.Style == "underline")
                    require(props?.Underline?.Val?.Value == UnderlineValues.Single, "underline");
                else
                {
                    OnOffType? property = span.Style == "bold" ? props?.Bold : props?.Italic;
                    require(property != null && property.Val?.Value != false, "inline emphasis");
                }
            }
            offset = end;
        }
    }
}
