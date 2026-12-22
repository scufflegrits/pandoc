using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace RoundTrip.Outline;

// Only the trusted source inventory supplies selectors. Validate every copy
// before applying edits and use the same selectors on the reopened output.
static partial class CoverProfile
{
    internal sealed class MarkingConflict(string key) : Exception(key);
    record Slot(string Location, string Value, object Identity, Action<string> Write);

    public static void Check(WordprocessingDocument doc, SourceInventory map,
        Dictionary<string,string> expected, Dictionary<string,Setting>? edits = null, bool extract = false)
    {
        var main = doc.MainDocumentPart ?? throw new InvalidDataException("Missing Word document part.");
        var body = main.Document.Body ?? throw new InvalidDataException("Missing Word body.");
        var front = body.Elements<Paragraph>().LastOrDefault(p => p.Descendants<PageNumberType>()
            .Any(n => n.Format?.Value == NumberFormatValues.LowerRoman))
            ?? throw new InvalidDataException("Missing cover boundary.");
        var cover = body.ChildElements.TakeWhile(b => b != front).Append(front).ToList();
        var headers = body.Descendants<HeaderReference>().Select(r => r.Id?.Value).ToHashSet();
        var footers = body.Descendants<FooterReference>().Select(r => r.Id?.Value).ToHashSet();
        var headerRoots = main.HeaderParts.Where(p => headers.Contains(main.GetIdOfPart(p))).Select(p => p.Header);
        var footerRoots = main.FooterParts.Where(p => footers.Contains(main.GetIdOfPart(p))).Select(p => p.Footer);
        HashSet<object> used = new(ReferenceEqualityComparer.Instance);
        List<Action> pending = [];
        foreach (var (key, selectors) in map.CoverMappings!)
        {
            expected.TryGetValue(key, out string? value);
            bool page=IsPageKey(key);
            if(page) value??=expected.GetValueOrDefault("marking");
            if (key is "template" or "mode" or "format_version" or "corporate_logo" ||
                (!extract && string.IsNullOrWhiteSpace(value)) ||
                selectors == null || selectors.Length == 0 || selectors.Any(string.IsNullOrWhiteSpace))
                throw new InvalidDataException($"Invalid or incomplete cover mapping for {key}.");

            foreach (string selector in selectors.Where(s => s.StartsWith("footerField:", StringComparison.Ordinal)))
                if (!selectors.Contains("property:" + selector["footerField:".Length..]))
                    throw new InvalidDataException($"Missing property mapping for {selector} on {key}.");
            var slots = selectors.SelectMany(ResolveAll).ToList();
            if (slots.Any(s => !used.Add(s.Identity)))
                throw new InvalidDataException($"Repeated Word destination for {key}.");
            if (extract)
            {
                value = slots[0].Value;
                if (string.IsNullOrWhiteSpace(value)) throw new InvalidDataException($"Blank {key}.");
                if(page)
                {
                    expected.TryAdd("marking",value);
                    if(value!=expected["marking"]) expected.Add(key,value);
                }
                else expected.Add(key, value);
            }
            if(extract && page && slots.Any(s=>s.Value!=value)) throw new MarkingConflict(key);
            if (slots.Any(s => s.Value != value))
                throw new InvalidDataException($"Conflicting {key}. Expected '{value}'. " +
                    string.Join(", ", slots.Select(s => $"{s.Location} = '{s.Value}'")));
            if (edits == null) continue;
            string proposed = edits[page && !edits.ContainsKey(key) ? "marking" : key].Value;
            if(proposed==value) continue;
            foreach (var slot in slots) pending.Add(() => slot.Write(proposed));
        }
        foreach (var apply in pending) apply();

        IEnumerable<Slot> ResolveAll(string selector)
        {
            if(selector.StartsWith("page:") || selector.StartsWith("pageLast:"))
            {
                var page=PageParagraphs(main,selector).Select(p=>PlainParagraph(p,selector,true)).ToArray();
                if(page.Length==0) throw new InvalidDataException($"Missing marking paragraph at {selector}.");
                return page;
            }
            var parts = selector.Split(':', 2);
            if (parts.Length != 2 || parts[0] is not ("headerStyle" or "footerStyle"))
                return [Resolve(selector)];
            IEnumerable<OpenXmlElement> roots = parts[0] == "headerStyle" ? headerRoots : footerRoots;
            var matches = roots.SelectMany(root => root.Elements<Paragraph>())
                .Where(p => p.ParagraphProperties?.ParagraphStyleId?.Val?.Value == parts[1]).ToArray();
            if (matches.Length == 0 || string.IsNullOrWhiteSpace(parts[1]))
                throw new InvalidDataException($"Missing marking paragraph at {selector}.");
            return matches.Select(p => PlainParagraph(p, selector, allowDrawing:true));
        }

        Slot Resolve(string selector)
        {
            var split = selector.Split(':', 2);
            string name = split.Length == 2 ? split[1] : "";
            T Unique<T>(IEnumerable<T> items)
            {
                var found = items.Take(2).ToArray();
                if (found.Length != 1) throw new InvalidDataException($"Expected one destination for {selector}, found " +
                    (found.Length == 0 ? "none." : "multiple."));
                return found[0];
            }
            if (selector == "coreTitle")
                return new(selector, doc.PackageProperties.Title ?? "", doc, v => doc.PackageProperties.Title = v);
            if (string.IsNullOrWhiteSpace(name))
                throw new InvalidDataException($"Missing selector name in {selector}.");
            if (split[0] == "property")
            {
                var props = doc.CustomFilePropertiesPart?.Properties;
                var property = Unique(props?.Elements<DocumentFormat.OpenXml.CustomProperties.CustomDocumentProperty>()
                    .Where(p => p.Name?.Value == name) ?? []);
                if (property.FirstChild is not OpenXmlLeafTextElement leaf || leaf.LocalName != "lpwstr")
                    throw new InvalidDataException($"Expected a text property at {selector}.");
                return new(selector, leaf.Text, leaf, v => leaf.Text = v);
            }
            OpenXmlElement node;
            bool Styled(Paragraph p) => p.ParagraphProperties?.ParagraphStyleId?.Val?.Value == name;
            if (split[0] == "coverStyle")
                return PlainParagraph(Unique(cover.OfType<Paragraph>().Where(Styled)), selector);
            if (split[0] is "numberColumn" or "revisionColumn")
            {
                var label = split[0] == "numberColumn" ? "DOCUMENT NUMBER" : "RELEASE/REVISION";
                var column = Unique(cover.OfType<Table>().SelectMany(t => t.Elements<TableRow>())
                    .SelectMany(row => row.Elements<TableCell>().Select((cell, index) => (row, cell, index)))
                    .Where(c => c.cell.Elements<Paragraph>().Any(Styled) &&
                        c.cell.InnerText.Trim().TrimEnd(':').Equals(label, StringComparison.OrdinalIgnoreCase)));
                var values = column.row.NextSibling<TableRow>();
                if (values == null || values.Elements<TableCell>().Count() != column.row.Elements<TableCell>().Count() ||
                    new[] { column.row, values }.Any(row => row.Descendants<GridSpan>().Any() ||
                        row.Descendants<VerticalMerge>().Any() || row.Descendants<GridBefore>().Any()))
                    throw new InvalidDataException($"Expected aligned cover columns at {selector}.");
                var cell = values.Elements<TableCell>().ElementAt(column.index);
                return PlainParagraph(Unique(cell.Elements<Paragraph>()), selector);
            }
            if (split[0] == "coverCell")
            {
                var row = Unique(cover.OfType<Table>().SelectMany(t => t.Elements<TableRow>())
                    .Where(r => r.Elements<TableCell>().FirstOrDefault()?.InnerText == name));
                node = Unique(row.Elements<TableCell>().Skip(1));
            }
            else if (split[0] == "footerField")
            {
                var result = Unique(footerRoots.SelectMany(f => FieldResults(f, name)));
                return new(selector, result.Text, result, v => result.Text = v);
            }
            else
            {
                IEnumerable<OpenXmlElement> roots = split[0] switch
                {
                    "coverTag" => cover,
                    "headerTag" => headerRoots,
                    "footerTag" => footerRoots,
                    _ => throw new InvalidDataException($"Unsupported cover destination {selector}.")
                };
                node = Unique(roots.SelectMany(b => b.Descendants().Prepend(b)).OfType<SdtElement>().Where(s => s.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value == name));
                if (node.Descendants<DataBinding>().Any())
                    throw new InvalidDataException($"Data-bound control at {selector} is unsupported.");
            }
            var text = Unique(node.Descendants<Text>());
            if (node.Descendants<FieldChar>().Any() || node.Descendants<SimpleField>().Any())
                throw new InvalidDataException($"Nested field at {selector} is unsupported.");
            return new(selector, text.Text, text, v => text.Text = v);
        }
    }

    static Slot PlainParagraph(Paragraph p, string selector, bool allowDrawing = false)
    {
        var texts = p.Elements<Run>().SelectMany(r => r.Elements<Text>()).ToArray();
        var inline=p.Elements<Run>().SelectMany(r=>r.ChildElements).ToArray();
        if(allowDrawing && texts.Length>1 && inline.SkipWhile(x=>x!=texts[0]).TakeWhile(x=>x!=texts[^1])
            .Any(x=>x is TabChar or Drawing))
            throw new InvalidDataException($"Multiple text regions at {selector}.");
        if (texts.Length == 0 || p.ChildElements.Any(e => e is not (ParagraphProperties or Run or BookmarkStart or BookmarkEnd)) ||
            p.Elements<Run>().Any(r => r.ChildElements.Any(e => e is not (RunProperties or Text) && !(allowDrawing && e is (Drawing or TabChar)))))
            throw new InvalidDataException($"Expected plain text at {selector}.");
        return new(selector, string.Concat(texts.Select(t => t.Text)), texts[0], value =>
        {
            texts[0].Text = value;
            texts[0].Space = SpaceProcessingModeValues.Preserve;
            foreach (var t in texts.Skip(1)) t.Text = "";
        });
    }

    // Word can expand a simple property field into several runs on save.
    // Edit only its cached result and preserve the instruction and switches.
    static IEnumerable<Text> FieldResults(Footer footer, string name)
    {
        foreach (var field in footer.Descendants<SimpleField>())
        {
            if (!MatchesProperty(field.Instruction?.Value, name)) continue;
            var values = field.Descendants<Text>().ToArray();
            if (values.Length != 1 || field.Descendants<FieldChar>().Any() || field.Descendants<SimpleField>().Any())
                throw new InvalidDataException($"Unsupported footer field result for {name}.");
            yield return values[0];
        }

        foreach (var paragraph in footer.Descendants<Paragraph>())
        {
            int depth = 0;
            bool separated = false, nested = false;
            var code = new System.Text.StringBuilder();
            List<Text> values = [];
            foreach (var element in paragraph.Elements<Run>().SelectMany(r => r.ChildElements))
            {
                if (element is FieldChar marker)
                {
                    var type = marker.FieldCharType?.Value;
                    if (type == FieldCharValues.Begin)
                    {
                        if (depth++ > 0) nested = true;
                        else
                        {
                            code.Clear();
                            values.Clear();
                            separated = nested = false;
                        }
                    }
                    else if (type == FieldCharValues.Separate && depth == 1) separated = true;
                    else if (type == FieldCharValues.End && depth > 0 && --depth == 0 &&
                             MatchesProperty(code.ToString(), name))
                    {
                        if (nested || !separated || values.Count != 1)
                            throw new InvalidDataException($"Unsupported footer field result for {name}.");
                        yield return values[0];
                    }
                }
                else if (element is FieldCode instruction && depth == 1 && !separated) code.Append(instruction.Text);
                else if (element is Text value && depth == 1 && separated) values.Add(value);
            }
            if (depth > 0 && MatchesProperty(code.ToString(), name))
                throw new InvalidDataException($"Unclosed footer property field for {name}.");
        }
    }

    static bool MatchesProperty(string? code, string name)
    {
        string instruction = (code ?? "").Split('\\', 2)[0].Trim();
        var parts = instruction.Split((char[]?)null, 2, StringSplitOptions.RemoveEmptyEntries);
        return parts.Length == 2 && parts[0].Equals("DOCPROPERTY", StringComparison.OrdinalIgnoreCase) &&
            (parts[1] == name || parts[1] == $"\"{name}\"");
    }
}
