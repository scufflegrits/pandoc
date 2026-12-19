using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace RoundTrip.Outline;

// Only the trusted source inventory supplies selectors. Validate every copy
// before applying edits and use the same selectors on the reopened output.
static class CoverProfile
{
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
            if (key is "template" or "mode" or "format_version" or "corporate_logo" ||
                (!extract && string.IsNullOrWhiteSpace(value)) ||
                selectors == null || selectors.Length == 0 || selectors.Any(string.IsNullOrWhiteSpace))
                throw new InvalidDataException($"Invalid or incomplete cover mapping for {key}.");

            foreach (string selector in selectors.Where(s => s.StartsWith("footerField:", StringComparison.Ordinal)))
                if (!selectors.Contains("property:" + selector["footerField:".Length..]))
                    throw new InvalidDataException($"Missing property mapping for {selector} on {key}.");
            var slots = selectors.Select(Resolve).ToList();
            if (slots.Any(s => !used.Add(s.Identity)))
                throw new InvalidDataException($"Repeated Word destination for {key}.");
            if (extract)
            {
                value = slots[0].Value;
                if (string.IsNullOrWhiteSpace(value)) throw new InvalidDataException($"Blank {key}.");
                expected.Add(key, value);
            }
            if (slots.Any(s => s.Value != value))
                throw new InvalidDataException($"Conflicting {key}. Expected '{value}'. " +
                    string.Join(", ", slots.Select(s => $"{s.Location} = '{s.Value}'")));
            if (edits == null || edits[key].Value == value) continue;
            string proposed = edits[key].Value;
            foreach (var slot in slots) pending.Add(() => slot.Write(proposed));
        }
        foreach (var apply in pending) apply();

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
