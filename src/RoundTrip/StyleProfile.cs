using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.Json;
using System.Text.RegularExpressions;

sealed class StyleProfile
{
    readonly Dictionary<string,string> ids=new();
    readonly List<Style> aliases=new();
    readonly Dictionary<string,string> names=new();

    public string Display(string role,string fallback) => names.GetValueOrDefault(role,fallback);
    public string? Mapped(string role) => ids.GetValueOrDefault(role);
    public string Actual(string role) => ids.GetValueOrDefault(role,role);

    public static Dictionary<string,string> Load(string path, IReadOnlyDictionary<string,Style> styles)
    {
        var map=new Dictionary<string,string>();
        var mapped=new HashSet<string>();
        try
        {
            using var json=JsonDocument.Parse(File.ReadAllText(path));
            if(json.RootElement.ValueKind!=JsonValueKind.Object)
                throw new InvalidDataException("Style profile must be a JSON object.");
            foreach(var entry in json.RootElement.EnumerateObject())
            {
                var key=entry.Name;
                if(string.IsNullOrWhiteSpace(key) || entry.Value.ValueKind!=JsonValueKind.String ||
                    string.IsNullOrWhiteSpace(entry.Value.GetString()))
                    throw new InvalidDataException("Style profile needs nonempty role and style IDs.");
                var id=entry.Value.GetString()!;
                if(!map.TryAdd(key,id))
                    throw new InvalidDataException("Duplicate style profile role "+key);
                if(!styles.TryGetValue(id,out var style) || string.IsNullOrWhiteSpace(style.StyleName?.Val?.Value))
                    throw new InvalidDataException("Missing or unnamed profile style "+id+" for "+key);
                if(key is "TableHeaderText" or "TableBodyText" && style.Type?.Value!=StyleValues.Paragraph)
                    throw new InvalidDataException("Expected a paragraph style for "+key);
                if(!key.StartsWith("Supplement",StringComparison.Ordinal)) continue;
                if(!Regex.IsMatch(key,@"^Supplement(Title|[A-Z]Level[1-6])\z") ||
                    style.Type?.Value!=StyleValues.Paragraph)
                    throw new InvalidDataException("Invalid appendix profile role or paragraph style for "+key);
                if(!mapped.Add(id))
                    throw new InvalidDataException("Multiple appendix profile roles use "+id);
            }
        }
        catch(JsonException ex) { throw new InvalidDataException("Invalid style profile JSON at line "+(ex.LineNumber+1),ex); }
        catch(Exception ex) when(ex is IOException or UnauthorizedAccessException)
        { throw new InvalidDataException("Cannot read style profile. Check its path and permissions.",ex); }
        return map;
    }

    public StyleProfile(MainDocumentPart main,OpenXmlElement[] blocks)
    {
        var path=Environment.GetEnvironmentVariable("ROUNDTRIP_STYLES");
        if(string.IsNullOrEmpty(path)) return;
        var styles=main.StyleDefinitionsPart!.Styles!;
        var lookup=styles.Elements<Style>().ToDictionary(s=>s.StyleId!.Value!);
        ids=Load(path,lookup);
        // Guidance roles never remap a source paragraph during conversion.
        ids.Remove("TableHeaderText");
        ids.Remove("TableBodyText");
        foreach(var (key,id) in ids)
        {
            var style=lookup[id];
            names.Add(key,style.StyleName!.Val!.Value!);
            if(lookup.ContainsKey(key)) continue;
            var alias=(Style)style.CloneNode(true);
            alias.StyleId=key;
            alias.StyleName=new StyleName {Val=key};
            styles.Append(alias);
            aliases.Add(alias);
        }
        foreach(var p in blocks.OfType<Paragraph>())
        {
            var id=p.ParagraphProperties?.ParagraphStyleId;
            if(id==null) continue;
            var role=ids.FirstOrDefault(pair=>pair.Key.StartsWith("Supplement") && pair.Value==id.Val?.Value).Key;
            if(role!=null) id.Val=role;
        }
    }

    public void Restore(IEnumerable<OpenXmlElement> blocks)
    {
        if(ids.Count==0) return;
        foreach(var block in blocks)
        {
            foreach(var style in block.Descendants()
                .Where(s=>s is ParagraphStyleId or RunStyle or TableStyle))
            {
                var attr=style.GetAttributes().Single(a=>a.LocalName=="val");
                if(ids.TryGetValue(attr.Value!,out var actual))
                    style.SetAttribute(new OpenXmlAttribute(attr.Prefix,attr.LocalName,attr.NamespaceUri,actual));
            }
            foreach(var field in block.Descendants<SimpleField>())
                foreach(var (key,name) in names)
                    if(key.StartsWith("Supplement") && key.Contains("Level1"))
                        field.Instruction=field.Instruction!.Value!.Replace(
                            "STYLEREF \"Supplement "+key[10]+" Level 1\"", "STYLEREF \""+name+"\"");
        }
        foreach(var alias in aliases) alias.Remove();
    }
}
