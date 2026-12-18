using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.Json;

sealed class StyleProfile
{
    readonly Dictionary<string,string> ids=new();
    readonly List<Style> aliases=new();
    readonly Dictionary<string,string> names=new();

    public StyleProfile(MainDocumentPart main,OpenXmlElement[] blocks)
    {
        var path=Environment.GetEnvironmentVariable("ROUNDTRIP_STYLES");
        if(string.IsNullOrEmpty(path)) return;
        var map=JsonSerializer.Deserialize<Dictionary<string,string>>(File.ReadAllText(path))!;
        var styles=main.StyleDefinitionsPart!.Styles!;
        var lookup=styles.Elements<Style>().ToDictionary(s=>s.StyleId!.Value!);
        foreach(var (key,id) in map)
        {
            if(!lookup.TryGetValue(id,out var style))
                throw new InvalidDataException("Missing profile style "+id);
            ids.Add(key,id);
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
