using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

sealed class Locked
{
    readonly Dictionary<string,OpenXmlElement> originals=new();
    readonly Dictionary<Paragraph,OpenXmlElement> pending=new();
    readonly HashSet<string> used=new();
    readonly string prefix;
    int expected;
    public IEnumerable<string> Keys => originals.Keys;
    public bool Contains(OpenXmlElement block)=>originals.ContainsValue(block);
    public static string Marker(string key)=>"<!-- locked:"+key+" -->";

    static IEnumerable<string> Relationships(OpenXmlElement node) =>
        node.Descendants().SelectMany(x=>x.GetAttributes())
            .Where(a=>a.NamespaceUri=="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                || (a.LocalName=="relid" && a.NamespaceUri=="urn:schemas-microsoft-com:office:office"))
            .Select(a=>a.Value!);

    public Locked(MainDocumentPart main,OpenXmlElement[] blocks,string hash,string token)
    {
        prefix=token+"Locked";
        var ids=main.Parts.Select(x=>x.RelationshipId).ToHashSet();
        foreach(var block in blocks)
        {
            var names=block.Descendants().Select(x=>x.LocalName).ToHashSet();
            if(names.Contains("control") || block.Descendants().Any(e=>e.LocalName=="OLEObject" &&
               e.GetAttributes().Any(a=>a.LocalName=="Type" && a.Value=="Link")))
                throw new InvalidDataException("Unsupported control or linked object");
            var kind=block is Table && (names.Contains("tbl") || names.Contains("drawing") || names.Contains("pict") || names.Contains("object")) ? "table" :
                names.Overlaps(new[]{"object","OLEObject","embed","embedRegular"}) ? "embedded" :
                names.Contains("chart") ? "chart" :
                names.Overlaps(new[]{"pict","shape","txbxContent","wsp","wgp","relIds","anchor","AlternateContent"}) ||
                (names.Contains("drawing") && block.Descendants().Count(x=>x.LocalName=="blip")!=1) ? "figure" : null;
            if(kind==null) continue;
            var key=$"{kind}-{hash[..16]}-{originals.Count+1}";
            if(names.Overlaps(new[]{"sectPr","bookmarkStart","bookmarkEnd","footnoteReference","endnoteReference","fldSimple","fldChar",
                "commentReference","commentRangeStart","commentRangeEnd","ins","del","moveFrom","moveTo","hyperlink"}))
                throw new InvalidDataException("Cannot safely isolate ranges, fields or review markup in "+key);
            foreach(var id in Relationships(block))
                if(!ids.Contains(id)) throw new InvalidDataException($"Missing or external relationship {id} in {key}");
            originals.Add(key,block);
        }
    }

    public void Project()
    {
        foreach(var (key,node) in originals)
            node.Parent!.ReplaceChild(new Paragraph(new Run(new Text(prefix+key))),node);
    }

    public string Restore(string line)=>line.StartsWith(prefix)?Marker(line[prefix.Length..]):line;

    public bool Is(OpenXmlElement node,string kind="")=>node is Paragraph && node.InnerText.StartsWith(prefix+kind);

    public Paragraph Stage(OpenXmlElement node)
    {
        var key=node.InnerText[prefix.Length..];
        if(!originals.TryGetValue(key,out var original) || !used.Add(key))
            throw new InvalidDataException("Unknown or duplicate locked item "+key);
        var slot=new Paragraph();
        pending.Add(slot,original);
        return slot;
    }

    public void Insert(List<OpenXmlElement> output)
    {
        if(used.Count!=expected) throw new InvalidDataException("Locked items must be standalone blocks");
        foreach(var (slot,node) in pending)
        {
            if(slot.ParagraphProperties?.SectionProperties!=null)
                throw new InvalidDataException("Place the section boundary outside a locked item");
            output[output.IndexOf(slot)]=node.CloneNode(true);
        }
    }

    public void Cleanup(MainDocumentPart main)
    {
        var kept=Relationships(main.Document).ToHashSet();
        foreach(var id in originals.Values.SelectMany(Relationships).Distinct())
            if(!kept.Contains(id) && main.Parts.Any(x=>x.RelationshipId==id))
                main.DeletePart(id);
    }

    public void Validate(string[] lines,List<string> warnings)
    {
        var remaining=Keys.ToHashSet();
        for(int i=0;i<lines.Length;i++)
        {
            string s=lines[i].Trim();
            if(!s.Contains("<!-- locked")) continue;
            var key=Keys.FirstOrDefault(k=>Marker(k)==s);
            if(key==null || !remaining.Remove(key))
                throw new InvalidDataException($"Line {i+1}: invalid or duplicate locked item {s}");
            lines[i]=prefix+key;
        }
        expected=originals.Count-remaining.Count;
        foreach(var key in remaining) warnings.Add("Deleted locked item "+key);
    }
}
