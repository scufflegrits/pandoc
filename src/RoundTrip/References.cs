using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

sealed class References(string token,MainDocumentPart main,MainDocumentPart edited)
{
    readonly Dictionary<string,(string name,string value)> targets=new();
    int next=main.Document.Descendants<BookmarkStart>().Select(x=>int.Parse(x.Id!.Value!)).DefaultIfEmpty().Max();
    public void Target(Paragraph p,string key,string value,bool caption)
    {
        string name="Rt_"+key.Replace('-','_');
        if(!Regex.IsMatch(name,@"^[A-Za-z0-9_]{1,40}$") || !targets.TryAdd(key,(name,value)))
            throw new InvalidDataException("Invalid or duplicate bookmark "+key);
        var id=(++next).ToString();
        p.InsertBefore(new BookmarkStart {Name=name,Id=id},p.ChildElements.First(c=>c is not ParagraphProperties));
        var end=new BookmarkEnd {Id=id};
        if(caption) p.InsertBefore(end,p.LastChild);
        else p.Append(end);
    }

    public void Resolve(IEnumerable<OpenXmlElement> blocks)
    {
        foreach(var link in blocks.SelectMany(b=>b.Descendants<Hyperlink>()).ToList())
        {
            var key=link.Anchor?.Value?.TrimStart('_')??"";
            if(link.Id?.Value is string id)
            {
                var uri=edited.HyperlinkRelationships.Single(x=>x.Id==id).Uri;
                if(!uri.IsAbsoluteUri || uri.Scheme is not ("http" or "https" or "mailto"))
                    throw new InvalidDataException("Unsupported external link");
                if(uri.Host==token+".invalid") key=uri.AbsolutePath[1..];
                else {
                link.Id=main.AddHyperlinkRelationship(uri,true).Id;
                continue;
                }
            }
            if(!targets.TryGetValue(key,out var target)) throw new InvalidDataException("Missing bookmark "+key);
            bool section=link.InnerText=="Section";
            if(section) link.InsertBeforeSelf(new Run(new Text("Section "){Space=SpaceProcessingModeValues.Preserve}));
            link.InsertBeforeSelf(new SimpleField(new Run(new Text(target.value))) {
                Instruction=" REF "+target.name+(section?@" \n":"")+@" \h " });
            link.Remove();
        }
    }

    public void Lists(IEnumerable<OpenXmlElement> blocks)
    {
        var dest=main.NumberingDefinitionsPart!.Numbering!;
        var src=edited.NumberingDefinitionsPart!.Numbering!;
        var map=new Dictionary<int,int>();
        var styles=main.StyleDefinitionsPart!.Styles!.Elements<Style>().ToList();
        int? Definition(string key)
        {
            var id=styles.SingleOrDefault(s=>s.StyleId?.Value==key)?.Descendants<NumberingId>().FirstOrDefault()?.Val?.Value;
            return id==null ? null : dest.Elements<NumberingInstance>().Single(n=>n.NumberID!.Value==id)
                .GetFirstChild<AbstractNumId>()!.Val!.Value;
        }
        // Word requires numIdMacAtCleanup to remain the last child.
        void AppendInstance(NumberingInstance instance) =>
            dest.Elements<NumberingInstance>().Last().InsertAfterSelf(instance);
        var cellDefinition=Definition("PumpCellBullet");
        int num=dest.Elements<NumberingInstance>().Max(n=>n.NumberID!.Value);
        int abs=dest.Elements<AbstractNum>().Max(n=>n.AbstractNumberId!.Value);
        // Capture imported IDs before allocating local table bullets. Both packages
        // can use the same number for unrelated lists.
        var imported=blocks.SelectMany(b=>b.Descendants<NumberingId>()).ToArray();
        int bullet=0;
        foreach(var cell in blocks.OfType<Table>().SelectMany(t=>t.Descendants<TableCell>()))
        {
            var p=cell.Elements<Paragraph>().SingleOrDefault();
            if(p==null || !p.InnerText.StartsWith("- ")) continue;
            var lines=string.Concat(p.Descendants().Select(e=>e is Break?"\n":e is Text t?t.Text:"")).Split("\n- ");
            if(bullet==0)
            {
                if(cellDefinition==null)
                {
                var def=new AbstractNum(new Level(new StartNumberingValue {Val=1},
                    new NumberingFormat {Val=NumberFormatValues.Bullet},new LevelText {Val="•"}){LevelIndex=0}) {AbstractNumberId=++abs};
                dest.InsertBefore(def,dest.Elements<NumberingInstance>().First());
                }
                bullet=++num;
                AppendInstance(new NumberingInstance(new AbstractNumId {Val=cellDefinition??abs}){NumberID=bullet});
            }
            foreach(var item in lines.Select((line,i)=>i==0 ? line[2..] : line))
            {
                var run=new Run();
                foreach(var part in item.Split('\n'))
                {
                    if(run.HasChildren) run.Append(new Break());
                    run.Append(new Text(part) {Space=SpaceProcessingModeValues.Preserve});
                }
                p.InsertBeforeSelf(new Paragraph(new ParagraphProperties(new ParagraphStyleId {Val=cellDefinition==null?"Normal":"PumpCellBullet"},
                    new NumberingProperties(new NumberingLevelReference {Val=0},new NumberingId {Val=bullet})),run));
            }
            p.Remove();
        }
        foreach(var n in imported)
        {
            int old=n.Val!.Value;

            var original=src.Elements<NumberingInstance>().Single(x=>x.NumberID!.Value==old);
            int originalId=original.GetFirstChild<AbstractNumId>()!.Val!.Value;
            var originalDef=src.Elements<AbstractNum>().Single(x=>x.AbstractNumberId!.Value==originalId);
            int level=n.Parent!.GetFirstChild<NumberingLevelReference>()?.Val?.Value??0;
            var fmt=originalDef.Elements<Level>().Single(l=>l.LevelIndex!.Value==level).GetFirstChild<NumberingFormat>()!.Val!.Value;
            string keyName=fmt==NumberFormatValues.Bullet?"PumpBullet":"PumpOrdered";
            if(Definition(keyName) is int template)
            {
                var props=(ParagraphProperties)n.Parent.Parent!;
                props.ParagraphStyleId=new ParagraphStyleId {Val=keyName};
                if(map.TryGetValue(old,out var assigned)) { n.Val=assigned; continue; }
                var target=dest.Elements<AbstractNum>().Single(x=>x.AbstractNumberId!.Value==template);
                var targetLevel=target.Elements<Level>().FirstOrDefault(x=>x.LevelIndex!.Value==level);
                if(targetLevel?.GetFirstChild<NumberingFormat>()?.Val?.Value!=fmt)
                {
                    // A mixed template list may use decimal at a nested bullet level.
                    // Use the source level format without changing other template lists.
                    var clone=(AbstractNum)originalDef.CloneNode(true);
                    clone.AbstractNumberId=template=++abs;
                    foreach(var item in clone.ChildElements.Where(e=>e.LocalName is "nsid" or "tmpl").ToList())
                        item.Remove();
                    clone.PrependChild(new Nsid {Val=Guid.NewGuid().ToString("N")[..8]});
                    dest.InsertBefore(clone,dest.Elements<NumberingInstance>().First());
                }
                {
                    assigned=++num;
                    AppendInstance(new NumberingInstance(new AbstractNumId {Val=template},
                        new LevelOverride(new StartOverrideNumberingValue {Val=1}){LevelIndex=level}){NumberID=assigned});
                    map.Add(old,assigned);
                }
                n.Val=assigned;
                continue;
            }
            if(!map.TryGetValue(old,out int fresh))
            {
                var instance=(NumberingInstance)src.Elements<NumberingInstance>().Single(x=>x.NumberID!.Value==old).CloneNode(true);
                var key=instance.GetFirstChild<AbstractNumId>()!;
                var definition=(AbstractNum)src.Elements<AbstractNum>().Single(x=>x.AbstractNumberId!.Value==key.Val!.Value).CloneNode(true);
                definition.AbstractNumberId=++abs;
                key.Val=abs;
                instance.NumberID=fresh=++num;
                dest.InsertBefore(definition,dest.Elements<NumberingInstance>().First());
                AppendInstance(instance);
                map.Add(old,fresh);
            }
            n.Val=fresh;
        }
    }
}
