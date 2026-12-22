using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

sealed class Projection(string token)
{
    readonly Dictionary<string,string> substitutions=new();
    string Hold(string value)
    {
        string id=token+"X"+substitutions.Count+"Z";
        substitutions.Add(id,value);
        return id;
    }
    public string Restore(string line)
    {
        foreach(var (id,value) in substitutions) line=line.Replace(id,value);
        return line.Replace(@"\[caption needed\]","[caption needed]");
    }

    public static string? Key(Paragraph p)=>p.Elements<BookmarkStart>().Select(b=>b.Name?.Value)
        .FirstOrDefault(v=>v?.StartsWith("Rt_")==true)?[3..].Replace('_','-');

    public string CaptionId(Paragraph p)
    {
        var key=HeadingIds.Existing(p);
        return key==null?"":Hold(" {#"+key+"}");
    }

    readonly Dictionary<string,string> captionTargets=new();
    public void RememberCaption(Paragraph p,CaptionEvidence caption)
    {
        if(!caption.Ambiguous && HeadingIds.Existing(p) is {} key)
            captionTargets[key]=caption.Kind;
    }

    string Reference(string code,string result,OpenXmlElement start)
    {
        string key=code.Trim().Split(' ',StringSplitOptions.RemoveEmptyEntries)[1];
        if (key.StartsWith("_Ref")) key="Rt_ref_"+key[4..];
        if (!key.StartsWith("Rt_")) throw new InvalidDataException("Unknown reference "+key);
        string label=result.StartsWith("Table ")? "Table":result.StartsWith("Figure ")? "Figure":"Section";
        if(captionTargets.TryGetValue(key[3..].Replace('_','-'),out var kind)) label=kind;
        if(label=="Section")
        {
            var previous=start.ElementsBefore().SelectMany(e=>e.Descendants<Text>()).LastOrDefault();
            if(previous?.Text.EndsWith("Section ")==true) previous.Text=previous.Text[..^8];
        }
        return Hold($"[{label}](#{key[3..].Replace('_','-')})");
    }

    public void Fields(Paragraph p)
    {
        foreach(var f in p.Elements<SimpleField>().Where(f=>f.Instruction?.Value?.TrimStart().StartsWith("REF ")==true).ToList())
            p.ReplaceChild(new Run(new Text(Reference(f.Instruction!.Value!,f.InnerText,f))),f);
        foreach(var code in p.Descendants<FieldCode>().Where(c=>c.Text.TrimStart().StartsWith("REF ")).ToList())
        {
            var begin=code.Parent!.ElementsBefore().Last(x=>x.Descendants<FieldChar>().Any(c=>c.FieldCharType?.Value==FieldCharValues.Begin));
            var runs=begin.ElementsAfter().Prepend(begin).ToList();
            int end=runs.FindIndex(r=>r.Descendants<FieldChar>().Any(c=>c.FieldCharType?.Value==FieldCharValues.End));
            if(end<0) throw new InvalidDataException("Unclosed reference");
            var span=runs.Take(end+1).ToList();
            var value=string.Concat(span.SelectMany(r=>r.Descendants<Text>()).Select(t=>t.Text));
            begin.InsertBeforeSelf(new Run(new Text(Reference(code.Text,value,begin))));
            foreach(var run in span) run.Remove();
        }
        if(p.Descendants<Break>().Any(b=>b.Type?.Value==BreakValues.Page))
        {
            if(p.InnerText!="") throw new InvalidDataException("Inline page break");
            p.RemoveAllChildren<Run>();
            p.Append(new Run(new Text(Hold("<!-- page-break -->"))));
        }
        if(p.InnerText.StartsWith("Table:") || p.InnerText.StartsWith("Figure:"))
        {
            var first=p.Descendants<Text>().First();
            first.Text=Hold(first.Text.Replace(":",@"\:"));
        }
    }

    public void TableBlocks(Table table)
    {
        foreach(var cell in table.Descendants<TableCell>())
        {
            var paras=cell.Elements<Paragraph>().ToList();
            if(paras.Count>1 || paras.Any(p=>p.ParagraphProperties?.NumberingProperties!=null))
            {
                var lines=paras.Select(p=>(p.ParagraphProperties?.NumberingProperties==null?"":"- ")+
                    string.Concat(p.Descendants().Select(e=>e is Break ? "<br>" : e is Text t ? t.Text : "")));
                var value=Hold(string.Join("<br>",lines));
                cell.RemoveAllChildren<Paragraph>();
                cell.Append(new Paragraph(new Run(new Text(value))));
            }
            foreach(var br in cell.Descendants<Break>().ToList())
                br.Parent!.ReplaceChild(new Text(Hold("<br>")),br);
        }
        var rows=table.Elements<TableRow>().ToList();
        var above=table.PreviousSibling() as Paragraph;
        bool caption=above!=null && (above.InnerText.StartsWith("Table ") || CaptionEvidence.Read(above,above.PreviousSibling(),table)?.Kind=="Table");
        var anchor=caption ? (OpenXmlElement)above! : table;
        void Before(string s)=>anchor.InsertBeforeSelf(new Paragraph(new Run(new Text(Hold(s)))));
        int width=table.GetFirstChild<TableGrid>()!.ChildElements.Count;
        int Span(TableCell c)=>c.TableCellProperties?.GridSpan?.Val?.Value??1;
        bool Full(TableRow row)=>row.Elements<TableCell>().Count()==1 && width>1 && Span(row.Elements<TableCell>().Single())==width;
        if(rows.Count>2 && Full(rows[0]) && Full(rows[^1]) && rows[0].InnerText==rows[^1].InnerText)
        {
            Before("<!-- marking-rows: "+rows[0].InnerText+" -->");
            rows[0].Remove();
            rows[^1].Remove();
        }
        var sources=new Dictionary<int,TableCell>();
        var merged=new HashSet<TableCell>();
        foreach(var row in table.Elements<TableRow>())
        {
            int col=0;
            foreach(var cell in row.Elements<TableCell>().ToList())
            {
                int span=Span(cell);
                var vm=cell.TableCellProperties?.VerticalMerge;
                if(vm!=null && vm.Val?.Value!=MergedCellValues.Restart)
                {
                    if(!sources.TryGetValue(col,out var origin)) throw new InvalidDataException("Broken vertical merge");
                    cell.RemoveAllChildren<Paragraph>();
                    foreach(var p in origin.Elements<Paragraph>()) cell.Append(p.CloneNode(true));
                }
                else if(vm!=null || span>1) merged.Add(cell);
                cell.TableCellProperties?.RemoveAllChildren<VerticalMerge>();
                cell.TableCellProperties?.RemoveAllChildren<GridSpan>();
                for(int j=0;j<span;j++)
                {
                    if(vm==null) sources.Remove(col+j);
                    else if(vm.Val?.Value==MergedCellValues.Restart) sources[col+j]=cell;
                    if(j>0) cell.InsertAfterSelf(cell.CloneNode(true));
                }
                col+=span;
            }
        }
        if(merged.Count>0) Before($"<!-- review: {merged.Count} merged cells were split; check repeated values -->");
        if(!caption) Before("<!-- no caption -->");
    }
}
