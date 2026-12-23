using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

sealed partial class SourceLint
{
    // Count physical cells, as in InspectTable. Nested tables need both paths.
    static string Position(OpenXmlElement element, OpenXmlElement block)
    {
        var path=new Stack<string>();
        for(var n=element.Parent; n!=null && n!=block; n=n.Parent)
        {
            if(n is TableRow) path.Push($"row {1+n.ElementsBefore().OfType<TableRow>().Count()}");
            if(n is TableCell) path.Push($"cell {1+n.ElementsBefore().OfType<TableCell>().Count()}");
            if(n is Table) path.Push($"nested table {1+n.ElementsBefore().OfType<Table>().Count()}");
            if(n is Paragraph && n.Parent is TableCell)
                path.Push($"paragraph {1+n.ElementsBefore().OfType<Paragraph>().Count()}");
        }
        return path.Count==0 ? "" : " at "+string.Join(", ",path);
    }

    static string FieldLabel(string instruction)
    {
        // Report only the field type. Never copy URLs, paths or field arguments.
        var tokens=instruction.Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries);
        return tokens.FirstOrDefault()?.ToUpperInvariant() switch {
            "SEQ" when tokens.Length>1 && tokens[1] is "Table" or "Figure" => $"SEQ {tokens[1]} field",
            "SEQ" or "STYLEREF" or "REF" or "PAGEREF" or "HYPERLINK" or "PAGE" => tokens[0]+" field",
            "UNCLOSED" => "unclosed field",
            _ => "Word field"
        };
    }

    void ReportProtection(OpenXmlElement node,string? kind,string? problem,Paragraph? prior)
    {
        if(kind==null)
        {
            Error("DOCX006",problem+".","Inspect the control or linked object on a working copy.");
            return;
        }
        var at=location;
        if(prior!=null && Visible(prior).StartsWith("Table ",StringComparison.Ordinal))
            at="Stored caption — "+Clip(Visible(prior));
        var reasons=new List<string>();
        var conflicts=new List<string>();
        var fields=new HashSet<Paragraph>();
        Paragraph? anchor=null;
        foreach(var e in node.Descendants())
        {
            var reason=e.LocalName switch {
                "tbl" => "nested table",
                "drawing" or "pict" when e.Descendants().Any(x=>x.LocalName is "blip" or "imagedata") => "embedded image",
                "drawing" or "pict" => "drawing",
                "object" => "embedded object",
                _ => null
            };
            if(reason!=null) reasons.Add(reason+Position(e,node));
            if(!Locked.Conflict(e.LocalName)) continue;
            var p=e.Ancestors<Paragraph>().FirstOrDefault();
            anchor??=p;

            if(p!=null && e is FieldChar or SimpleField)
            {
                if(fields.Add(p))
                {
                    var labels=AppendixCaption.Instructions(p).Select(FieldLabel).DefaultIfEmpty("field marker");
                    conflicts.Add(string.Join(" and ",labels)+Position(e,node));
                }
                continue;
            }
            var label=e.LocalName switch {
                "bookmarkStart" or "bookmarkEnd" => "bookmark",
                "commentReference" or "commentRangeStart" or "commentRangeEnd" => "comment",
                "sectPr" => "section break",
                "footnoteReference" => "footnote reference",
                "endnoteReference" => "endnote reference",
                "ins" or "del" or "moveFrom" or "moveTo" => $"tracked edit ({e.LocalName})",
                _ => e.LocalName
            };
            conflicts.Add(label+Position(e,node));
        }
        var why=reasons.Count==0 ? "" : " Contains "+string.Join("; ",reasons)+".";
        if(problem==null)
        {
            findings.Add(new("Info","DOCX301",section,block,at,excerpt,
                $"This {kind} becomes a locked placeholder."+why,
                "Keep the marker and its caption together in Markdown."));
            return;
        }
        var conflict=conflicts.Count==0 ? problem : string.Join("; ",conflicts.Distinct());
        var detail=$"Protected {kind}."+why+" Conflict — "+conflict+".";
        var advice=kind=="table" && reasons.Any(r=>r.StartsWith("embedded image"))
            ? "Check the embedded image and reported conflict. If appropriate, move the image and caption below the table and reference the figure from the instruction."
            : "Inspect the reported object and conflicts on a copy before editing.";
        int? index=node is Table && anchor!=null
            ? node.Descendants<Paragraph>().TakeWhile(p=>p!=anchor).Count() : null;
        findings.Add(new Finding("Error","DOCX006",section,block,at,
            anchor==null ? excerpt : Clip(Visible(anchor)),detail,advice) { AnchorParagraph=index });
    }
}
