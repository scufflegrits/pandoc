using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

static class Review
{
    public static string Accept(OpenXmlElement[] blocks)
    {
        int accepted=0;
        var ids=new HashSet<string>();
        foreach(var e in blocks.SelectMany(x=>x.Descendants()).Reverse().ToArray())
        {
            switch(e.LocalName)
            {
                case "ins": case "del": case "moveFrom": case "moveTo":
                    if(e.Parent is not (Paragraph or Hyperlink))
                        throw new InvalidDataException("Unsupported structural revision "+e.LocalName);
                    if(e.LocalName is "ins" or "moveTo")
                        foreach(var child in e.ChildElements.ToArray()) e.InsertBeforeSelf(child.CloneNode(true));
                    e.Remove();
                    accepted++;
                    break;
                case "moveFromRangeStart": case "moveFromRangeEnd": case "moveToRangeStart": case "moveToRangeEnd":
                    e.Remove(); break;
                case "commentReference": case "commentRangeStart": case "commentRangeEnd":
                    ids.Add(e.GetAttributes().First(a=>a.LocalName=="id").Value!);
                    e.Remove(); break;
                case "rPrChange": case "pPrChange":
                    e.Remove(); accepted++; break;
                default:
                    if(e.LocalName.EndsWith("Change") || e.LocalName.StartsWith("cellIns") ||
                        e.LocalName is "cellDel" or "cellMerge" or "numberingChange" ||
                        e.LocalName.StartsWith("customXml") && e.LocalName.Contains("Range"))
                        throw new InvalidDataException("Unsupported revision "+e.LocalName);
                    break;
            }
        }
        return $"Accepted {accepted} body revision elements. Removed {ids.Count} body comments.";
    }

    public static void Notes(MainDocumentPart main,MainDocumentPart draft,List<OpenXmlElement> output)
    {
        var retained=main.Document.Descendants<FootnoteReference>().Select(n=>n.Id!.Value).ToHashSet();
        var part=main.FootnotesPart;
        if(part!=null)
            foreach(var n in part.Footnotes.Elements<Footnote>().Where(n=>n.Id!.Value>0 &&
                (n.Type==null || n.Type.Value==FootnoteEndnoteValues.Normal) && !retained.Contains(n.Id.Value)).ToArray())
                n.Remove();
        var refs=output.SelectMany(x=>x.Descendants<FootnoteReference>()).ToArray();
        if(refs.Length==0) return;
        var src=draft.FootnotesPart!;
        if(part==null)
        {
            part=main.AddNewPart<FootnotesPart>();
            part.Footnotes=new Footnotes(src.Footnotes.Elements<Footnote>().Where(n=>n.Id!.Value<=0).Select(n=>n.CloneNode(true)));
        }
        long next=part.Footnotes.Elements<Footnote>().Select(n=>n.Id!.Value).DefaultIfEmpty().Max();
        foreach(var reference in refs)
        {
            var note=(Footnote)src.Footnotes.Elements<Footnote>().Single(x=>x.Id!.Value==reference.Id!.Value).CloneNode(true);
            if(note.Descendants<Drawing>().Any() || note.Descendants<NumberingId>().Any())
                throw new InvalidDataException("Unsupported image or list in note");
            foreach(var link in note.Descendants<Hyperlink>())
            {
                var uri=src.HyperlinkRelationships.Single(x=>x.Id==link.Id?.Value).Uri;
                if(uri.Scheme is not ("http" or "https" or "mailto") || uri.Host.EndsWith(".invalid"))
                    throw new InvalidDataException("Unsupported note link");
                link.Id=part.AddHyperlinkRelationship(uri,true).Id;
            }
            note.Id=++next;
            reference.Id=next;
            part.Footnotes.Append(note);
        }
    }
}
