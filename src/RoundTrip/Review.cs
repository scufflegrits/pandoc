using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

static class Review
{
    public static int Accept(OpenXmlElement[] blocks)
    {
        int accepted=0;

        foreach(var e in blocks.SelectMany(x=>x.Descendants()).Reverse().ToArray())
        {
            if(e.NamespaceUri!="http://schemas.openxmlformats.org/wordprocessingml/2006/main") continue;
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
        return accepted;
    }

    static readonly HashSet<string> ReviewParts=new(StringComparer.OrdinalIgnoreCase)
    {
        "comments","commentsExtended","commentsIds","commentsExtensible","commentsUserData","people"
    };

    // Run before discovering locked content, cover values or table boundaries.
    // The source and its snapshot are never opened for writing.
    public static int AcceptStories(MainDocumentPart main)
    {
        int accepted=0;
        void Story(OpenXmlPart part,OpenXmlElement root)
        {
            try { accepted+=Accept([root]); }
            catch(InvalidDataException e) { throw new InvalidDataException($"{part.Uri}: {e.Message}. Resolve the edit in Word.",e); }
        }
        Story(main,main.Document);
        foreach(var part in main.HeaderParts) Story(part,part.Header);
        foreach(var part in main.FooterParts) Story(part,part.Footer);
        if(main.FootnotesPart is {} foot) Story(foot,foot.Footnotes);
        if(main.EndnotesPart is {} end) Story(end,end.Endnotes);
        return accepted;
    }

    public static string Clean(MainDocumentPart main)
    {
        int accepted=AcceptStories(main);
        int comments=main.WordprocessingCommentsPart?.Comments?.Elements<Comment>().Count()??0;
        foreach(var part in main.Parts.Where(p=>ReviewParts.Contains(p.OpenXmlPart.RelationshipType.Split('/')[^1])).ToArray())
            main.DeletePart(part.RelationshipId);
        main.DocumentSettingsPart?.Settings?.RemoveAllChildren<TrackRevisions>();
        return $"Accepted {accepted} revision elements. Removed {comments} comments including replies. Track Changes is off.";
    }

    // Inspect serialized parts independently, including stories we do not edit.
    public static void Verify(string path)
    {
        using var archive=System.IO.Compression.ZipFile.OpenRead(path);
        var settings=new System.Xml.XmlReaderSettings {DtdProcessing=System.Xml.DtdProcessing.Prohibit,XmlResolver=null};
        foreach(var entry in archive.Entries)
        {
            if(!entry.FullName.EndsWith(".xml",StringComparison.OrdinalIgnoreCase) &&
               !entry.FullName.EndsWith(".rels",StringComparison.OrdinalIgnoreCase)) continue;
            using var stream=entry.Open();
            using var reader=System.Xml.XmlReader.Create(stream,settings);
            while(reader.Read())
            {
                if(reader.NodeType!=System.Xml.XmlNodeType.Element) continue;
                string name=reader.LocalName;
                bool relationship=reader.NamespaceURI=="http://schemas.openxmlformats.org/package/2006/relationships" &&
                    name=="Relationship" && ReviewParts.Contains(reader.GetAttribute("Type")?.Split('/')[^1]??"");
                bool word=reader.NamespaceURI=="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ||
                    reader.NamespaceURI.StartsWith("http://schemas.microsoft.com/office/word/");
                if(relationship || word && (ReviewParts.Contains(name) ||
                    name is "comment" or "commentsEx" or "commentReference" or "commentRangeStart" or "commentRangeEnd" or
                        "trackRevisions" or "ins" or "del" or "delText" or "delInstrText" or "moveFrom" or "moveTo" or
                        "cellIns" or "cellDel" or "cellMerge" or "conflictIns" or "conflictDel" ||
                    name.EndsWith("Change") || name.StartsWith("moveFromRange") || name.StartsWith("moveToRange") ||
                    name.StartsWith("customXml") && name.Contains("Range")))
                    throw new InvalidDataException($"Review data remains in {entry.FullName} ({name}). Resolve the review in Word and export again.");
            }
        }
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
