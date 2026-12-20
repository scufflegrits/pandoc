using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

// A body-level end closes a range after an entire block. Only move it when
// both paragraphs can be located independently of their original indices.
sealed record BodyBookmark(BookmarkStart Start, BookmarkEnd End, string First, string Last, AppendixBoundary? Boundary)
{
    static string Content(Paragraph p) => string.Concat(p.Descendants<Text>().Select(t=>t.Text));

    static Paragraph Locate(IEnumerable<OpenXmlElement> blocks,string text,string endpoint)
    {
        var matches=blocks.OfType<Paragraph>().Where(p=>Content(p)==text).Take(2).ToArray();
        if(string.IsNullOrWhiteSpace(text) || matches.Length!=1)
            throw new InvalidDataException($"Body bookmark {endpoint} paragraph is empty, missing or duplicated.");
        return matches[0];
    }

    public static BookmarkStart MatchingStart(Body body,BookmarkEnd end)
    {
        var starts=body.Descendants<BookmarkStart>().Where(s=>s.Id?.Value==end.Id?.Value).ToArray();
        if(!int.TryParse(end.Id?.Value,out _) || starts.Length!=1 ||
            body.Descendants<BookmarkEnd>().Count(e=>e.Id?.Value==end.Id?.Value)!=1 ||
            starts[0].Name?.Value is not {Length:>0} name ||
            body.Descendants<BookmarkStart>().Count(s=>string.Equals(s.Name?.Value,name,StringComparison.OrdinalIgnoreCase))!=1)
            throw new InvalidDataException("Body bookmark needs one matching start, end and unique name.");
        return starts[0];
    }

    public static BodyBookmark? Read(Body body,OpenXmlElement[] blocks,BookmarkEnd end)
    {
        var mark=MatchingStart(body,end);
        // The range that ends after the blank owns all starts on that
        // blank, including endpoints that Word moved between paragraphs.
        if(mark.Parent is Paragraph blank && blank.PreviousSibling() is Table &&
            blank.NextSibling() is BookmarkEnd owner &&
            blocks.TakeWhile(b=>b!=end).Contains(owner) &&
            blank.ChildElements.All(x=>x is ParagraphProperties or BookmarkStart))
            return null;
        var prior=blocks.TakeWhile(b=>b!=end).Where(b=>b is not BookmarkEnd).ToList();
        if(mark.Parent is not Paragraph first || !prior.Contains(first) || prior.LastOrDefault() is not Paragraph last ||
            first.ChildElements.TakeWhile(c=>c!=mark).Any(c=>c is not (ParagraphProperties or BookmarkStart)))
            throw new InvalidDataException("Body bookmark must start at the beginning of an editable paragraph and end after a paragraph.");
        Locate(blocks,Content(first),"start");
        var boundary=Content(last)=="" ? new AppendixBoundary(body,last,end) : null;
        Locate(blocks,boundary?.Title ?? Content(last),"end");
        return new((BookmarkStart)mark.CloneNode(true),(BookmarkEnd)end.CloneNode(true),Content(first),boundary?.Title ?? Content(last),boundary);
    }

    public static void CheckConflict(Body body,BookmarkStart start)
    {
        if(body.Descendants<BookmarkStart>().Any(b=>b.Id?.Value==start.Id?.Value ||
            string.Equals(b.Name?.Value,start.Name?.Value,StringComparison.OrdinalIgnoreCase)))
            throw new InvalidDataException("Conflicting body bookmark.");
    }

    public static void Restore(Body body,Paragraph front,List<BodyBookmark> ranges)
    {
        if(ranges.Count==0) return;
        var blocks=front.ElementsAfter().ToList();
        foreach(var range in ranges.AsEnumerable().Reverse())
        {
            var first=Locate(blocks,range.First,"start");
            var last=Locate(blocks,range.Last,"end");
            if(blocks.IndexOf(first)>blocks.IndexOf(last))
                throw new InvalidDataException("Reversed body bookmark.");
            CheckConflict(body,range.Start);
            if(range.Boundary!=null) last=range.Boundary.Restore(body,first,last);
            first.InsertAt(range.Start,first.ParagraphProperties==null?0:1);
            last.InsertAfterSelf(range.End);
        }
    }
}
