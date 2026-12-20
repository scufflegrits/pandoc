using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

// A body-level end closes a range after an entire block. Only move it when
// both paragraphs can be located independently of their original indices.
sealed record BodyBookmark(BookmarkStart Start, BookmarkEnd End, string First, string Last)
{
    static string Content(Paragraph p) => string.Concat(p.Descendants<Text>().Select(t=>t.Text));

    static Paragraph Locate(IEnumerable<OpenXmlElement> blocks,string text)
    {
        var matches=blocks.OfType<Paragraph>().Where(p=>Content(p)==text).Take(2).ToArray();
        if(string.IsNullOrWhiteSpace(text) || matches.Length!=1)
            throw new InvalidDataException("Body bookmark needs unique, unchanged paragraphs at both ends.");
        return matches[0];
    }

    public static BodyBookmark Read(Body body,OpenXmlElement[] blocks,BookmarkEnd end)
    {
        var starts=body.Descendants<BookmarkStart>().Where(s=>s.Id?.Value==end.Id?.Value).ToArray();
        if(!int.TryParse(end.Id?.Value,out _) || starts.Length!=1 ||
            body.Descendants<BookmarkEnd>().Count(e=>e.Id?.Value==end.Id?.Value)!=1 ||
            starts[0].Name?.Value is not {Length:>0} name ||
            body.Descendants<BookmarkStart>().Count(s=>string.Equals(s.Name?.Value,name,StringComparison.OrdinalIgnoreCase))!=1)
            throw new InvalidDataException("Body bookmark needs one matching start, end and unique name.");
        var mark=starts[0];
        var prior=blocks.TakeWhile(b=>b!=end).Where(b=>b is not BookmarkEnd).ToList();
        if(mark.Parent is not Paragraph first || !prior.Contains(first) || prior.LastOrDefault() is not Paragraph last ||
            first.ChildElements.TakeWhile(c=>c!=mark).Any(c=>c is not (ParagraphProperties or BookmarkStart)))
            throw new InvalidDataException("Body bookmark must start at the beginning of an editable paragraph and end after a paragraph.");
        Locate(blocks,Content(first));
        Locate(blocks,Content(last));
        return new((BookmarkStart)mark.CloneNode(true),(BookmarkEnd)end.CloneNode(true),Content(first),Content(last));
    }

    public static void Restore(Body body,Paragraph front,List<BodyBookmark> ranges)
    {
        if(ranges.Count==0) return;
        var blocks=front.ElementsAfter().ToList();
        foreach(var range in ranges.AsEnumerable().Reverse())
        {
            var first=Locate(blocks,range.First);
            var last=Locate(blocks,range.Last);
            if(blocks.IndexOf(first)>blocks.IndexOf(last) ||
                body.Descendants<BookmarkStart>().Any(b=>b.Id?.Value==range.Start.Id?.Value ||
                    string.Equals(b.Name?.Value,range.Start.Name?.Value,StringComparison.OrdinalIgnoreCase)))
                throw new InvalidDataException("Reversed or conflicting body bookmark.");
            first.InsertAt(range.Start,first.ParagraphProperties==null?0:1);
            last.InsertAfterSelf(range.End);
        }
    }
}
