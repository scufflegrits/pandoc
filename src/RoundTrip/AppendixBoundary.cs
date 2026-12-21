using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

// A blank after a table can be the intersection of several hidden Word
// ranges. Pandoc drops it. Keep the markers and their exact destinations
// on the source side, and restore only against unchanged structural anchors.
sealed class AppendixBoundary
{
    public Paragraph Blank { get; }
    public Paragraph Break { get; }
    readonly string title;
    readonly string?[] cells;
    readonly List<Destination> destinations = [];
    sealed record Destination(BookmarkEnd End, string Text, string? Following, int Count, int Index, int Offset);

    static InvalidDataException Invalid(string reason) =>
        new("Body bookmark at appendix boundary: "+reason+".");
    static string TextOf(OpenXmlElement p) => string.Concat(p.Descendants<Text>().Select(t=>t.Text));
    static string?[] Cells(Table table) => table.Elements<TableRow>()
        .SelectMany(r=>r.Elements<TableCell>().Select<TableCell,string?>(TextOf).Prepend(null)).ToArray();

    static Paragraph[] Matches(Paragraph heading, string value) =>
        heading.ElementsAfter().Prepend(heading).OfType<Paragraph>()
            .Where(p=>TextOf(p)==value).ToArray();

    static string? Following(Paragraph p)
    {
        if (p.NextSibling() is not Paragraph next) return null;
        if (!AppendixCaption.Instructions(next).Any(code=>code.StartsWith("REF ")))
            return TextOf(next);
        // Compare live targets and prose, independent of cached Word numbers.
        // Keep a separate namespace so literal Markdown cannot impersonate a field.
        var copy=(Paragraph)next.CloneNode(true);
        var projection=new Projection(Guid.NewGuid().ToString("N"));
        projection.Fields(copy);
        var text=projection.Restore(TextOf(copy));
        return "\0REF:"+string.Join(" ",text.Split(' ',StringSplitOptions.RemoveEmptyEntries));
    }

    // Context must identify exactly one paragraph. Count and index are
    // additional guards against deleting or exchanging repeated targets.
    static Paragraph Resolve(Paragraph heading, Destination d)
    {
        var matches=Matches(heading,d.Text);
        if(matches.Length!=d.Count || (d.Count>1 &&
            (matches.Count(p=>Following(p)==d.Following)!=1 ||
             Following(matches[d.Index])!=d.Following)))
            throw Invalid("overlapping endpoint changed or ambiguous");
        return matches[d.Index];
    }

    public AppendixBoundary(Body body, Paragraph blank, BookmarkEnd end)
    {
        Blank=blank;
        if(blank.PreviousSibling() is not Table table || blank.NextSibling()!=end ||
            blank.ChildElements.Any(x=>x is not (ParagraphProperties or BookmarkStart)) ||
            blank.ParagraphProperties?.SectionProperties!=null ||
            end.NextSibling() is not Paragraph br || br.ParagraphProperties?.SectionProperties==null ||
            br.ChildElements.Any(x=>x is not ParagraphProperties) ||
            br.NextSibling() is not Paragraph heading || !TextOf(heading).StartsWith("Appendix "))
            throw Invalid("empty end needs a table, blank paragraph, section break and appendix title");
        Break=br;
        title=TextOf(heading);
        cells=Cells(table);
        var starts=blank.Elements<BookmarkStart>().ToArray();
        if(starts.Length==0) throw Invalid("blank endpoint has no overlapping ranges");
        var targets=new Dictionary<Paragraph,List<BookmarkEnd>>();
        foreach(var start in starts)
        {
            var finish=body.Descendants<BookmarkEnd>().Where(e=>e.Id?.Value==start.Id?.Value).ToArray();
            if(finish.Length!=1 || BodyBookmark.MatchingStart(body,finish[0])!=start)
                throw Invalid("overlapping range needs a unique endpoint");
            var marker=finish[0];
            // Word may save offset zero between blocks. An intervening
            // table or break must never be skipped to find the paragraph.
            var target=marker.Parent==body
                ? marker.ElementsAfter().FirstOrDefault(x=>x is not BookmarkEnd)
                : marker.Parent;
            if(target is not Paragraph paragraph || paragraph.Parent!=body)
                throw Invalid("overlapping range needs a paragraph endpoint");
            targets.TryAdd(paragraph,[]);
            targets[paragraph].Add(marker);
        }
        foreach(var p in heading.ElementsAfter().Prepend(heading).OfType<Paragraph>())
        {
            if(!targets.TryGetValue(p,out var markers)) continue;
            var between=p.ElementsBefore().Reverse().TakeWhile(x=>x is BookmarkEnd).Cast<BookmarkEnd>().Reverse();
            foreach(var finish in between.Concat(p.Elements<BookmarkEnd>()).Where(markers.Contains))
            {
                var value=TextOf(p);
                if(string.IsNullOrWhiteSpace(value)) throw Invalid("empty overlapping endpoint");
                var matches=Matches(heading,value);
                var next=matches.Length>1 ? Following(p) : null;
                if(matches.Length>1 && string.IsNullOrWhiteSpace(next))
                    throw Invalid("duplicate endpoint needs following text");
                var before=finish.Parent==body ? [] : finish.ElementsBefore().ToList();
                if(before.Any(n=>n is not (Run or ParagraphProperties or BookmarkStart or BookmarkEnd)) ||
                   before.OfType<Run>().Any(r=>r.ChildElements.Any(x=>x is not (RunProperties or Text or LastRenderedPageBreak))))
                    throw Invalid("unsupported content before overlapping endpoint");
                var destination=new Destination((BookmarkEnd)finish.CloneNode(true),value,next,
                    matches.Length,Array.IndexOf(matches,p),before.Sum(n=>TextOf(n).Length));
                Resolve(heading,destination);
                destinations.Add(destination);
            }
        }
        if(destinations.Count!=starts.Length) throw Invalid("overlapping range ends before appendix");
    }

    public Paragraph Restore(Body body, Paragraph first, Paragraph heading)
    {
        if(TextOf(heading)!=title || heading.PreviousSibling() is not Paragraph br ||
            br.ParagraphProperties?.SectionProperties==null || br.ChildElements.Any(x=>x is not ParagraphProperties) ||
            br.PreviousSibling() is not Table table || !Cells(table).SequenceEqual(cells) ||
            !table.ElementsBefore().Contains(first))
            throw Invalid("table, break or title changed");
        var copy=(Paragraph)Blank.CloneNode(true);
        foreach(var start in copy.Elements<BookmarkStart>())
            BodyBookmark.CheckConflict(body,start);
        br.InsertBeforeSelf(copy);
        var previous=heading;
        foreach(var d in destinations)
        {
            var target=Resolve(heading,d);
            if(target!=previous && !target.ElementsBefore().Contains(previous))
                throw Invalid("overlapping endpoints reordered");
            InsertEnd(target,d.Offset,d.End);
            previous=target;
        }
        return copy;
    }

    // The builder may combine the original runs. Split plain text only,
    // preserving run formatting and significant spaces on both sides.
    static void InsertEnd(Paragraph p,int offset,BookmarkEnd end)
    {
        foreach(var child in p.ChildElements)
        {
            if(child is ParagraphProperties or BookmarkStart or BookmarkEnd) continue;
            if(offset==0) { child.InsertBeforeSelf(end); return; }
            if(child is not Run run || run.ChildElements.Any(x=>x is not (RunProperties or Text)))
                throw Invalid("cannot place endpoint inside a field or object");
            int length=TextOf(run).Length;
            if(offset<length)
            {
                var text=TextOf(run);
                var suffix=(Run)run.CloneNode(true);
                run.RemoveAllChildren<Text>();
                suffix.RemoveAllChildren<Text>();
                run.Append(new Text(text[..offset]){Space=SpaceProcessingModeValues.Preserve});
                suffix.Append(new Text(text[offset..]){Space=SpaceProcessingModeValues.Preserve});
                run.InsertAfterSelf(suffix);
                suffix.InsertBeforeSelf(end);
                return;
            }
            offset-=length;
        }
        if(offset!=0) throw Invalid("endpoint out of bounds");
        p.Append(end);
    }

    public string Title => title;
}
