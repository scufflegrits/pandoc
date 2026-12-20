using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Wordprocessing;

// Collect Word targets before Pandoc drops bookmarks. Assign missing IDs
// only after every existing target (including captions) has been reserved.
sealed class HeadingIds
{
    readonly Queue<string?> originals = [];
    readonly HashSet<string> reserved = new(StringComparer.OrdinalIgnoreCase);

    public static string? Existing(Paragraph p)
    {
        var native=p.Elements<BookmarkStart>().Select(b=>b.Name?.Value)
            .FirstOrDefault(n=>n?.StartsWith("_Ref",StringComparison.Ordinal)==true);
        return Projection.Key(p) ?? (native==null ? null : "ref-"+native[4..]);
    }

    public void Remember(Paragraph p)
    {
        var style=p.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? "";
        var key=Existing(p);
        if(key!=null) reserved.Add(key);
        if(Regex.IsMatch(style,@"^(Heading[1-6]|SupplementTitle|Supplement[A-Z]Level[1-6])$"))
            originals.Enqueue(key);
    }

    static string Stem(string title)
    {
        var stem=Regex.Replace(title.ToLowerInvariant(),"[^a-z0-9]+","-").Trim('-');
        if(stem.Length==0) return "section";
        return stem.Length>30 ? stem[..30] : stem;
    }

    public static string Slug(string title) =>
        Regex.Replace(title.ToLowerInvariant(),@"[^\p{L}\p{N} _-]","").Replace(' ','-');

    public static readonly Regex Heading = new(@"^(#{1,6}) (.+?)(?: \{(appendix(?:-title)?)=([A-Z])\})?$");
    public static readonly Regex Explicit = new(@" \{#([A-Za-z0-9_-]+)(?= appendix(?:-title)?=[A-Z]\}$|\}$)");

    public static string WithoutId(string line)
    {
        var m=Explicit.Match(line);
        if(!m.Success) return line;
        var rest=line[(m.Index+m.Length)..];
        return line[..m.Index]+(rest=="}" ? "" : " {"+rest[1..]);
    }

    public Queue<string> Resolve(string[] lines,bool single)
    {
        var entries=lines.Select((line,i)=>(m:Heading.Match(line),i)).Where(x=>x.m.Success).ToArray();
        if(entries.Length!=originals.Count)
            throw new InvalidDataException("Source headings changed during projection.");
        var repeated=entries.GroupBy(x=>Stem(x.m.Groups[2].Value)).Where(g=>g.Count()>1)
            .Select(g=>g.Key).ToHashSet();
        reserved.UnionWith(repeated);
        HashSet<string> assigned=new(StringComparer.OrdinalIgnoreCase);
        Queue<string> result=[];
        foreach(var (m,i) in entries)
        {
            var title=m.Groups[2].Value;
            var stem=Stem(title);
            var fallback=Slug(title);
            if(m.Groups[3].Success) fallback+="-"+m.Groups[3].Value+m.Groups[4].Value.ToLowerInvariant();
            var id=originals.Dequeue();
            if(id==null)
            {
                if(single && !repeated.Contains(stem) && Regex.IsMatch(fallback,"^[a-z0-9-]{1,37}$") &&
                    reserved.Add(fallback)) id=fallback;
                else
                {
                    id=stem;
                    for(int n=2; !reserved.Add(id); n++) id=stem+"-"+n;
                }
            }
            if(!assigned.Add(id.Replace('-','_')))
                throw new InvalidDataException("Duplicate heading bookmark "+id+". Assign distinct targets in Word.");
            result.Enqueue(id);
            if(single && (id!=fallback || repeated.Contains(stem)))
            {
                var marker=m.Groups[3].Success ? " "+m.Groups[3].Value+"="+m.Groups[4].Value : "";
                lines[i]=m.Groups[1].Value+" "+title+" {#"+id+marker+"}";
            }
        }
        return result;
    }
}
