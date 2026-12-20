using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Wordprocessing;

static class MarkdownCheck
{
    public static List<string?> Validate(string path, Styles styles, IReadOnlyList<RoundTrip.Outline.WordHeading>? headings = null)
    {
        var lines = File.ReadAllLines(path).Select((s,i)=>(text:s.Trim(),line:i+1))
            .Where(x=>x.text.Length>0).ToArray();
        var targets=new Dictionary<string,string>();
        List<string?> singleIds=[];
        HashSet<string> bookmarkIds=new(StringComparer.OrdinalIgnoreCase);
        HashSet<string> titles=[];
        HashSet<string> repeated=[];
        var references=new List<(int line,string kind,string id)>();
        if (headings != null)
            foreach (var h in headings) targets.TryAdd(h.Id,"Section");
        int toc=0, section=0;
        bool chapter=false;
        string appendix="";
        static void Error(int line,string message) => throw new InvalidDataException($"Line {line}: {message}");
        for(int i=0;i<lines.Length;i++)
        {
            var (text,line)=lines[i];
            var prev=i==0 ? "" : lines[i-1].text;
            var next=i+1==lines.Length ? "" : lines[i+1].text;
            if(text=="<!-- toc:start -->") { toc=line; continue; }
            if(text=="<!-- toc:end -->") { toc=0; continue; }
            if(toc!=0) continue;
            if(text=="<!-- section:start orientation=landscape -->")
            {
                if(section!=0) Error(line,"Nested landscape section");
                section=line;
            }
            if(text=="<!-- section:end -->")
            {
                if(section==0) Error(line,"Unexpected section:end");
                section=0;
            }
            if(Regex.IsMatch(text,@"^#{1,6} "))
            {
                var explicitId=HeadingIds.Explicit.Match(text);
                text=HeadingIds.WithoutId(text);
                var title=text.TrimStart('#').Trim().Split(" {")[0];
                var slug=HeadingIds.Slug(title);
                if(headings==null)
                {
                    if(!titles.Add(slug)) repeated.Add(slug);
                    string? id=explicitId.Success ? explicitId.Groups[1].Value : null;
                    singleIds.Add(id);
                    var key=id ?? (text.Contains("{appendix=") ? slug+"-appendix"+char.ToLowerInvariant(text[^2]) : slug);
                    if(key.Length>37 && id!=null) Error(line,"Heading ID exceeds 37 characters.");
                    if(!bookmarkIds.Add(key.Replace('-','_')) || !targets.TryAdd(key,"Section"))
                        Error(line,"Duplicate heading ID "+key+". Use distinct explicit IDs.");
                }
                else targets.TryAdd(slug,"Section");
                if(text.StartsWith("# "))
                {
                    var marker=Regex.Match(text,@" \{([\w-]+)=([A-Z])\}$");
                    if(text.Contains(" {") && !text.EndsWith('}')) Error(line,"Missing closing brace on heading marker");
                    if(!marker.Success && appendix!="") Error(line,"Missing appendix marker on level-1 heading");
                    if(marker.Success)
                    {
                        var key=marker.Groups[1].Value;
                        var letter=marker.Groups[2].Value;
                        if(key=="appendix-title")
                        {
                            if(!styles.Elements<Style>().Any(s=>s.StyleId?.Value=="Supplement"+letter+"Level1"))
                                Error(line,"Template has no styles for Appendix "+letter);
                            appendix=letter;
                            chapter=false;
                            continue;
                        }
                        if(key!="appendix") Error(line,"Unknown heading attribute "+key);
                        if(appendix=="") Error(line,"Missing title for Appendix "+letter);
                        if(letter!=appendix) Error(line,$"Section {letter} is under Appendix {appendix}");
                    }
                    chapter=true;
                }
            }
            if(text=="<!-- no caption -->" && next.StartsWith("Table:"))
                Error(line,"Table has both a caption and a no caption marker");
            if(text.StartsWith('|') && Regex.IsMatch(next,@"^\|\s*:?-{2,}") &&
                !prev.StartsWith("Table: ") && prev!="<!-- no caption -->")
            {
                if(Regex.IsMatch(prev,@"^[A-Za-z]{4,7}: ")) Error(lines[i-1].line,"Possible misspelled Table: caption");
                Error(line,"Table has no caption");
            }
            if(text.StartsWith("Table: ") || text.StartsWith("Figure: "))
            {
                var kind=text.Split(':')[0];
                if(!chapter) Error(line,"Caption before first numbered heading");
                var title=text[(kind.Length+1)..].Trim();
                var id=Regex.Match(title,@" \{#([\w-]+)\}$");
                if(id.Success)
                {
                    if(!targets.TryAdd(id.Groups[1].Value,kind)) Error(line,"Duplicate ID "+id.Groups[1].Value);
                    title=title[..id.Index];
                }
                if(Regex.IsMatch(title,@"^[A-Z]?\d+[-‑]\d+\b")) Error(line,"Remove typed caption number");
                if(title.EndsWith('.') || title.EndsWith(',')) Error(line,"Caption ends with a period or comma");
                if(kind=="Table" && next.StartsWith("<!--") && !next.StartsWith("<!-- locked:table-")) Error(lines[i+1].line,"Place the comment above the caption");
                if(kind=="Table" && !next.StartsWith('|') && !next.StartsWith("<!-- locked:table-")) Error(line,"Caption needs a table directly below");
                if(kind=="Figure" && !prev.StartsWith("![") && !prev.StartsWith("<!-- locked:")) Error(line,"Figure caption must follow its image");
            }
            foreach(Match m in Regex.Matches(text,@"\[(Table|Figure|Section)\]\(#([^)]+)\)"))
                references.Add((line,m.Groups[1].Value,m.Groups[2].Value));
        }
        if(toc!=0) Error(toc,"Missing toc:end");
        if(section!=0) Error(section,"Missing section:end");
        foreach(var (line,kind,id) in references)
        {
            if(repeated.Contains(id) && !targets.ContainsKey(id))
                Error(line,"Ambiguous heading reference "+id+". Use a distinct explicit ID.");
            if(!targets.TryGetValue(id,out var actual)) Error(line,"Missing reference target "+id);
            if(actual!=kind) Error(line,$"Reference says {kind} but {id} is a {actual}");
        }
        return singleIds;
    }
}
