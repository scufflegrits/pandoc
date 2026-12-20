using System.Text.RegularExpressions;

static class Contents
{
    public static IEnumerable<string> Add(string[] lines)
    {
        yield return "<!-- toc:start -->";
        yield return "";
        foreach(var line in lines)
        {
            var m=HeadingIds.Heading.Match(HeadingIds.WithoutId(line));
            if(!m.Success) continue;
            var title=m.Groups[2].Value;
            var explicitId=HeadingIds.Explicit.Match(line);
            var key=HeadingIds.Slug(title);
            if(explicitId.Success) key=explicitId.Groups[1].Value;
            else if(m.Groups[3].Success) key+="-"+m.Groups[3].Value+m.Groups[4].Value.ToLowerInvariant();
            yield return new string(' ',2*(m.Groups[1].Length-1))+$"- [{title}](#{key})";
        }
        yield return "";
        yield return "<!-- toc:end -->";
        yield return "";
        foreach(var line in lines) yield return line;
    }
}
