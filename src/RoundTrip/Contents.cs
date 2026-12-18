using System.Text.RegularExpressions;

static class Contents
{
    public static IEnumerable<string> Add(string[] lines)
    {
        yield return "<!-- toc:start -->";
        yield return "";
        foreach(var line in lines)
        {
            var m=Regex.Match(line,@"^(#{1,6}) (.+?)(?: \{(appendix(?:-title)?)=([A-Z])\})?$");
            if(!m.Success) continue;
            var title=m.Groups[2].Value;
            var key=Regex.Replace(title.ToLowerInvariant(),@"[^\p{L}\p{N} _-]","").Replace(' ','-');
            if(m.Groups[3].Success) key+="-"+m.Groups[3].Value+m.Groups[4].Value.ToLowerInvariant();
            yield return new string(' ',2*(m.Groups[1].Length-1))+$"- [{title}](#{key})";
        }
        yield return "";
        yield return "<!-- toc:end -->";
        yield return "";
        foreach(var line in lines) yield return line;
    }
}
