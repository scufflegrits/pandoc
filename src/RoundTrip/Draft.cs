using System.Text.RegularExpressions;

static class Draft
{
    public static string Prepare(Locked locked,string path,string temp,string token,bool final,string report, Action<string>? onWarning = null)
    {
        var lines=File.ReadAllLines(path);
        var warnings=new List<string>();
        var marks=(Environment.GetEnvironmentVariable("ROUNDTRIP_MARKS")??"PUBLIC,SAMPLE")
            .Split(',',StringSplitOptions.TrimEntries|StringSplitOptions.RemoveEmptyEntries);
        bool Marked(string s)=>marks.Any(m=>s.Contains("("+m+")"));
        bool portions=lines.Any(Marked), toc=false;
        for(int i=0;i<lines.Length;i++)
        {
            var s=lines[i].Trim();
            if(s=="<!-- toc:start -->") toc=true;
            if(toc) { lines[i]=""; if(s=="<!-- toc:end -->") toc=false; continue; }
            if(s.Length==0) continue;
            void Warn(string message)=>warnings.Add($"Line {i+1}: {message}");
            if(s.Contains("[caption needed]")) Warn("Caption needed");
            if(s.StartsWith("<!-- review:")) Warn(s[5..^3].Trim());
            if(s.Contains("==")) Warn("Highlighted text may be an instruction");
            if(Regex.IsMatch(s,@"^## (Definitions|Abbreviations|Referenced Documents|Revision Record)$")
                && (lines.Skip(i+1).FirstOrDefault(x=>x.Trim()!="")??"#").StartsWith('#'))
                Warn("Empty standard section");
            if(portions && !s.StartsWith("<!--") &&
                s.Trim('|').Split('|').Any(c=>!Marked(c) && c.Any(char.IsLetterOrDigit)))
                Warn("Missing portion mark");
            if(s.StartsWith(@"Table\:") || s.StartsWith(@"Figure\:"))
                lines[i]=token+"Literal"+s.Replace(@"\:",":");
        }
        locked.Validate(lines,warnings);
        File.WriteAllLines(report,warnings);
        foreach(var warning in warnings)
            if (onWarning == null) Console.Error.WriteLine(warning);
            else onWarning(warning);
        if(final && warnings.Count>0) throw new InvalidDataException("Final output blocked by warnings");
        var input=Path.Combine(temp,"draft.md");
        File.WriteAllLines(input,lines);
        return input;
    }
}
