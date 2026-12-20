using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using RoundTrip.Outline;

sealed record AppendixCaption(string Kind, string? Id, string Title, string? Section)
{
    public string Description => $"DOCX024 {Kind} {Id ?? Title} uses chapter numbering. Rebuild under {Section}.";

    // Read field instructions in document order. Word may split one code
    // across runs or mix simple and complex fields in the same caption.
    public static IEnumerable<string> Instructions(Paragraph p)
    {
        var stack=new Stack<StringBuilder>();
        foreach(var element in p.Descendants())
        {
            if(element is SimpleField simple) yield return simple.Instruction?.Value?.Trim()??"";
            if(element is FieldChar field)
            {
                if(field.FieldCharType?.Value==FieldCharValues.Begin) stack.Push(new());
                if(field.FieldCharType?.Value==FieldCharValues.End && stack.Count>0) yield return stack.Pop().ToString().Trim();
            }
            if(element is FieldCode code && stack.Count>0) stack.Peek().Append(code.Text);
        }
        if(stack.Count>0) yield return "UNCLOSED";
    }

    static string TextOf(Paragraph p)=>string.Concat(p.Descendants<Text>().Select(t=>t.Text));

    // The section is inferred from styles, never from stale displayed numbers.
    // An unknown numbered heading can change the target, so stop guessing.
    public static Dictionary<Paragraph,AppendixCaption> Scan(IEnumerable<OpenXmlElement> blocks,
        Func<Paragraph,string> role, IReadOnlyDictionary<string,Style> styles)
    {
        Dictionary<Paragraph,AppendixCaption> result=[];
        string? letter=null;
        int number=0;
        bool uncertain=false;
        foreach(var p in blocks.OfType<Paragraph>())
        {
            var key=role(p);
            if(key=="SupplementTitle")
            {
                var title=Regex.Match(TextOf(p),@"^Appendix ([A-Z]) – .+");
                letter=title.Groups[1].Value;
                number=0;
                uncertain=!title.Success;
                continue;
            }
            if(letter==null) continue;
            var heading=Regex.Match(key,@"^Supplement([A-Z])Level([1-6])$");
            if(heading.Success)
            {
                if(heading.Groups[1].Value!=letter || string.IsNullOrWhiteSpace(TextOf(p))) uncertain=true;
                if(heading.Groups[2].Value=="1") number++;
                continue;
            }
            var fields=Instructions(p).ToArray();
            if(!fields.Any(f=>Regex.IsMatch(f,@"^STYLEREF\s+1(?:\s|$)")))
            {
                if(key.StartsWith("Heading") || key.StartsWith("Supplement") ||
                   p.ParagraphProperties?.GetFirstChild<OutlineLevel>()!=null ||
                   (styles.TryGetValue(key,out var style) &&
                    (style.Descendants<OutlineLevel>().Any() || style.Descendants<NumberingProperties>().Any())))
                    uncertain=true;
                continue;
            }
            var parts=TextOf(p).Split("  ",2);
            var kind=parts[0].Split(' ')[0];
            bool valid=!uncertain && number>0 && kind is "Table" or "Figure" &&
                parts.Length==2 && !string.IsNullOrWhiteSpace(parts[1]) &&
                fields.Length==2 && Regex.IsMatch(fields[0],@"^STYLEREF\s+1\s+\\s$") &&
                Regex.IsMatch(fields[1],@"^SEQ\s+"+kind+@"(?:\s+\\\*\s+ARABIC)?(?:\s+\\s\s+1)?$");
            result[p]=new(kind,HeadingIds.Existing(p),parts.Last(),valid ? letter+number : null);
        }
        return result;
    }

    public static IEnumerable<Change> Verify(Body body, StyleProfile profile, IEnumerable<AppendixCaption> planned)
    {
        var pending=planned.ToList();
        if(pending.Count==0) yield break;
        string? letter=null;
        int section=0;
        var front=body.Elements<Paragraph>().Last(p=>p.Descendants<PageNumberType>()
            .Any(n=>n.Format?.Value==NumberFormatValues.LowerRoman));
        foreach(var p in front.ElementsAfter().OfType<Paragraph>())
        {
            var key=p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
            if(key==profile.Actual("SupplementTitle"))
            {
                letter=TextOf(p)["Appendix ".Length].ToString();
                section=0;
                continue;
            }
            if(letter==null) continue;
            string role="Supplement"+letter+"Level1";
            if(key==profile.Actual(role)) { section++; continue; }
            var fields=Instructions(p).ToArray();
            if(!fields.Any(f=>f.StartsWith("SEQ "))) continue;
            var id=HeadingIds.Existing(p);
            var parts=TextOf(p).Split("  ",2);
            var caption=pending.FirstOrDefault(c=>c.Kind==parts[0].Split(' ')[0] &&
                (c.Id!=null ? c.Id==id : id==null && c.Title==parts.Last()));
            if(caption==null) continue;
            var expected=profile.Display(role,"Supplement "+letter+" Level 1");
            if(section==0 || fields.Length!=2 || fields[0]!=$"STYLEREF \"{expected}\" \\n" ||
               fields[1]!=$"SEQ {caption.Kind} \\* ARABIC" ||
               p.Elements<SimpleField>().FirstOrDefault()?.InnerText!=letter+section)
                throw new InvalidDataException("DOCX024 could not verify the rebuilt appendix caption.");
            pending.Remove(caption);
            yield return new("corrected",id ?? caption.Title,From:"main chapter",To:letter+section,
                Reason:$"DOCX024 rebuilt {caption.Kind} numbering under {letter}{section}.");
        }
    }
}
