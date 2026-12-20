using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

sealed class Supplements
{
    string letter = "";
    readonly int[] counts = new int[6];
    int depth;
    public string SectionNumber => letter+string.Join(".",counts[..depth]);
    readonly HashSet<string> used = new();
    public bool Active => letter.Length!=0;
    public string Prefix => letter+counts[0];
    public string Reference => $" STYLEREF \"Supplement {letter} Level 1\" \\n ";

    public void Finish()
    {
        if (Active && counts[0]==0) throw new InvalidDataException("Missing section for appendix "+letter);
    }

    public bool Heading(Paragraph p,string token,string style)
    {
        var parts=p.InnerText.Split(token);
        if (parts.Length>2 || parts[0].Contains("{appendix"))
            throw new InvalidDataException("Invalid appendix marker");
        var marker=parts.Length==2 ? parts[1] : "";
        if (!Active && marker=="") return false;
        var title=parts[0].TrimEnd();
        if (title=="") throw new InvalidDataException("Empty heading");
        string key;
        if (marker.StartsWith("appendix-title="))
        {
            Finish();
            letter=marker[^1..];
            if (!used.Add(letter)) throw new InvalidDataException("Repeated appendix "+letter);
            Array.Clear(counts);
            depth=0;
            key="SupplementTitle";
            title=$"Appendix {letter} – {title}";
        }
        else
        {
            if (!Active || (style=="Heading1" && marker!="appendix="+letter))
                throw new InvalidDataException("Missing or mismatched appendix marker on "+title);
            depth=int.Parse(style[7..]);
            if(depth<1 || depth>counts.Length || (depth>1 && counts[depth-2]==0))
                throw new InvalidDataException("Use consecutive appendix heading levels 1 through 6.");
            counts[depth-1]++;
            Array.Clear(counts,depth,counts.Length-depth);
            Finish();
            key="Supplement"+letter+"Level"+style[7..];
        }
        p.RemoveAllChildren();
        p.Append(new ParagraphProperties(new ParagraphStyleId {Val=key}),new Run(new Text(title)));
        if (key!="SupplementTitle" && style=="Heading1")
            foreach(var label in new[]{"Table","Figure"})
                p.Append(new SimpleField {Instruction=$@" SEQ {label} \r 0 \h "});
        return true;
    }

    public static bool Project(Paragraph p,string token)
    {
        var key=p.ParagraphProperties?.ParagraphStyleId?.Val?.Value ?? "";
        if (!key.StartsWith("Supplement")) return false;
        var text=string.Concat(p.Descendants<Text>().Select(t=>t.Text));
        var depth="1";
        if (key=="SupplementTitle")
        {
            var match=Regex.Match(text,@"^Appendix ([A-Z]) – (.+)$");
            if (!match.Success) throw new InvalidDataException("Invalid appendix title");
            text=match.Groups[2].Value+token+"Title"+match.Groups[1].Value;
        }
        else
        {
            var match=Regex.Match(key,@"^Supplement([A-Z])Level([1-6])$");
            if (!match.Success) throw new InvalidDataException("Unknown appendix style "+key);
            depth=match.Groups[2].Value;
            if (depth=="1") text+=token+"Section"+match.Groups[1].Value;
        }
        foreach(var child in p.ChildElements.Where(c=>c is not ParagraphProperties).ToArray()) child.Remove();
        p.ParagraphProperties!.ParagraphStyleId=new ParagraphStyleId {Val="Heading"+depth};
        p.Append(new Run(new Text(text)));
        return true;
    }
}
