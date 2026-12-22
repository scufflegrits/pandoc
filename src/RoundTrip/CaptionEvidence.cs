using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

sealed record CaptionEvidence(string Label,string Sequence,string Kind,string? Title,bool Ambiguous)
{
    public bool Changed => Kind!=Label || Kind!=Sequence;
    public string Explanation => Ambiguous
        ? $"Caption between a picture and a table. Export keeps the {Label} label."
        : $"Label {Label}, sequence {Sequence}. Export uses {Kind} for the neighboring object.";

    public static bool Picture(OpenXmlElement? b)=>b is Paragraph &&
        b.Descendants().Any(x=>x.LocalName is "drawing" or "pict" or "object");
    public static OpenXmlElement? Neighbor(OpenXmlElement[] nodes,int index,int step)
    {
        for(int i=index+step;i>=0 && i<nodes.Length;i+=step)
        {
            var n=nodes[i];
            if(n is Paragraph p && !p.Descendants<Text>().Any(t=>!string.IsNullOrWhiteSpace(t.Text)) &&
               !Picture(p) && p.ParagraphProperties?.SectionProperties==null && !Instructions(p).Any()) continue;
            return n;
        }
        return null;
    }

    static IEnumerable<string> Instructions(Paragraph p)=>AppendixCaption.Instructions(p);

    public static CaptionEvidence? Read(Paragraph p,OpenXmlElement? before=null,OpenXmlElement? after=null)
    {
        var codes=Instructions(p).ToArray();
        if(codes.Length!=2 || !codes[0].StartsWith("STYLEREF ")) return null;
        var seq=Regex.Match(codes[1],@"^SEQ\s+(Table|Figure)(?:\s|$)");
        var label=Regex.Match(string.Concat(p.Descendants<Text>().Select(t=>t.Text)),@"^(Table|Figure) ");
        if(!seq.Success || !label.Success) return null;
        // Only text beyond the second field can separate the number from the title.
        var end=p.Descendants().LastOrDefault(e=>e is SimpleField ||
            e is FieldChar f && f.FieldCharType?.Value==FieldCharValues.End);
        var tail=string.Concat(p.Descendants().SkipWhile(e=>e!=end).Skip(1).OfType<Text>()
            .Where(t=>!t.Ancestors<SimpleField>().Any()).Select(t=>t.Text));
        var title=Regex.Match(tail,@"^ {1,2}(\S.*)$");
        bool figure=Picture(before), table=after is Table;
        string visible=label.Groups[1].Value;
        if(!figure && !table && visible!=seq.Groups[1].Value) return null;
        return new(visible,seq.Groups[1].Value,figure==table ? visible : table ? "Table":"Figure",
            title.Success ? title.Groups[1].Value : null,figure && table);
    }
}
