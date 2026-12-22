using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

namespace RoundTrip.Outline;

sealed record HeaderIdentity(string Labels, string Header)
{
    public static HeaderIdentity? From(Func<string,string?> mapped)
    {
        if(mapped("HeaderIdentifier") is not string style) return null;
        return new(mapped("CoverColumnLabels") ??
            throw new InvalidDataException("HeaderIdentifier needs CoverColumnLabels."),style);
    }
}

static partial class CoverProfile
{
    // HeaderIdentifier deliberately names the complete identifier line.
    // Ignore empty spacer paragraphs sharing its style. Never edit dates or fields.
    public static int Identifiers(WordprocessingDocument doc, HeaderIdentity? mapping, bool write=false)
    {
        if(mapping==null) return 0;
        Dictionary<string,string> cover=[];
        Dictionary<string,string[]> selectors=new()
        {
            ["document_number"]=["numberColumn:"+mapping.Labels],
            ["revision"]=["revisionColumn:"+mapping.Labels]
        };
        Check(doc,new(1,"",cover,[],[],[],selectors),cover,extract:true);
        string revision=cover["revision"];
        string expected=cover["document_number"]+", "+
            (Regex.IsMatch(revision,@"^rev(?:ision)?\b",RegexOptions.IgnoreCase) ? revision : "Rev "+revision);
        var main=doc.MainDocumentPart!;
        var ids=main.Document.Body!.Descendants<HeaderReference>().Select(r=>r.Id?.Value).ToHashSet();
        var targets=main.HeaderParts.Where(h=>ids.Contains(main.GetIdOfPart(h)))
            .SelectMany(h=>h.Header.Elements<Paragraph>())
            .Where(p=>p.ParagraphProperties?.ParagraphStyleId?.Val?.Value==mapping.Header &&
                !string.IsNullOrWhiteSpace(p.InnerText))
            .Select(p=>PlainParagraph(p,"HeaderIdentifier")).ToArray();
        if(targets.Length==0 || targets.Any(s=>!Regex.IsMatch(s.Value,@"^.+,\s*rev(?:ision)?\b.+$",RegexOptions.IgnoreCase)))
            throw new InvalidDataException("Expected a mapped header identifier in the form 'number, Rev value'. Check HeaderIdentifier.");
        var stale=targets.Where(t=>t.Value!=expected).ToArray();
        if(write) foreach(var slot in stale) slot.Write(expected);
        return stale.Length;
    }

    public static void VerifyIdentifiers(WordprocessingDocument doc, HeaderIdentity? mapping)
    {
        if(Identifiers(doc,mapping)>0) throw new InvalidDataException("Header identifiers differ from the rebuilt cover.");
    }
}
