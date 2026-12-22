using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace RoundTrip.Outline;

static partial class CoverProfile
{
    internal static bool IsPageKey(string key) => key is
        "header_marking" or "footer_marking" or "cover_header_marking" or "cover_footer_marking";

    // First-page stories belong to the cover only in the first section.
    // Referenced parts are identified by relationship, never by file order.
    internal static Dictionary<string,string[]> PageMappings(MainDocumentPart main, Func<string,string?> mapped)
    {
        Dictionary<string,List<string>> groups=[];
        var sections=main.Document.Body!.Descendants<SectionProperties>().ToArray();
        foreach(var role in new[]{"HeaderMarking","FooterMarking","AlternateFooterMarking","LastFooterMarking"})
        {
            if(mapped(role) is not string style) continue;
            bool header=role=="HeaderMarking";
            bool found=false;
            for(int i=0;i<sections.Length;i++)
            {
                foreach(var reference in sections[i].ChildElements.OfType<HeaderFooterReferenceType>())
                {
                    if(header!=(reference is HeaderReference)) continue;
                    var id=reference.Id!.Value!;
                    bool cover=i==0 && reference.Type?.Value==HeaderFooterValues.First;
                    string key=(cover?"cover_":"")+(header?"header":"footer")+"_marking";
                    string selector=(role=="LastFooterMarking"?"pageLast:":"page:")+id+":"+style;
                    if(!PageParagraphs(main,selector).Any()) continue;
                    found=true;
                    if(!groups.TryGetValue(key,out var group)) groups[key]=group=[];
                    if(!group.Contains(selector)) group.Add(selector);
                }
            }
            if(!found) throw new InvalidDataException($"Missing marking paragraph for {role}.");
        }
        return groups.OrderBy(p=>p.Key.StartsWith("cover_")).ToDictionary(p=>p.Key,p=>p.Value.ToArray());
    }

    static IEnumerable<Paragraph> PageParagraphs(MainDocumentPart main,string selector)
    {
        var pieces=selector.Split(':',3);
        if(pieces.Length!=3 || !main.Document.Body!.Descendants<HeaderFooterReferenceType>().Any(r=>r.Id?.Value==pieces[1]))
            throw new InvalidDataException("Invalid page marking reference.");
        OpenXmlElement root=main.GetPartById(pieces[1]) switch
        {
            HeaderPart h=>h.Header,
            FooterPart f=>f.Footer,
            _=>throw new InvalidDataException("Expected a header or footer.")
        };
        var matches=root.Elements<Paragraph>().Where(p=>p.ParagraphProperties?.ParagraphStyleId?.Val?.Value==pieces[2]);
        return pieces[0]=="pageLast" ? matches.TakeLast(1) : matches;
    }
}
