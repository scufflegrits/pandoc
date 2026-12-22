using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

static class Sections
{
    static bool Title(OpenXmlElement e) => e is Paragraph p &&
        p.ParagraphProperties?.ParagraphStyleId?.Val?.Value=="SupplementTitle";

    public static SectionProperties[] Landscape(OpenXmlElement[] blocks)
    {
        var sections=new List<SectionProperties>();
        for(int i=0;i<blocks.Length;i++)
        {
            if(blocks[i] is not Paragraph p || p.ParagraphProperties?.SectionProperties is not {} section) continue;
            if(i+1<blocks.Length && Title(blocks[i+1])) continue;
            sections.Add(section);
        }
        if(sections.Count!=0 && (sections.Count!=2 ||
            sections[1].GetFirstChild<PageSize>()?.Orient?.Value!=PageOrientationValues.Landscape))
            throw new InvalidDataException("Expected at most one interior landscape section");
        return sections.ToArray();
    }

    public static void Rebuild(MainDocumentPart main,OpenXmlElement[] source,List<OpenXmlElement> output)
    {
        var body=main.Document.Body!;
        var end=body.Elements<SectionProperties>().Single();
        var old=source.OfType<Paragraph>().Select(p=>p.ParagraphProperties?.SectionProperties)
            .OfType<SectionProperties>().Append(end).ToList();
        var previous=Array.FindIndex(source,Title);
        var template=previous > 0 ? (source[previous-1] as Paragraph)?.ParagraphProperties?.SectionProperties ?? end : end;
        // An existing appendix may have its own disclaimer and marking.
        // Reuse its footer relationships by letter, independent of output order.
        var appendixFooters=new Dictionary<char,FooterReference[]>();
        if(previous>0 && template!=end)
        {
            for(int i=previous;i<source.Length;i++)
            {
                if(!Title(source[i]) || !source[i].InnerText.StartsWith("Appendix ") ||
                    source[i].InnerText.Length<10) continue;
                var original=source.Skip(i+1).OfType<Paragraph>()
                    .Select(p=>p.ParagraphProperties?.SectionProperties).FirstOrDefault(s=>s!=null) ?? end;
                appendixFooters[source[i].InnerText[9]]=original.Elements<FooterReference>().ToArray();
            }
        }
        var current=(SectionProperties)template.CloneNode(true);
        var mainSections=output.SelectMany(x=>x.Descendants<SectionProperties>()).Append(current).ToArray();
        foreach(var section in mainSections) section.RemoveAllChildren<PageNumberType>();
        mainSections[0].AddChild(new PageNumberType {Start=1,Format=NumberFormatValues.Decimal});
        for(int i=0;i<output.Count;i++)
        {
            if(!Title(output[i])) continue;
            var letter=output[i].InnerText["Appendix ".Length];
            if(i==0 || output[i-1] is not Paragraph last || last.ParagraphProperties?.SectionProperties!=null)
            {
                last=new Paragraph();
                output.Insert(i++,last);
            }
            last.ParagraphProperties??=new ParagraphProperties();
            last.ParagraphProperties.SectionProperties=current;
            current=(SectionProperties)template.CloneNode(true);
            current.RemoveAllChildren<FooterReference>();
            current.RemoveAllChildren<TitlePage>();
            current.RemoveAllChildren<SectionType>();
            current.AddChild(new SectionType {Val=SectionMarkValues.NextPage});
            current.RemoveAllChildren<PageNumberType>();
            current.AddChild(new PageNumberType {Start=1,Format=NumberFormatValues.Decimal});
            if(appendixFooters.TryGetValue(letter,out var existing) && existing.Length>0)
            {
                foreach(var link in existing) current.AddChild(link.CloneNode(true));
                continue;
            }
            var footer=main.AddNewPart<FooterPart>();
            footer.Footer=new Footer(new Paragraph(new Run(new Text("Page "+letter)),
                new SimpleField(new Run(new Text("1"))){Instruction=" PAGE "}));
            current.AddChild(new FooterReference {Type=HeaderFooterValues.Default, Id=main.GetIdOfPart(footer)});
        }
        body.ReplaceChild(current,end);
        var keep=output.SelectMany(x=>x.Descendants<FooterReference>()).Concat(current.Elements<FooterReference>())
            .Concat(body.ChildElements.TakeWhile(x=>x!=source.First()).SelectMany(x=>x.Descendants<FooterReference>()))
            .Select(f=>f.Id!.Value).ToHashSet();
        foreach(var id in old.SelectMany(s=>s.Elements<FooterReference>()).Select(f=>f.Id!.Value!).Distinct())
            if(!keep.Contains(id)) main.DeletePart(id);
    }
}
