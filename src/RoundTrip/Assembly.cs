using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Blip = DocumentFormat.OpenXml.Drawing.Blip;

static class Assembly
{
    public static void Rebuild(StyleProfile profile,Locked locked,string folder, string token, Body body, MainDocumentPart main, OpenXmlElement[] source,
        SectionProperties[] sections, MainDocumentPart draft,
        IReadOnlyList<string?> singleIds, IReadOnlyList<RoundTrip.Outline.WordHeading>? headings = null)
    {
        var edited=draft.Document.Body!;
        var refs=new References(token,main,draft);
        string? marking=null;
        int sub=0, headingIndex=0;
        var nextId = body.Descendants<DocumentFormat.OpenXml.Drawing.Wordprocessing.DocProperties>()
            .Select(d=>d.Id!.Value).DefaultIfEmpty().Max();
        // Word can share one part across drawings with different sizes and IDs.
        var images = new Dictionary<string,Queue<Paragraph>>();
        foreach (var p in source.OfType<Paragraph>().Where(p=>!locked.Contains(p) && p.Descendants<Blip>().Any()))
        {
            var id = p.Descendants<Blip>().Single().Embed!.Value!;
            var part=main.GetPartById(id);
            var name=Path.GetFileName(part.Uri.ToString());
            if (headings!=null)
            {
                // SplitExport names each media file by its content.
                using var stream=part.GetStream(FileMode.Open,FileAccess.Read);
                name=Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(stream))
                    +Path.GetExtension(name).ToLowerInvariant();
            }
            var key="./media/"+name;
            if (!images.TryGetValue(key,out var placements)) images[key]=placements=new();
            placements.Enqueue(p);
        }
        var styles = main.StyleDefinitionsPart!.Styles!.Elements<Style>()
            .Select(s=>s.StyleId?.Value).ToHashSet();
        Table Styled(Table table,string id)
        {
            var copy=(Table)table.CloneNode(true);
            if(styles.Contains(id))
                foreach(var p in copy.Descendants<Paragraph>())
                {
                    p.ParagraphProperties??=new ParagraphProperties();
                    p.ParagraphProperties.ParagraphStyleId=new ParagraphStyleId {Val=id};
                }
            return copy;
        }
        var supplements = new Supplements();
        var output = new List<OpenXmlElement>();
        int section = 0, chapter = 0, tables = 0, figures = 0;
        var items = edited.ChildElements.Where(x=>x is not SectionProperties).ToArray();

        Paragraph Caption(string kind,string title,int number)
        {
            supplements.Finish();
            if ((!supplements.Active && chapter==0) || string.IsNullOrWhiteSpace(title) || title.EndsWith('.') || title.EndsWith(','))
                throw new InvalidDataException("Invalid caption or missing chapter: "+title);
            SimpleField Field(string code,object value) =>
                new(new Run(new Text(value.ToString()!))) { Instruction=code };
            var style = kind+"Caption";
            if (!styles.Contains(style)) style="Caption";
            var match=Regex.Match(title,@" \{#([\w-]+)\}$");
            if(match.Success) title=title[..match.Index];
            var result=new Paragraph(new ParagraphProperties(new ParagraphStyleId { Val=style }),
                new Run(new Text(kind+" ") { Space=SpaceProcessingModeValues.Preserve }),
                supplements.Active ? Field(supplements.Reference,supplements.Prefix) : Field(@" STYLEREF 1 \s ",chapter),new Run(new NoBreakHyphen()),
                supplements.Active ? Field($@" SEQ {kind} \* ARABIC ",number) : Field($@" SEQ {kind} \* ARABIC \s 1 ",number),
                new Run(new Text("  "+title) { Space=SpaceProcessingModeValues.Preserve }));
            if(match.Success) refs.Target(result,match.Groups[1].Value,
                kind+" "+(supplements.Active?supplements.Prefix:chapter.ToString())+"‑"+number,true);
            return result;
        }

        for (int i=0;i<items.Length;i++)
        {
            if (items[i] is not Paragraph p)
                throw new InvalidDataException("Expected Table: immediately above a table");
            var text=p.InnerText;
            var style=p.ParagraphProperties?.ParagraphStyleId?.Val?.Value;
            if (style?.StartsWith("Heading")==true)
            {
                var heading=text.Split(token)[0].Trim();
                var slug=HeadingIds.Slug(heading);
                var appendix = supplements.Heading(p,token,style);
                if (style=="Heading1") { if (!appendix) chapter++; tables=figures=0; }
                else if (chapter==0) throw new InvalidDataException("Missing chapter");
                p.RemoveAllChildren<BookmarkStart>();
                p.RemoveAllChildren<BookmarkEnd>();
                if(style=="Heading1") sub=0;
                if(style=="Heading2") sub++;
                if (headings != null)
                {
                    if (headingIndex >= headings.Count || headings[headingIndex].Title != heading)
                        throw new InvalidDataException("Unexpected or changed heading in Word draft.");
                    var h = headings[headingIndex++];
                    refs.Target(p, h.Id, h.Number, false);
                }
                else
                {
                    if(headingIndex>=singleIds.Count) throw new InvalidDataException("Unexpected single-file heading.");
                    var id=singleIds[headingIndex++];
                    if(appendix && style=="Heading1") slug+="-appendix"+char.ToLowerInvariant(text[^1]);
                    if(id!=null || !text.Contains(token+"appendix-title="))
                    {
                        var number=appendix ? supplements.SectionNumber : chapter.ToString()+(style=="Heading2"?"."+sub:"");
                        refs.Target(p,id ?? slug,number,false);
                    }
                }
            }
            else if(locked.Is(p))
            {
                output.Add(locked.Stage(p));
                if(!locked.Is(p,"table-") && i+1<items.Length && items[i+1] is Paragraph caption &&
                    caption.InnerText.StartsWith("Figure: "))
                {
                    output.Add(Caption("Figure",caption.InnerText[8..],++figures));
                    i++;
                }
                continue;
            }
            else if(text.StartsWith(token+"Literal"))
            {
                var first=p.Descendants<Text>().First();
                first.Text=first.Text[(token.Length+7)..];
            }
            else if(text==token+"PageBreak")
            {
                output.Add(new Paragraph(new Run(new Break {Type=BreakValues.Page})));
                continue;
            }
            else if(text.StartsWith(token+"Mark="))
            {
                marking=text[(token.Length+5)..];
                continue;
            }
            else if(text==token+"Uncaptioned")
            {
                if(i+1<items.Length && locked.Is(items[i+1],"table-"))
                {
                    output.Add(locked.Stage(items[++i]));
                    continue;
                }
                if(++i>=items.Length || items[i] is not Table plain) throw new InvalidDataException("Missing uncaptioned table");
                output.Add(Styled(plain,"PumpReference"));
                continue;
            }
            else if (text==token+"BeginLandscapeSection" || text==token+"EndLandscapeSection")
            {
                if (section>=sections.Length || (section==0)!=(text==token+"BeginLandscapeSection"))
                    throw new InvalidDataException("Unexpected section marker");
                if (output.LastOrDefault() is not Paragraph last || last.ParagraphProperties?.SectionProperties!=null)
                {
                    last=new Paragraph();
                    output.Add(last);
                }
                last.ParagraphProperties ??= new ParagraphProperties();
                last.ParagraphProperties.SectionProperties=(SectionProperties)sections[section++].CloneNode(true);
                continue;
            }
            else if (text.StartsWith("Table: "))
            {
                if(i+1<items.Length && locked.Is(items[i+1],"table-"))
                {
                    output.Add(Caption("Table",text[7..],++tables));
                    output.Add(locked.Stage(items[++i]));
                    continue;
                }
                if (++i>=items.Length || items[i] is not Table table)
                    throw new InvalidDataException("Table caption needs a table");
                output.Add(Caption("Table",text[7..],++tables));
                if(marking!=null)
                {
                    int cols=table.GetFirstChild<TableGrid>()!.ChildElements.Count;
                    TableRow Mark()=>new(new TableCell(new TableCellProperties(new GridSpan {Val=cols}),
                        new Paragraph(new Run(new Text(marking)))));
                    table.InsertBefore(Mark(),table.Elements<TableRow>().First());
                    table.Append(Mark());
                    marking=null;
                }
                output.Add(Styled(table,"PumpData"));
                continue;
            }
            else if (text.StartsWith(token+"ImagePath="))
            {
                var path=text[(token.Length+"ImagePath=".Length)..];
                if (!images.TryGetValue(path.StartsWith("./") ? path : "./"+path,out var placements) ||
                    !placements.TryDequeue(out var image))
                    image=Png.Insert(main,folder,path,checked(++nextId));
                if (++i>=items.Length || items[i] is not Paragraph figure || !figure.InnerText.StartsWith("Figure: "))
                    throw new InvalidDataException("Image needs a Figure: caption");
                var copy=(Paragraph)image.CloneNode(true);
                copy.ParagraphProperties?.RemoveAllChildren<SectionProperties>();
                output.Add(copy);
                output.Add(Caption("Figure",figure.InnerText[8..],++figures));
                continue;
            }
            else if (text.StartsWith("Figure:") || text.StartsWith("Table:") || text.Contains(token))
                throw new InvalidDataException("Misplaced caption or image: "+text);
            output.Add(p.CloneNode(true));
        }
        if (headingIndex != (headings?.Count ?? singleIds.Count))
            throw new InvalidDataException("Missing heading in Word draft.");
        supplements.Finish();
        if ((section!=2 && section!=0) || chapter==0) throw new InvalidDataException("Missing section markers or chapter");
        foreach (var node in output)
        {
            foreach (var id in node.Descendants<ParagraphStyleId>().Select(x=>x.Val?.Value)
                .Concat(node.Descendants<TableStyle>().Select(x=>x.Val?.Value))
                .Concat(node.Descendants<RunStyle>().Select(x=>x.Val?.Value)))
                if (!styles.Contains(id)) throw new InvalidDataException("Unknown style "+id);
        }
        refs.Resolve(output);
        refs.Lists(output);
        var oldIds = source.SelectMany(node=>node.Descendants<Blip>())
            .Select(b=>b.Embed!.Value!).Distinct().ToList();
        locked.Insert(output);
        Sections.Rebuild(main,source,output);
        profile.Restore(output);
        SourceTableLayout.Restore(source,output,locked);
        foreach (var node in source) node.Remove();
        Review.Notes(main,draft,output);
        var comments=main.WordprocessingCommentsPart?.Comments;
        if(comments!=null)
        {
            var retained=body.Descendants<CommentReference>().Select(c=>c.Id!.Value).ToHashSet();
            foreach(var c in comments.Elements<Comment>().Where(c=>!retained.Contains(c.Id!.Value)).ToArray())
                c.Remove();
        }
        var end=body.Elements<SectionProperties>().Single();
        foreach (var node in output) body.InsertBefore(node,end);
        locked.Cleanup(main);
        foreach (var id in oldIds)
            if (main.Parts.Any(x=>x.RelationshipId==id) && !body.Descendants().SelectMany(e=>e.GetAttributes()).Any(a=>a.Value==id))
                main.DeletePart(id);
    }
}
