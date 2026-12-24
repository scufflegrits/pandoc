using static CaptionEvidence;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

sealed partial class SourceLint
{
    static bool CaptionCandidate(OpenXmlElement? n,OpenXmlElement owner,string kind) =>
        n is Paragraph p && (Visible(p).StartsWith(kind+" ") || CaptionEvidence.Read(p,kind=="Figure" ? owner : null,kind=="Table" ? owner : null)!=null);

    void Inspect(Paragraph p,OpenXmlElement[] nodes,int i,bool inCell=false)
    {
        if(Id(p)!="" && !styles.ContainsKey(Id(p)))
            Error("DOCX015","Missing paragraph style "+Id(p)+".","Reapply a defined paragraph style.");
        if(p.Descendants<Highlight>().Any(h=>h.Val?.Value!=HighlightColorValues.None))
            Warn("DOCX203","Highlighted text may be a leftover instruction.","Review the highlighted text before release.");
        if(marked && excerpt.Any(char.IsLetterOrDigit) && !Marked(excerpt))
            Warn("DOCX204","Portion marking appears elsewhere but is absent here.","Check whether this text requires a marking.");
        foreach(var link in p.Descendants<Hyperlink>())
        {
            if(link.Anchor?.Value is {} anchor && !bookmarks.ContainsKey(anchor))
                Error("DOCX031","Missing link target "+anchor+".","Repair the hyperlink or restore the bookmark.");
            if(link.Id?.Value is {} id)
            {
                if(!links.TryGetValue(id,out var uri)) Error("DOCX032","Missing hyperlink relationship "+id+".","Reinsert the hyperlink.");
                else if(!Regex.IsMatch(uri,@"^(https?://|mailto:)",RegexOptions.IgnoreCase))
                    Error("DOCX033","Unsupported link scheme.","Use an HTTP, HTTPS or email link, or remove the link.");
            }
        }
        foreach(var image in p.Descendants<DocumentFormat.OpenXml.Drawing.Blip>())
        {
            if(image.Link!=null) Error("DOCX041","Image links to an external file.","Embed the picture in the document.");
            if(image.Embed?.Value is {} id && !partIds.Contains(id))
                Error("DOCX042","Missing embedded image "+id+".","Reinsert the image from the original file.");
        }
        var codes=AppendixCaption.Instructions(p).ToArray();
        foreach(var code in codes)
        {
            var parts=code.Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries);
            if(parts.Length==0 || code=="UNCLOSED")
                Error("DOCX034","Empty or unclosed field.","Display field codes and recreate this field.");
            else if(parts[0]=="REF")
            {
                var key=parts.Length>1?parts[1].Trim('"'):"";
                if(!bookmarks.ContainsKey(key)) Error("DOCX035","REF target '"+key+"' does not exist.","Use Insert > Cross-reference to select a valid target.");
                else if(!key.StartsWith("Rt_") && !key.StartsWith("_Ref"))
                    Error("DOCX036","Unsupported bookmark for REF "+key+".","Report the bookmark type to the developer. Keep the original reference intact.");
            }
            else if(parts[0] is not ("SEQ" or "STYLEREF"))
                Error("DOCX037","Unsupported body field "+parts[0]+".","Keep the original field intact. Report its type and location to the developer.");
        }
        if(codes.Length==0 && Regex.IsMatch(excerpt,@"\b(?:Table|Figure) [A-Z]?\d+[-‑]\d+\b") &&
           !Regex.IsMatch(excerpt,@"^(Table|Figure) "))
            Warn("DOCX104","Possible typed cross-reference.","Replace typed numbers with a live cross-reference.");
        if(inCell || Role(p).StartsWith("Supplement") || Role(p).StartsWith("Heading")) return;
        var before=Neighbor(nodes,i,-1);
        var after=Neighbor(nodes,i,1);
        if(Picture(p) && !CaptionCandidate(after,p,"Figure"))
            Warn("DOCX105","Picture or object has no following figure caption.","Check whether it needs a Figure caption below it.");
        var label=Regex.Match(excerpt,@"^(Table|Figure)\s+([A-Z]?\d+[-‑]\d+)\b");
        bool hasCounter=codes.Any(c=>c.StartsWith("SEQ "));
        bool hasChapter=codes.Any(c=>c.StartsWith("STYLEREF "));
        if(!hasCounter && !hasChapter)
        {
            if(!label.Success || codes.Any(c=>c.StartsWith("REF "))) return;
            if(after is not Table && !Picture(before) && !Id(p).Contains("Caption",StringComparison.OrdinalIgnoreCase))
            {
                Warn("DOCX104","Possible typed cross-reference.","Check whether this number should be a live cross-reference.");
                return;
            }
        }
        string kind=excerpt.StartsWith("Table ")?"Table":excerpt.StartsWith("Figure ")?"Figure":"";
        var evidence=CaptionEvidence.Read(p,before,after,codes,out bool missingTitle);
        if(evidence==null || (evidence.Ambiguous && evidence.Changed))
            Error("DOCX021",CaptionProblem(codes,VisibleLabel(p).Groups[1].Value),
                "Press Alt+F9 in Word to inspect the fields. Use References → Insert Caption with chapter numbering to repair the caption.");
        else if(evidence.Title==null)
            Error("DOCX022",missingTitle ? "Caption title is missing." : "Expected one or two spaces before the caption title.",
                "Keep the live number and follow it with one or two spaces and a title.");
        else
        {
            kind=evidence.Kind;
            if(evidence.Changed || evidence.Ambiguous)
                Warn("DOCX114",evidence.Explanation,"Verify caption placement, numbering and list entries after rebuilding.");
        }
        if(counters[1]==0) Error("DOCX023","Caption precedes a numbered chapter or appendix section.","Move it below the first numbered heading.");
        if(captionReviews.TryGetValue(p,out var review))
        {
            if(review.Section==null)
                Error("DOCX024","Cannot determine a safe appendix caption correction.",
                    "Check the appendix title, numbered heading, style mapping and caption fields before export.");
            else Warn("DOCX024",$"Chapter numbering will be replaced with appendix section {review.Section} on rebuild.",
                "Refresh the caption and its references in Word and verify the displayed number.");
        }
        if(evidence?.Ambiguous!=true && kind!="" && reviewStyles.TryGetValue(kind+"Caption",out var expected) && Id(p)!=expected)
        {
            string Display(string id)=>styles.GetValueOrDefault(id)?.StyleName?.Val?.Value ?? id;
            var actual=Id(p)=="" ? "default paragraph style" : Display(Id(p));
            var issue=$"{kind} caption uses '{actual}'. A style-based list may omit it.";
            var fix=$"Apply '{Display(expected)}' to this paragraph. Preserve the number fields and refresh the list in Word.";
            if(kind=="Table") Warn("DOCX110",issue,fix);
            else Warn("DOCX111",issue,fix);
        }
        if(kind=="Table" && after is not Table)
        {
            var (issue,fix)=TablePairingProblem(after);
            Error("DOCX025",issue,fix);
        }
        if(kind=="Figure" && !Picture(before))
            Error("DOCX026","Figure caption has no picture above it.","Place the caption immediately below its image.");
        if(excerpt.Contains("[caption needed]")) Warn("DOCX106","Caption title is unfinished.","Replace the placeholder with a descriptive title.");
    }

    static string CaptionProblem(string[] codes,string kind)
    {
        string expected=kind=="" ? "SEQ Table or SEQ Figure" : "SEQ "+kind;
        int chapter=Array.FindIndex(codes,c=>c.StartsWith("STYLEREF "));
        int counter=Array.FindIndex(codes,c=>Regex.IsMatch(c,@"^SEQ\s+"));
        if(chapter<0 && counter<0) return $"Both live fields are missing. Expected STYLEREF followed by {expected}.";
        if(chapter<0) return "Missing STYLEREF chapter field.";
        if(counter<0) return $"Missing {expected} numbering field.";
        if(codes.Length>2)
            return "Extra caption fields detected. Check "+string.Join(", ",codes.Where((_,i)=>i!=chapter && i!=counter).Select(FieldLabel))+".";
        if(counter<chapter) return $"Incorrect field order. STYLEREF must come before {expected}.";
        var sequence=SequenceField(codes[counter]);
        if(!sequence.Success) return $"Unrecognized sequence. Expected {expected}.";
        if(kind=="") return "Missing or invalid visible label. Start with Table or Figure followed by a space.";
        return $"Visible {kind} label conflicts with the SEQ {sequence.Groups[1].Value} field.";
    }

    (string,string) TablePairingProblem(OpenXmlElement? next)
    {
        const string fix="Check the intervening content and place the caption directly above its table. Blank paragraphs are allowed.";
        if(next is not Paragraph p)
            return ("No table follows this caption.","Locate the intended table or remove the orphan caption.");
        if(p.ParagraphProperties?.SectionProperties!=null) return ("A section break follows this caption.",fix);
        if(Role(p).StartsWith("Heading") || Role(p).StartsWith("Supplement"))
            return ("A heading follows this caption instead of a table.",fix);
        if(Picture(p)) return ("A picture follows this caption instead of a table.",fix);
        if(AppendixCaption.Instructions(p).Any(c=>SequenceField(c).Success) ||
           (Id(p).Contains("Caption",StringComparison.OrdinalIgnoreCase) && Regex.IsMatch(Visible(p),@"^(Table|Figure)\s+\S")))
            return ("Another caption follows this table caption. Check for a duplicate.",
                "Compare both captions with the table. Keep the correct title and live fields before removing any duplicate.");
        return ("A paragraph containing text or fields follows this caption instead of a table.",fix);
    }

    void InspectTable(Table t,OpenXmlElement[] nodes,int i,InstructionTables.Boundary? boundary)
    {
        var prior=Neighbor(nodes,i,-1);
        var tableLocation=location;
        var caption=prior is Paragraph && Visible(prior).StartsWith("Table ") ? " — "+Clip(Visible(prior)) : "";
        location=tableLocation+caption;
        var rows=t.Elements<TableRow>().ToList();
        if(rows.Count>0) excerpt=string.Join(" | ",rows[0].Elements<TableCell>().Select(Visible));
        bool standard=headings.LastOrDefault() is {} heading && Regex.IsMatch(heading,@" (Referenced Documents|Definitions|Abbreviations|Revision Record)$");
        if(boundary is {Safe:true})
            Warn("DOCX112",boundary.Description,"Export joins the steps. Verify one header and all rows after rebuilding.");
        else if(boundary!=null)
            Warn("DOCX113",boundary.Description,"Check whether the instructions continue. Resolve the boundary in Word before adding a caption.");
        else if(!standard && !CaptionCandidate(prior,t,"Table"))
            Warn("DOCX107","No recognized caption above this table.","Add a caption for a data table or confirm the intentional no-caption marker after export.");
        if(t.Descendants<Table>().Any())
        {
            InspectReview(t.Descendants());
            return;
        }
        // Preserve table-wide diagnostics outside the direct cell paragraphs
        // visited below, including paragraphs inside content controls.
        var direct = rows.SelectMany(r=>r.Elements<TableCell>())
            .SelectMany(c=>c.Elements<Paragraph>()).ToHashSet();
        InspectReview(t.Descendants().Where(e=>!e.Ancestors<Paragraph>().Any(direct.Contains)));
        int width=t.GetFirstChild<TableGrid>()?.ChildElements.Count??0;
        bool Full(TableRow row)=>width>1 && row.Elements<TableCell>().Count()==1 &&
            row.Descendants<GridSpan>().FirstOrDefault()?.Val?.Value==width;
        bool markings=rows.Count>2 && Full(rows[0]) && Full(rows[^1]) && rows[0].InnerText==rows[^1].InnerText;
        if(rows.Where((r,index)=>!markings || (index>0 && index<rows.Count-1))
            .Any(r=>r.Descendants<GridSpan>().Any(s=>s.Val?.Value>1) || r.Descendants<VerticalMerge>().Any()))
            Warn("DOCX108","Merged cells may be split and their contents repeated.","Check repeated values and totals after export. Matching full-width marking rows are handled separately.");
        int header=boundary is {Repeated:false} ? 0 : markings ? 2 : 1;
        var repeat=header>0 && rows.Count>header ? rows[header-1].TableRowProperties?.GetFirstChild<TableHeader>() : null;
        if(header>0 && rows.Count>header && reviewStyles.ContainsKey("TableHeaderText") &&
            (repeat==null || repeat.Val?.Value==OnOffOnlyValues.Off))
            Warn("DOCX117","Header row is not set to repeat.","For a multipage table, check Repeat Header Rows in Word.");
        int row=0;
        foreach(var tr in t.Elements<TableRow>())
        {
            row++;
            int col=0;
            foreach(var cell in tr.Elements<TableCell>())
            {
                col++;
                int n=0;
                foreach(var p in cell.Elements<Paragraph>())
                {
                    location=$"{tableLocation}, row {row}, cell {col}, paragraph {++n}{caption}";
                    excerpt=Visible(p);
                    if(!markings || (row>1 && row<rows.Count))
                    {
                        string role=row==header ? "TableHeaderText" : "TableBodyText";
                        if(excerpt!="" && reviewStyles.TryGetValue(role,out var mapped) && Id(p)!=mapped)
                            Warn("DOCX116",$"Cell paragraph uses '{Id(p)}' instead of the mapped {role} style.",
                                $"Check whether '{styles[mapped].StyleName!.Val!.Value}' is appropriate. Keep deliberate exceptions.");
                        if(row>header && p.ParagraphProperties?.NumberingProperties==null &&
                            Regex.IsMatch(excerpt,@"^\d+[.)]\s+\S"))
                            Warn("DOCX115","Possible manually numbered substep. Export keeps the typed number.",
                                "Check the sequence after editing. Leave intentional numbers in place.");
                    }
                    InspectReview(p.Descendants());
                    Inspect(p,nodes,i,true);
                }
            }
        }
    }
}
