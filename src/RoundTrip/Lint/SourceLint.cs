using RoundTrip.Outline;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

sealed partial class SourceLint(MainDocumentPart main,List<Finding> findings)
{
    Dictionary<Paragraph,AppendixCaption> captionReviews=[];
    readonly Dictionary<string,Style> styles=new();
    readonly Dictionary<string,string> roles=new();
    readonly Dictionary<string,string> reviewStyles=new();
    readonly Dictionary<string,string> bookmarks=new(StringComparer.OrdinalIgnoreCase);
    readonly Dictionary<string,string> links=new();
    readonly HashSet<string> partIds=new();
    readonly HashSet<string> headingKeys=new(StringComparer.OrdinalIgnoreCase);
    readonly List<string> headings=new();
    readonly int[] counters=new int[10];
    int block, paragraph, table;
    string section="Document", location="Document-wide", excerpt="", appendix="";
    string appendixTitle="";
    Finding? empty;
    bool marked,hasChapter;
    readonly Dictionary<int,string> paths=new();
    readonly Dictionary<int,int> tableNumbers=new();
    string[] marks=Array.Empty<string>();

    static string Visible(OpenXmlElement node)=>string.Concat(node.Descendants().Select(e=>e switch {
        Text t=>t.Text, NoBreakHyphen=>"‑", TabChar=>" ", Break=>" ", _=>""})).Trim();
    static string Clip(string s)=>s.Length>130?s[..127]+"…":s;
    static string Id(Paragraph p)=>p.ParagraphProperties?.ParagraphStyleId?.Val?.Value??"";
    string Role(Paragraph p)=>roles.GetValueOrDefault(Id(p),Id(p));
    void Add(string severity,string code,string issue,string fix)=>
        findings.Add(new(severity,code,section,block,location,Clip(excerpt),issue,fix));
    void Error(string code,string issue,string fix)=>Add("Error",code,issue,fix);
    void Warn(string code,string issue,string fix)=>Add("Warning",code,issue,fix);

    public bool ProfileLoaded { get; private set; }
    public int LandscapeSections { get; private set; }
    public int MappingCount { get; private set; }

    public void Scan()
    {
        var body=main.Document.Body??throw new InvalidDataException("Missing Word body");
        var blocks=body.ChildElements.ToArray();
        // Count current main-story layouts, including front matter and the final
        // section. Ignore old settings in revision history and nested content.
        var layouts=blocks.Select(b=>b is Paragraph p ? p.ParagraphProperties?.SectionProperties : b as SectionProperties).ToArray();
        LandscapeSections=layouts.Count(s=>s?.GetFirstChild<PageSize>()?.Orient?.Value==PageOrientationValues.Landscape);
        foreach(var s in main.StyleDefinitionsPart?.Styles?.Elements<Style>()??[])
            if(s.StyleId?.Value is {} id) styles[id]=s;
        if(styles.Count==0) Error("DOCX001","Missing style definitions.","Apply the source template and save a new DOCX.");
        if(Environment.GetEnvironmentVariable("ROUNDTRIP_STYLES") is {Length:>0} path)
        {
            try
            {
                var map=StyleProfile.Load(path,styles);
                var identity=HeaderIdentity.From(key=>map.GetValueOrDefault(key));
                var count=CoverProfile.Identifiers((WordprocessingDocument)main.OpenXmlPackage,identity);
                if(count>0)
                    Warn("DOCX118",$"{count} mapped header identifier(s) differ from the cover.",
                        "Confirm the cover document number and revision. Rebuild updates each mapped copy.");
                var pages=CoverProfile.PageMappings(main,key=>map.GetValueOrDefault(key));
                if(pages.Count>0)
                {
                    Dictionary<string,string> values=[];
                    try { CoverProfile.Check((WordprocessingDocument)main.OpenXmlPackage,new(1,"",values,[],[],[],pages),values,extract:true); }
                    catch(CoverProfile.MarkingConflict conflict)
                    {
                        Warn("DOCX119",$"Conflicting copies of {conflict.Message}.",
                            "Check equivalent sections and the style mapping. Resolve the conflict before final split import.");
                    }
                }
                ProfileLoaded=true;
                MappingCount=map.Count;
                foreach(var (key,id) in map)
                    if(key.StartsWith("Supplement")) roles[id]=key;
                    else if(key is "TableCaption" or "FigureCaption" or "TableHeaderText" or "TableBodyText") reviewStyles[key]=id;
            }
            catch(InvalidDataException ex)
            {
                Error("DOCX002",ex.Message,"Check the local styles.json mapping against the template style IDs and lint again.");
                return;
            }
        }
        foreach(var rel in main.HyperlinkRelationships) links[rel.Id]=rel.Uri.OriginalString;
        foreach(var part in main.Parts) partIds.Add(part.RelationshipId);
        foreach(var start in body.Descendants<BookmarkStart>())
            if(start.Name?.Value is {} name) bookmarks[name]=start.Id?.Value??"";
        int front=Array.FindLastIndex(blocks,b=>b is Paragraph &&
            b.Descendants<PageNumberType>().Any(n=>n.Format?.Value==NumberFormatValues.LowerRoman));
        if(front>=0 && blocks.Take(front).OfType<Paragraph>().Any(p=>Role(p)=="Heading1"))
            Warn("DOCX109","Chapter headings occur before the last Roman-numbered boundary.","Check whether export would exclude body chapters.");
        if(front<0) Error("DOCX003","No lower Roman front-matter boundary found.",
            "Check the last front-matter section. RoundTrip requires explicit lower Roman page numbering on its closing paragraph.");
        var content=blocks.Skip(front+1).Where(b=>b is not SectionProperties).ToArray();
        if(content.Length==0) { Error("DOCX004","No editable body follows the boundary.","Check section breaks before the first chapter."); return; }
        marks=(Environment.GetEnvironmentVariable("ROUNDTRIP_MARKS")??"PUBLIC,SAMPLE")
            .Split(',',StringSplitOptions.TrimEntries|StringSplitOptions.RemoveEmptyEntries);
        marked=content.Any(b=>Marked(Visible(b)));
        captionReviews=AppendixCaption.Scan(content,Role,styles);
        var boundaries=InstructionTables.Find(content).ToDictionary(pair=>pair.Second);
        var sections=new List<int>();
        for(int i=front+1;i<blocks.Length;i++)
        {
            var node=blocks[i];
            if(node is SectionProperties) continue;
            block=i+1;
            excerpt=Visible(node);
            location="Body block "+block;
            if(node is BookmarkEnd end)
            {
                try { BodyBookmark.Read(body,content,end); }
                catch(InvalidDataException ex) { Error("DOCX005",ex.Message,"Keep the original intact. Report the unsupported bookmark range and location to the developer."); }
                continue;
            }
            if(node is Paragraph p)
            {
                var role=Role(p);
                var heading=Heading(p,role);
                if(!heading) location="Paragraph "+(++paragraph);
                if(p.ParagraphProperties?.SectionProperties!=null &&
                    !(blocks.Skip(i+1).FirstOrDefault(b=>b is not BookmarkEnd) is Paragraph next && Role(next)=="SupplementTitle"))
                    sections.Add(i);
            }
            else if(node is Table)
            {
                tableNumbers[block]=++table;
                location="Table "+table;
            }
            paths[block]=section;
            if(empty!=null && empty.Block!=block && (excerpt!="" || node is Table || node.Descendants<Drawing>().Any())) empty=null;
            if(node is not (Paragraph or Table))
                Error("DOCX005","Unsupported body block "+node.LocalName+".","Keep the original intact. Report the unsupported block and location to the developer.");
            try
            {
                var (kind,problem)=Locked.Inspect(node,partIds);
                if(kind!=null || problem!=null)
                {
                    var prior=node is Table ? CaptionEvidence.Neighbor(blocks,i,-1) : null;
                    ReportProtection(node,kind,problem,prior as Paragraph);
                }
                if(problem==null) Review.Accept([node.CloneNode(true)]);
            }
            catch(InvalidDataException ex) { Error("DOCX006",ex.Message,"Resolve unsupported revisions on a working copy in Word."); }
            if(node is not Table) InspectReview(node.Descendants());
            if(node is Paragraph para) Inspect(para,blocks,i);
            if(node is Table t) InspectTable(t,blocks,i,boundaries.GetValueOrDefault(t));
        }
        FinishHeading();
        if(sections.Count!=0 && (sections.Count!=2 ||
            layouts[sections[1]]?.GetFirstChild<PageSize>()?.Orient?.Value!=PageOrientationValues.Landscape))
        {
            for(int n=0;n<sections.Count;n++)
            {
                int i=sections[n];
                block=i+1;
                section=paths[block];
                excerpt=Visible(blocks[i]);
                location=$"Interior break {n+1} of {sections.Count} (block {block})";
                var size=layouts[i]!.GetFirstChild<PageSize>();
                string geometry=size?.Orient?.InnerText??"orientation unspecified";
                if(size?.Width?.Value is uint w && size.Height?.Value is uint h)
                    geometry+=FormattableString.Invariant($" ({w/1440.0:0.###} x {h/1440.0:0.###} in)");
                // The start type belongs to the next section, whose settings
                // may be stored on an appendix boundary or the body itself.
                int end=Array.FindIndex(layouts,i+1,s=>s!=null);
                string type=(end<0 ? null : layouts[end]?.GetFirstChild<SectionType>()?.Val?.InnerText) switch {
                    null or "nextPage"=>"Next Page", "continuous"=>"Continuous",
                    "evenPage"=>"Even Page", "oddPage"=>"Odd Page", "nextColumn"=>"Next Column",
                    _=>"unknown type"
                };
                int next=Array.FindIndex(blocks,i+1,b=>b is not BookmarkEnd);
                var following=next<0 ? null : blocks[next];
                var style=following is Paragraph after ? Role(after) : following?.LocalName??"end";
                string heading=following is Paragraph title && paths.TryGetValue(next+1,out var nextPath)
                    && nextPath!=section ? $" Next heading — {Clip(Visible(title))}." : "";
                Error("DOCX007",$"Unsupported section layout. Interior breaks {sections.Count}. {type} break after a section with {geometry}. Following style {style}.{heading}",
                    "In Word, turn on Home → Show/Hide ¶ near the indicated heading. Check the appendix title mapping before changing breaks. Export supports zero or one interior landscape section bounded by two breaks.");
            }
        }
        if(!hasChapter) findings.Add(new("Error","DOCX008","Document",0,"Document-wide","","No chapter heading found.","Apply Heading 1 to at least one main chapter."));
    }

    static readonly (string Tag,string Label)[] RevisionTypes=[
        ("ins","insertion"), ("del","deletion"),
        ("moveFrom","text moved from here"), ("moveTo","text moved to here"),
        ("pPrChange","paragraph formatting"), ("rPrChange","character formatting")
    ];

    void InspectReview(IEnumerable<OpenXmlElement> elements)
    {
        // Keep one warning per inspected location, even for many edited runs.
        var names=elements.Where(e=>e.NamespaceUri==main.Document.NamespaceUri)
            .Select(e=>e.LocalName).ToHashSet();
        if(RevisionTypes.Any(t=>names.Contains(t.Tag)))
        {
            var types=RevisionTypes.Where(t=>names.Contains(t.Tag)).Select(t=>t.Label);
            string filter=names.Contains("pPrChange") || names.Contains("rPrChange")
                ? " Include Formatting, even if the wording looks unchanged." : "";
            Warn("DOCX201",$"Tracked edits — {string.Join(", ",types)}. Export accepts supported changes.",
                "In Word, select Review → All Markup and check Show Markup for all reviewers."+filter+
                " Reject unwanted changes in a working copy before export.");
        }
        if(names.Overlaps(["commentReference","commentRangeStart","commentRangeEnd"]))
            Warn("DOCX202","Body comments will be removed.","Resolve or archive the comments in Word.");
    }

    bool Marked(string text)=>marks.Any(m=>text.Contains("("+m+")"));
    void FinishHeading()
    {
        if(empty!=null) findings.Add(empty);
        empty=null;
    }

    bool Heading(Paragraph p,string role)
    {
        var hit=Regex.Match(role,@"^(?:Heading|Supplement([A-Z])Level)([1-9])$");
        if(role!="SupplementTitle" && !hit.Success) return false;
        FinishHeading();
        location="Heading";
        paragraph=table=0;
        if(role=="SupplementTitle")
        {
            var title=Regex.Match(excerpt,@"^Appendix ([A-Z]) – .+");
            appendix=title.Success?title.Groups[1].Value:"?";
            headings.Clear();
            Array.Clear(counters);
            appendixTitle=section=Clip(excerpt);
            if(!title.Success) Error("DOCX011","Unrecognized appendix title.","Use Appendix A – Title with the appendix title style.");
            return true;
        }
        int depth=int.Parse(hit.Groups[2].Value);
        string letter=hit.Groups[1].Value;
        if(depth==1 && letter=="") hasChapter=true;
        bool skipped=depth>headings.Count+1;
        while(headings.Count>=depth) headings.RemoveAt(headings.Count-1);
        while(headings.Count<depth-1) headings.Add("(missing level)");
        Array.Clear(counters,depth+1,counters.Length-depth-1);
        counters[depth]++;
        var number=letter+string.Join(".",counters.Skip(1).Take(depth));
        headings.Add(number+" "+Clip(excerpt));
        section=string.Join(" › ",headings);
        if(appendixTitle!="" && letter!="") section=appendixTitle+" › "+section;
        if(letter!="" && depth>6)
            Error("DOCX016","Appendix heading exceeds six numbered levels.","Keep the original intact. Report the required heading depth to the developer.");
        if(skipped) Warn("DOCX101","Heading level "+depth+" skips a parent.","Apply the next consecutive heading level.");
        if(letter!=appendix) Error("DOCX012","Heading style does not match its appendix context.","Choose whether to apply the heading style for the current section or add the missing appendix title before this heading.");
        if(excerpt=="") Error("DOCX013","Empty heading.","Enter a heading title or remove its heading style.");
        if(Regex.IsMatch(excerpt,@"^[A-Z]?\d+(?:\.\d+)*\.?\s"))
            Warn("DOCX102","Heading may contain a typed number.","Check that numbering comes from the style.");
        if(HeadingIds.Existing(p) is {} key && !headingKeys.Add(key.Replace('-','_')))
            Error("DOCX014","Duplicate heading bookmark "+key+".","Give the bookmarks distinct names and check their references. The titles may match.");
        if(Regex.IsMatch(excerpt,@"^(Definitions|Abbreviations|Referenced Documents|Revision Record)$"))
            empty=new("Warning","DOCX103",section,block,location,excerpt,"Empty standard section.","Complete it or enter Not Applicable.");
        return true;
    }
}
