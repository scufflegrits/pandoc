using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.Json;

record Finding(string Severity, string Code, string Section, int Block, string Location,
    string Excerpt, string Issue, string Fix)
{
    // Index in the original body block, including paragraphs in nested tables.
    internal int? AnchorParagraph { get; init; }
    internal LintRule Rule => LintRule.Get(Code, Severity);
    public string Title => Rule.Title;
    public string Category => Rule.Category;
    public string Owner => Rule.Owner;
    public string Guidance() => $"{Category} | {Owner}";
}

record LintCount(string Severity, string Code, int Count, string Title);

record LintReport(string Document, List<Finding> Findings)
{
    public bool ProfileLoaded { get; set; }
    public List<InventoryTable> TableInventory { get; }=[];
    public DocumentStatistics Statistics { get; set; }=null!;
    public int LandscapeSections { get; set; }
    internal string LayoutSummary => $"Landscape sections: {LandscapeSections} (explicit settings across the document, page count requires Word).";
    public int MappingCount { get; set; }
    public int Errors => Findings.Count(f=>f.Severity=="Error");
    public int Warnings => Findings.Count(f=>f.Severity=="Warning");
    public int Info => Findings.Count-Errors-Warnings;
    public IEnumerable<LintCount> CountsByCode => Findings
        .GroupBy(f => (f.Severity, f.Code))
        .Select(g => new LintCount(g.Key.Severity, g.Key.Code, g.Count(), g.First().Title))
        .OrderBy(row => row.Severity switch { "Error" => 0, "Warning" => 1, _ => 2 })
        .ThenByDescending(row => row.Count)
        .ThenBy(row => row.Code, StringComparer.Ordinal);
    public string Status => Errors>0 ? "Conversion blockers found" :
        Warnings>0 ? "Review recommended" : "No known blockers found";
    static string CountLabel(int count, string noun) => $"{count} {noun}{(count == 1 ? "" : "s")}";
    public string Summary => $"{Status} • {CountLabel(Errors, "error")} • {CountLabel(Warnings, "warning")} • {Info} informational";
}

static class LintCommand
{
    const string Usage="RoundTrip lint source.docx [--report review.html] [--report review.json] [--annotate review.docx]";
    public static int Run(string[] args)
    {
        if(args is ["--help"] or ["-h"]) { Console.WriteLine(Usage); return 0; }
        try
        {
            if(args.Length%2==0 || !args[0].EndsWith(".docx",StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException(Usage);
            var outputs=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            for(int i=1;i<args.Length;i+=2)
            {
                var path=Path.GetFullPath(args[i+1]);
                var ext=Path.GetExtension(path).ToLowerInvariant();
                if((args[i],ext) is not (("--report",".html" or ".json") or ("--annotate",".docx")))
                    throw new ArgumentException(Usage);
                if(File.Exists(path) || Directory.Exists(path) || !outputs.TryAdd(path,ext))
                    throw new IOException("Choose a new output path for "+path);
            }
            using var input=File.OpenRead(args[0]);
            var report=new LintReport(Path.GetFileName(args[0]),new());
            using(var doc=WordprocessingDocument.Open(input,false))
            {
                var main=doc.MainDocumentPart ?? throw new InvalidDataException("Missing Word document part");
                var lint=new SourceLint(main,report.Findings);
                lint.Scan();
                lint.Inventory(report);
                report.ProfileLoaded=lint.ProfileLoaded;
                report.LandscapeSections=lint.LandscapeSections;
                report.MappingCount=lint.MappingCount;
            }
            Console.WriteLine(report.Document+" - "+report.Summary.Replace(" • ", " | "));
            Console.WriteLine(report.LayoutSummary);
            if(report.ProfileLoaded)
                Console.WriteLine($"Style profile loaded. Mapping count = {report.MappingCount}");
            Console.WriteLine("Heading numbers are inferred. Locate findings by title and excerpt.");
            Console.WriteLine(report.Statistics.Summary);
            if(report.TableInventory.Count>0)
            {
                Console.WriteLine("Table inventory | Inferred section | Location | Merged regions | Columns spanned | Images");
                foreach(var t in report.TableInventory)
                    Console.WriteLine($"{t.Name} | {t.Section} | {t.Location} | {t.MergedRegions.Count} | {t.Spans} | {t.Images}");
            }
            foreach(var f in report.Findings)
            {
                Console.WriteLine($"\n[{f.Severity} {f.Code}] {f.Title} — {f.Section} / {f.Location}");
                Console.WriteLine("  "+f.Guidance());
                if(f.Excerpt!="") Console.WriteLine("  “"+f.Excerpt+"”");
                Console.WriteLine("  "+f.Issue+"\n  "+f.Fix);
            }
            if(report.Findings.Count > 0)
            {
                Console.WriteLine("\nSeverity | Code | Count | Finding");
                foreach(var row in report.CountsByCode)
                    Console.WriteLine($"{row.Severity} | {row.Code} | {row.Count} | {row.Title}");
            }
            foreach(var (path,ext) in outputs)
            {
                var tmp=path+"."+Guid.NewGuid().ToString("N")+".tmp";
                try
                {
                    if(ext==".docx")
                    {
                        input.Position=0;
                        using(var copy=File.Create(tmp)) input.CopyTo(copy);
                        Annotate(tmp,report.Findings);
                    }
                    else File.WriteAllText(tmp,ext==".html"?LintHtml.Render(report):
                        JsonSerializer.Serialize(report,new JsonSerializerOptions(JsonSerializerDefaults.Web){WriteIndented=true}));
                    File.Move(tmp,path);
                }
                finally { File.Delete(tmp); }
            }
            return report.Errors>0?1:0;
        }
        catch(Exception ex) { Console.Error.WriteLine("Lint failed. "+ex.Message); return 2; }
    }

    static void Annotate(string path,List<Finding> findings)
    {
        using var doc=WordprocessingDocument.Open(path,true);
        var main=doc.MainDocumentPart!;
        var body=main.Document.Body!;
        var comments=main.WordprocessingCommentsPart ?? main.AddNewPart<WordprocessingCommentsPart>();
        comments.Comments??=new Comments();
        int next=comments.Comments.Elements<Comment>().Select(c=>int.Parse(c.Id!.Value!)).DefaultIfEmpty().Max();
        foreach(var group in findings.Where(f=>f.Severity!="Info").GroupBy(f=>(f.Block,f.Location,f.AnchorParagraph)))
        {
            var block=group.Key.Block==0?null:body.ChildElements[group.Key.Block-1];
            var p=block as Paragraph ?? block?.Descendants<Paragraph>().FirstOrDefault() ??
                body.Descendants<Paragraph>().FirstOrDefault() ?? throw new InvalidDataException("No paragraph for review comments");
            var cell=System.Text.RegularExpressions.Regex.Match(group.Key.Location,@"^Table \d+, row (\d+), cell (\d+), paragraph (\d+)");
            if(block is Table owner && group.Key.AnchorParagraph is int index)
                p=owner.Descendants<Paragraph>().ElementAt(index);
            else if(block is Table t && cell.Success)
                p=t.Elements<TableRow>().ElementAt(int.Parse(cell.Groups[1].Value)-1)
                    .Elements<TableCell>().ElementAt(int.Parse(cell.Groups[2].Value)-1)
                    .Elements<Paragraph>().ElementAt(int.Parse(cell.Groups[3].Value)-1);
            var id=checked(++next).ToString();
            var comment=new Comment {Id=id,Author="RoundTrip",Initials="RT",Date=DateTime.UtcNow};
            foreach(var f in group)
                comment.Append(new Paragraph(new Run(new Text($"[{f.Code}] {f.Title} — {f.Section} / {f.Location}. {f.Guidance()}. {f.Issue} {f.Fix}"))));
            comments.Comments.Append(comment);
            p.InsertAfter(new CommentRangeStart {Id=id},p.ParagraphProperties);
            p.Append(new CommentRangeEnd {Id=id},new Run(new CommentReference {Id=id}));
        }
    }
}
