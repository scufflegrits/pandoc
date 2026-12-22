using RoundTrip.Outline;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Blip = DocumentFormat.OpenXml.Drawing.Blip;
using System.Diagnostics;
using System.Security.Cryptography;
using W = DocumentFormat.OpenXml.Wordprocessing;

if (args is [] or ["--help" or "-h" or "help"] or ["export" or "import", "--help" or "-h"])
{
    Console.WriteLine("""
        RoundTrip — Word and Markdown
          lint source.docx --report issues.html
          export source.docx new-folder [--split chapter|1..6]
          outline folder [--report outline.json]
          check folder [--report check.json] [-Final]
          flatten folder new-body.md
          import folder new.docx [--report import.json] [-Final]
          check folder folder/body.md

        Omit --split for body.md. Split creates document.md and a source inventory.
        Use normalize for unchanged content or restructure for intentional edits.
        JSON import reports require a modular project. Use fresh output paths.
        After editing in Word, export to a new folder. Word field refresh is separate.
        """);
    return;
}

if (args.FirstOrDefault()=="flatten")
{
    Environment.ExitCode=RoundTrip.Outline.FlattenCommand.Run(args[1..]);
    return;
}

bool modularCheck = args is ["check", _, "--report", ..] or ["check", _] or ["check", _, "-Final"];
if (args.FirstOrDefault()=="outline" || modularCheck)
{
    if (Console.IsOutputRedirected) Console.OutputEncoding = new System.Text.UTF8Encoding(false);
    Environment.ExitCode=RoundTrip.Outline.OutlineCommand.Run(args[1..], modularCheck);
    return;
}

if (args.FirstOrDefault()=="lint")
{
    Environment.ExitCode=LintCommand.Run(args[1..]);
    return;
}

var final=args.LastOrDefault()=="-Final";
if(final) args=args[..^1];
string? importReport = null;
if (args is ["import", _, _, "--report", var reportPath])
{
    if (!File.Exists(Path.Combine(args[1],"document.md")))
    {
        Console.Error.WriteLine("--report requires a modular project with document.md.");
        Environment.ExitCode = 2;
        return;
    }
    importReport = reportPath;
    args = args[..3];
}
SplitExport? split = null;
if (args is ["export", _, _, "--split", var depth])
{
    if (depth == "chapter") depth = "1";
    if (depth.Length != 1 || depth[0] is < '1' or > '6' || final)
    {
        Console.Error.WriteLine("Use --split chapter or --split 1 through 6.");
        Environment.ExitCode = 1;
        return;
    }
    split = new SplitExport(depth[0] - '0');
    args = args[..3];
}
if (args.Length != 3 || args[0] is not ("export" or "import" or "check"))
{
    Console.Error.WriteLine("export source.docx folder | import folder output.docx | check folder body.md. See --help.");
    Environment.ExitCode = 2;
    return;
}

var export = args[0] == "export";
var destination = Path.GetFullPath(export ? args[2] : args[1]);
var folder = export ? destination + ".stage-" + Guid.NewGuid().ToString("N") : destination;
var token = Guid.NewGuid().ToString("N");
var projection=new Projection(token);
var headingIds=new HeadingIds();
ModularImport? modular = args[0] == "import" && File.Exists(Path.Combine(folder, "document.md"))
    ? new ModularImport(folder, Path.GetFullPath(args[2]), importReport) : null;
var snapshot = Path.Combine(folder, "source.docx");
var markdown = Path.Combine(folder, "body.md");
var temp = Directory.CreateTempSubdirectory();
var scratch = Path.Combine(temp.FullName,"body.docx");
const string dialect = "markdown-simple_tables-multiline_tables-grid_tables-link_attributes-table_captions-implicit_figures-raw_html-raw_tex-smart";
void ConvertFile(params string[] options)
{
    var start = new ProcessStartInfo(Environment.GetEnvironmentVariable("PANDOC") ?? "pandoc")
        { WorkingDirectory = folder, UseShellExecute = false };
    start.Environment["ROUNDTRIP_TOKEN"] = token;
    foreach (var option in options) start.ArgumentList.Add(option);
    using var proc = Process.Start(start)!;
    if (!proc.WaitForExit(30000)) { proc.Kill(true); throw new TimeoutException(); }
    if (proc.ExitCode != 0) throw new InvalidDataException("Pandoc failed");
}

try
{
    if (export)
    {
        if (Directory.Exists(destination) || File.Exists(destination)) throw new IOException("Choose a new export folder");
        Directory.CreateDirectory(folder);
        File.Copy(args[1],snapshot);
    }
    if (modular != null)
    {
        modular.Prepare(temp.FullName, final);
        snapshot = Path.Combine(temp.FullName, "source.docx");
        markdown = Path.Combine(temp.FullName, "body.md");
    }
    var hash = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(snapshot)));
    var map = Path.Combine(folder,"source.sha256");
    if (export) File.WriteAllText(map,hash);
    else if (modular == null && File.ReadAllText(map)!=hash) throw new InvalidDataException("Snapshot changed");

    File.Copy(snapshot,scratch);
    Locked locked;
    StyleProfile profile;
    HeaderIdentity? identity;
    AppendixCaption[] corrections;
    using (var doc = WordprocessingDocument.Open(scratch,true))
    {
        var main = doc.MainDocumentPart!;
        var review=Review.Clean(main);
        var body = main.Document.Body!;
        var front = body.Elements<W.Paragraph>().Last(p =>
            p.Descendants<PageNumberType>().Any(n=>n.Format?.Value==NumberFormatValues.LowerRoman));
        var blocks = body.ChildElements.SkipWhile(x=>x!=front).Skip(1)
            .Where(x=>x is not SectionProperties).ToArray();
        var continuations=InstructionTables.Find(blocks).ToArray();
        InstructionTables.Join(continuations);
        blocks=blocks.Where(b=>b.Parent!=null).ToArray();
        var ranges=blocks.OfType<BookmarkEnd>().Select(e=>BodyBookmark.Read(body,blocks,e)).OfType<BodyBookmark>().ToList();
        foreach(var end in blocks.OfType<BookmarkEnd>()) end.Remove();
        blocks=blocks.Where(b=>b is not BookmarkEnd).ToArray();
        profile=new StyleProfile(main,blocks);
        identity=modular?.Identity ?? HeaderIdentity.From(profile.Mapped);
        locked=new Locked(main,blocks,hash,token);
        var sections=Sections.Landscape(blocks);
        var styles=main.StyleDefinitionsPart!.Styles!.Elements<Style>().ToDictionary(s=>s.StyleId!.Value!);
        corrections=AppendixCaption.Scan(blocks,p=>p.ParagraphProperties?.ParagraphStyleId?.Val?.Value??"",styles)
            .Values.ToArray();
        if(corrections.Any(c=>c.Section==null))
            throw new InvalidDataException("DOCX024 Check appendix headings, mappings and caption fields before conversion.");
        if (export)
        {
            File.WriteAllText(Path.Combine(folder,"export-report.md"),review+"\n"+string.Join("\n",locked.Keys.Select(k=>"- Locked "+k)));
            foreach(var pair in continuations)
                File.AppendAllText(Path.Combine(folder,"export-report.md"),
                    "\n- "+(pair.Safe ? "DOCX112 Joined. " : "DOCX113 Review separately. ")+pair.Description);
            foreach(var correction in corrections)
                File.AppendAllText(Path.Combine(folder,"export-report.md"),"\n- "+correction.Description);
            if(CoverProfile.Identifiers(doc,identity) is >0 and var count)
                File.AppendAllText(Path.Combine(folder,"export-report.md"),$"\n- DOCX118 Rebuild will synchronize {count} header copies from the cover.");
            split?.ReadCover(doc, front, profile);
            while (body.FirstChild != blocks.First()) body.FirstChild!.Remove();

            locked.Project();
            blocks=blocks.Where(b=>!locked.Contains(b)).ToArray();
            var captions=new Dictionary<W.Paragraph,CaptionEvidence>();
            for(int i=0;i<blocks.Length;i++)
            {
                if(blocks[i] is not W.Paragraph p || CaptionEvidence.Read(p,
                    CaptionEvidence.Neighbor(blocks,i,-1),CaptionEvidence.Neighbor(blocks,i,1)) is not {} evidence) continue;
                captions[p]=evidence;
                projection.RememberCaption(p,evidence);
            }
            foreach(var p in body.Descendants<W.Paragraph>().ToList()) projection.Fields(p);
            foreach(var t in blocks.OfType<W.Table>()) projection.TableBlocks(t);
            foreach (var p in blocks.OfType<W.Paragraph>())
            {
                headingIds.Remember(p);
                if (!Supplements.Project(p,token) && (p.Descendants<FieldCode>().Any() || p.Elements<SimpleField>().Any()))
                {
                    var caption=captions.GetValueOrDefault(p);
                    if(caption?.Title==null || (caption.Ambiguous && caption.Changed))
                        throw new InvalidDataException("Unsupported field paragraph");
                    if(caption.Changed || caption.Ambiguous)
                        File.AppendAllText(Path.Combine(folder,"export-report.md"),$"\n- DOCX114 {caption.Title}. {caption.Explanation}");
                    var suffix=projection.CaptionId(p);
                    foreach (var child in p.ChildElements.Where(c=>c is not ParagraphProperties).ToList())
                        child.Remove();
                    p.ParagraphProperties?.RemoveAllChildren<ParagraphStyleId>();
                    p.Append(new W.Run(new W.Text(caption.Kind+": "+caption.Title+suffix)));
                }
                if (p.ParagraphProperties?.SectionProperties is {} section && sections.Contains(section))
                    p.InsertAfterSelf(new W.Paragraph(new W.Run(new W.Text(
                        token + (section == sections[0] ? "BeginLandscapeSection" : "EndLandscapeSection")))));
            }
        }
        else
        {
            modular?.CaptureLocked(locked, main);
            modular?.ApplyCover(doc, body, front);
            int repaired=CoverProfile.Identifiers(doc,identity,write:true);
            if(repaired>0)
            {
                if(modular!=null) modular.RecordHeaderRepair(repaired);
                else Console.WriteLine($"DOCX118 synchronized {repaired} header copies from the cover.");
            }
            var singleIds=MarkdownCheck.Validate(args[0]=="check" ? args[2] : markdown, main.StyleDefinitionsPart!.Styles!, modular?.Headings);
            var input=Draft.Prepare(locked,args[0]=="check"?args[2]:markdown,temp.FullName,token,final,
                Path.Combine(modular == null ? folder : temp.FullName,"warnings.txt"),
                modular == null ? null : modular.DraftWarning);
            var intermediate = Path.Combine(temp.FullName,"edited.docx");
            ConvertFile("-f",dialect+"+raw_html","-t","docx","--sandbox","--lua-filter",
                Path.Combine(AppContext.BaseDirectory,"image.lua"),"-o",intermediate,
                input);
            using var edited = WordprocessingDocument.Open(intermediate,false);
            Assembly.Rebuild(profile,locked,folder, token, body, main, blocks, sections, edited.MainDocumentPart!, singleIds, modular?.Headings);
            BodyBookmark.Restore(body,front,ranges);
        }
    }
    Review.Verify(scratch);
    if (export)
    {
        ConvertFile(scratch,"-t",dialect,"--wrap=none","--extract-media=.","-o",markdown);
        var lines=File.ReadLines(markdown).Select(locked.Restore).Select(projection.Restore).Select(line=>line switch {
            _ when line == token+"BeginLandscapeSection" => "<!-- section:start orientation=landscape -->",
            _ when line == token+"EndLandscapeSection" => "<!-- section:end -->",
            _ => System.Text.RegularExpressions.Regex.Replace(line,token+"(Title|Section)([A-Z])$",m=>
                " {appendix"+(m.Groups[1].Value=="Title"?"-title":"")+"="+m.Groups[2].Value+"}")
        }).ToArray();
        var keys=headingIds.Resolve(lines,split==null);
        File.WriteAllLines(markdown,Contents.Add(lines));
        if(File.ReadLines(markdown).Any(l=>l.Trim()=="[TABLE]"))
            throw new InvalidDataException("Pandoc could not represent a table");
        foreach(var key in locked.Keys)
            if(File.ReadLines(markdown).Count(line=>line==Locked.Marker(key))!=1)
                throw new InvalidDataException("Lost locked item "+key);
        split?.Write(folder, hash, locked.Keys.ToArray(), keys);
        Directory.Move(folder,destination);
    }
    if(args[0]=="import" && identity!=null)
    {
        using var built=WordprocessingDocument.Open(scratch,false);
        CoverProfile.VerifyIdentifiers(built,identity);
    }
    if(args[0]=="import" && corrections.Length>0)
    {
        using var built=WordprocessingDocument.Open(scratch,false);
        var verified=AppendixCaption.Verify(built.MainDocumentPart!.Document.Body!,profile,corrections).ToArray();
        if(modular!=null) modular.RecordCorrections(verified);
        else foreach(var change in verified) Console.WriteLine(change.Reason+" "+change.Target);
    }
    if (modular != null) modular.Publish(scratch,profile);
    else if(args[0]=="import") File.Copy(scratch,args[2]);
}
catch (Exception error)
{
    modular?.ReportFailure(error);
    Console.Error.WriteLine(error.Message);
    Environment.ExitCode = 1;
}
finally
{
    modular?.Dispose();
    temp.Delete(true);
    if (export && Directory.Exists(folder)) Directory.Delete(folder,true);
}
