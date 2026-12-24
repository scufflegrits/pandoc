using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Text.RegularExpressions;

sealed record MergeRegion(int Row,int Column,int Columns)
{
    public int Rows { get; set; }=1;
    public string Type=>Rows==1 ? "Horizontal" : Columns==1 ? "Vertical" : "Combined";
    internal string Span=>Columns==1 ? "1 column" : $"{Columns} columns";
}

sealed record InventoryTable(int Block,string Section,string Location,string? Caption,bool Nested,int Images,
    List<MergeRegion> MergedRegions)
{
    internal string Name=>Caption??"No caption";
    internal string Spans=>string.Join(", ",MergedRegions.Select(m=>m.Span).Distinct());
}

sealed record DocumentStatistics(int Tables,int NestedTables,int Images,int ImagesInTables,
    int TablesWithImages,int MergedRegions,int TablesWithMerges,int AffectedBlocks,int TablesWithFindings)
{
    internal string Summary=>$"Tables: {Tables} (nested: {NestedTables}). Images: {Images} ({ImagesInTables} in {TablesWithImages} tables). "+
        $"Merged regions: {MergedRegions} in {TablesWithMerges} tables. Body blocks with findings: {AffectedBlocks}, including {TablesWithFindings} top-level tables.";
}

sealed partial class SourceLint
{
    static List<MergeRegion> Regions(Table table)
    {
        var regions=new List<MergeRegion>();
        var active=new Dictionary<(int,int),MergeRegion>();
        int row=0;
        foreach(var tr in table.Elements<TableRow>())
        {
            row++;
            var next=new Dictionary<(int,int),MergeRegion>();
            int column=1+(tr.TableRowProperties?.GetFirstChild<GridBefore>()?.Val?.Value??0);
            var cells=tr.Elements<TableCell>().Select(c=>c.TableCellProperties).ToArray();
            for(int i=0;i<cells.Length;i++)
            {
                var props=cells[i];
                int width=Math.Max(1,props?.GridSpan?.Val?.Value??1);
                // Older Word files can express a horizontal span as a chain of cells.
                if(props?.GetFirstChild<HorizontalMerge>()?.Val?.Value==MergedCellValues.Restart)
                    while(i+1<cells.Length && cells[i+1]?.GetFirstChild<HorizontalMerge>() is {} h &&
                          h.Val?.Value!=MergedCellValues.Restart)
                        width+=Math.Max(1,cells[++i]?.GridSpan?.Val?.Value??1);
                var vertical=props?.VerticalMerge;
                var key=(column,width);
                if(vertical!=null && vertical.Val?.Value!=MergedCellValues.Restart && active.TryGetValue(key,out var prior))
                {
                    prior.Rows++;
                    next[key]=prior;
                }
                else if(width>1 || vertical?.Val?.Value==MergedCellValues.Restart)
                {
                    var region=new MergeRegion(row,column,width);
                    regions.Add(region);
                    if(vertical!=null) next[key]=region;
                }
                column+=width;
            }
            active=next;
        }
        regions.RemoveAll(r=>r.Rows==1 && r.Columns==1);
        return regions;
    }

    public void Inventory(LintReport report)
    {
        var blocks=main.Document.Body!.ChildElements.ToArray();
        var affected=findings.Where(f=>f.Block>0).Select(f=>f.Block).ToHashSet();
        int images=0;
        var tables=report.TableInventory;
        for(int i=0;i<blocks.Length;i++)
        {
            var root=blocks[i];
            var counts=new Dictionary<Table,int>();
            // Count placements, not unique media files. Ignore alternate fallback copies.
            foreach(var image in root.Descendants().Where(e=>e.LocalName is "blip" or "imagedata"))
            {
                if(image.Ancestors<AlternateContentFallback>().Any()) continue;
                images++;
                if(image.Ancestors<Table>().FirstOrDefault() is {} owner)
                    counts[owner]=counts.GetValueOrDefault(owner)+1;
            }
            string? outer=null;
            string position=tableNumbers.TryGetValue(i+1,out var number)
                ? $"Table {number} in section (block {i+1})" : $"Block {i+1}";
            var found=root.Descendants<Table>();
            if(root is Table top) found=found.Prepend(top);
            foreach(var t in found)
            {
                bool nested=t.Ancestors<Table>().Any();
                var prior=t==root ? CaptionEvidence.Neighbor(blocks,i,-1) : t.PreviousSibling();
                string? caption=null;
                if(prior is Paragraph p && Visible(p) is string value &&
                   (Regex.IsMatch(value,@"^Table\s+[A-Z]?\d") || CaptionEvidence.Read(p,null,t)?.Kind=="Table"))
                    caption=value;
                string location=position+Position(t,root);
                if(nested && outer!=null) location+=" in "+outer;
                if(!nested) outer=caption;
                tables.Add(new(i+1,paths.GetValueOrDefault(i+1,paths.Count==0?"Section unavailable":"Front matter"),
                    location,caption,nested,counts.GetValueOrDefault(t),Regions(t)));
            }
        }
        report.Statistics=new(tables.Count,tables.Count(t=>t.Nested),images,tables.Sum(t=>t.Images),
            tables.Count(t=>t.Images>0),tables.Sum(t=>t.MergedRegions.Count),tables.Count(t=>t.MergedRegions.Count>0),
            affected.Count,tables.Where(t=>!t.Nested && affected.Contains(t.Block)).Select(t=>t.Block).Distinct().Count());
    }
}
