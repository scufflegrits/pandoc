using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Globalization;
using System.Text.RegularExpressions;

// Analyze the original blocks for lint and both conversion directions.
// Only the scratch package is ever modified.
static class InstructionTables
{
    public record Boundary(Table First, Table Second, Paragraph[] Gap, int Number,
        string Separator, bool Repeated, string? Reason)
    {
        public bool Safe => Reason == null;
        public string Description => $"Body tables {Number} and {Number+1} ({Separator}). " +
            (Safe ? "Matching columns and consecutive instruction steps." : Reason);
    }

    static string[] Labels(TableRow row) =>
        row.Elements<TableCell>().Select(c=>c.InnerText.Trim()).ToArray();

    static int? Step(TableRow row, int column)
    {
        var cell = row.Elements<TableCell>().ElementAtOrDefault(column);
        var value = cell?.InnerText.Trim().TrimEnd('.',')');
        return int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out var n) && n > 0 ? n : null;
    }

    static bool Plain(Table table, int width, int step, bool header)
    {
        // A dropped header or moved row must not hide a field, revision,
        // control, bookmark, drawing, nested table or automatically numbered step.
        if (table.Descendants().Any(e=>e.LocalName.EndsWith("Change",StringComparison.Ordinal) ||
            e.LocalName is "ins" or "del" or "moveFrom" or "moveTo" or "cellIns" or "cellDel" or "cellMerge" or "sectPr"
                or "gridSpan" or "vMerge" or "hMerge" or "gridBefore" or "gridAfter" or "tblCaption" or "tblDescription"))
            return false;
        if (table.ChildElements.Any(e=>e is not (TableProperties or TableGrid or TableRow))) return false;
        foreach (var row in table.Elements<TableRow>())
        {
            if (row.Elements<TableCell>().Count()!=width ||
                row.ChildElements.Any(e=>e is not (TableRowProperties or TableCell))) return false;
            foreach (var c in row.Elements<TableCell>())
            {
                bool data=(!header || row!=table.Elements<TableRow>().First()) && c!=row.Elements<TableCell>().ElementAt(step);
                if (!c.Elements<Paragraph>().Any() || c.ChildElements.Any(e=>e is not (TableCellProperties or Paragraph)))
                    return false;
                if(!data && (c.Elements<Paragraph>().Count()!=1 || c.Descendants<NumberingProperties>().Any())) return false;
                foreach(var p in c.Elements<Paragraph>())
                {
                    if (p.ChildElements.Any(e=>e is not (ParagraphProperties or Run))) return false;
                    if (p.Elements<Run>().SelectMany(r=>r.ChildElements).Any(e=>
                        e is not (RunProperties or Text or LastRenderedPageBreak) &&
                        !(data && e is Break br && (br.Type==null || br.Type.Value==BreakValues.TextWrapping)))) return false;
                }
            }
        }
        return true;
    }

    static bool Disposable(Paragraph p) =>
        p.ChildElements.All(e=>e is ParagraphProperties or Run) &&
        p.Elements<Run>().All(r=>r.ChildElements.All(e=>e is RunProperties or LastRenderedPageBreak ||
            e is Break br && (br.Type==null || br.Type.Value==BreakValues.Page || br.Type.Value==BreakValues.TextWrapping) ||
            e is Text text && string.IsNullOrWhiteSpace(text.Text))) &&
        !p.Descendants().Any(e=>e.LocalName is "numPr" or "pBdr" or "framePr" or "sectPr" or "outlineLvl" or "ins" or "del" ||
            e.LocalName.EndsWith("Change",StringComparison.Ordinal)) &&
        (p.ParagraphProperties?.ParagraphStyleId?.Val?.Value is null or "Normal");

    static string?[] Grid(Table t) =>
        t.GetFirstChild<TableGrid>()?.Elements<GridColumn>().Select(c=>c.Width?.Value).ToArray() ?? [];

    public static IEnumerable<Boundary> Find(OpenXmlElement[] blocks)
    {
        int number=0;
        for (int i=0;i<blocks.Length;i++)
        {
            if (blocks[i] is not Table first) continue;
            number++;
            int j=i+1;
            while (j<blocks.Length && blocks[j] is Paragraph p && string.IsNullOrWhiteSpace(p.InnerText)) j++;
            if (j>=blocks.Length || blocks[j] is not Table second) continue;
            var a=first.Elements<TableRow>().ToArray();
            var b=second.Elements<TableRow>().ToArray();
            if (a.Length<2 || b.Length==0) continue;
            var labels=Labels(a[0]);
            if (labels.Length<2) continue;
            var columns=labels.Select((name,index)=>(name,index))
                .Where(x=>Regex.IsMatch(x.name,@"^steps?(?:\s*(?:#|no\.?|number))?$",
                    RegexOptions.IgnoreCase|RegexOptions.CultureInvariant)).ToArray();
            bool repeated=labels.SequenceEqual(Labels(b[0]));
            if (columns.Length!=1 && (!repeated || labels.Count(s=>s!="")<2)) continue;
            int col=columns.Length==1 ? columns[0].index : 0;
            var last=Step(a[^1],col);
            if (!repeated && (last==null || (Step(b[0],col)!=last+1 &&
                (b.Length<2 || Step(b[1],col)!=last+1)))) continue;

            var gap=blocks[(i+1)..j].Cast<Paragraph>().ToArray();
            bool section=gap.Any(p=>p.ParagraphProperties?.SectionProperties!=null);
            bool page=gap.Any(p=>p.Descendants<Break>().Any(br=>br.Type?.Value==BreakValues.Page) ||
                p.ParagraphProperties?.PageBreakBefore!=null);
            string separator=section ? "section break" : page ? "page break" :
                gap.Any(p=>p.Descendants<Break>().Any()) ? "line break" :
                gap.Length==0 ? "adjacent" : "blank paragraph";
            var steps=a.Skip(1).Concat(b.Skip(repeated ? 1 : 0)).Select(r=>Step(r,col)).ToArray();
            var grid=Grid(first);
            string? reason=
                section ? "Review section settings before combining tables." :
                columns.Length!=1 ? "Repeated headings without a unique Step column." :
                (repeated ? b.Length<2 : Step(b[0],col)==null || b[0].Descendants<TableHeader>().Any()) ? "The second table has no matching header and data row." :
                grid.Length!=labels.Length || grid.Any(string.IsNullOrWhiteSpace) || !grid.SequenceEqual(Grid(second)) ? "Column widths differ or are unavailable." :
                !gap.All(Disposable) ? "The separator contains additional structure." :
                !Plain(first,labels.Length,col,true) || !Plain(second,labels.Length,col,repeated) ? "The tables contain complex content." :
                steps.Any(s=>s==null) || steps.Where((step,k)=>k>0 && step!=steps[k-1]+1).Any()
                    ? "Step numbering is unclear or restarts." : null;
            yield return new(first,second,gap,number,separator,repeated,reason);
        }
    }

    public static void Join(Boundary[] boundaries)
    {
        // Work backwards so a chain of three or more tables keeps row order.
        foreach (var pair in boundaries.Reverse().Where(p=>p.Safe))
        {
            var header=pair.First.Elements<TableRow>().First();
            var props=header.TableRowProperties ??= new TableRowProperties();
            props.RemoveAllChildren<TableHeader>();
            props.AddChild(new TableHeader());
            foreach (var row in pair.Second.Elements<TableRow>().Skip(pair.Repeated ? 1 : 0).ToArray())
            {
                row.Remove();
                pair.First.Append(row);
            }
            foreach (var p in pair.Gap) p.Remove();
            pair.Second.Remove();
        }
    }
}
