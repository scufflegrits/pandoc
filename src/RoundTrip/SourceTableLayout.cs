using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

// Borrow formatting only. Markdown still owns the cell contents.
static class SourceTableLayout
{
    static string? Identity(Table table) =>
        table.PreviousSibling() is Paragraph caption &&
        CaptionEvidence.Read(caption,caption.PreviousSibling(),table)?.Kind=="Table"
            ? HeadingIds.Existing(caption) : null;

    static void Copy<T>(OpenXmlCompositeElement? from, OpenXmlCompositeElement to)
        where T : OpenXmlElement
    {
        to.RemoveAllChildren<T>();
        if (from?.GetFirstChild<T>() is {} property)
            to.AddChild(property.CloneNode(true));
    }

    public static void Restore(OpenXmlElement[] source, List<OpenXmlElement> output, Locked locked)
    {
        var originals = source.OfType<Table>().Where(t => !locked.Contains(t) && Identity(t) != null)
            .GroupBy(Identity).Where(g => g.Count() == 1).ToDictionary(g => g.Key!, g => g.Single());
        for (int i = 1; i < output.Count; i++)
        {
            if (output[i] is Table table && output[i-1] is Paragraph caption &&
                AppendixCaption.Instructions(caption).Any(code => code.StartsWith("SEQ Table ")) &&
                Projection.Key(caption) is {} key && originals.TryGetValue(key, out var original))
                Restore(original, table);
        }
    }

    static void Restore(Table original, Table table)
    {
        var grid = original.GetFirstChild<TableGrid>();
        var target = table.GetFirstChild<TableGrid>();
        var rows = original.Elements<TableRow>().ToArray();
        var edited = table.Elements<TableRow>().ToArray();
        if (grid == null || target == null ||
            grid.Elements<GridColumn>().Count() != target.Elements<GridColumn>().Count() ||
            rows.Length != edited.Length || original.Descendants<VerticalMerge>().Any()) return;

        static int Span(TableCell cell) => cell.TableCellProperties?.GridSpan?.Val?.Value ?? 1;
        foreach (var (before, after) in rows.Zip(edited))
            if (!before.Elements<TableCell>().Select(Span).SequenceEqual(after.Elements<TableCell>().Select(Span)))
                return;

        target.RemoveAllChildren<GridColumn>();
        foreach (var col in grid.Elements<GridColumn>()) target.Append(col.CloneNode(true));
        var a = original.GetFirstChild<TableProperties>();
        var b = table.GetFirstChild<TableProperties>() ?? table.PrependChild(new TableProperties());
        Copy<TableStyle>(a,b);
        Copy<TableWidth>(a,b);
        Copy<TableJustification>(a,b);
        Copy<TableIndentation>(a,b);
        Copy<TableBorders>(a,b);
        Copy<TableLayout>(a,b);
        Copy<TableCellMarginDefault>(a,b);
        Copy<TableLook>(a,b);
        foreach (var (before, after) in rows.Zip(edited))
        {
            var props = after.TableRowProperties ??= new TableRowProperties();
            Copy<TableHeader>(before.TableRowProperties,props);
            Copy<CantSplit>(before.TableRowProperties,props);
            Copy<TableRowHeight>(before.TableRowProperties,props);
            foreach (var (oldCell, cell) in before.Elements<TableCell>().Zip(after.Elements<TableCell>()))
            {
                var old = oldCell.TableCellProperties;
                var current = cell.TableCellProperties ??= new TableCellProperties();
                Copy<TableCellWidth>(old,current);
                Copy<TableCellBorders>(old,current);
                Copy<TableCellMargin>(old,current);
                Copy<TableCellVerticalAlignment>(old,current);
                Copy<Shading>(old,current);
                RestoreParagraphs(oldCell, cell);
            }
        }
    }

    static void RestoreParagraphs(TableCell oldCell, TableCell cell)
    {
        var original = oldCell.Elements<Paragraph>().ToArray();
        var rebuilt = cell.Elements<Paragraph>().ToArray();
        if (original.Length == 0) return;
        // A rebuilt list already has one paragraph per item. Borrow the
        // source styles only when each item still has the same boundaries.
        if (original.Length == rebuilt.Length && original.Zip(rebuilt).All(pair =>
            pair.First.ParagraphProperties?.NumberingProperties != null &&
            pair.Second.ParagraphProperties?.NumberingProperties != null &&
            pair.First.Descendants<Break>().Count() == pair.Second.Descendants<Break>().Count()))
        {
            foreach (var (before, after) in original.Zip(rebuilt))
            {
                Copy<ParagraphStyleId>(before.ParagraphProperties, after.ParagraphProperties!);
                Copy<Justification>(before.ParagraphProperties, after.ParagraphProperties!);
            }
            return;
        }
        if (rebuilt.Length != 1) return;
        var first = cell.Elements<Paragraph>().Single();
        if (original.Length > 1)
        {
            // Export joins source paragraphs with <br>. Pandoc emits a run
            // for each break. Keep edited runs and restore only proven boundaries.
            var breaks = first.Descendants<Break>().ToArray();
            if (original.Any(p => p.Descendants<Break>().Any()) || breaks.Length != original.Length-1 ||
                breaks.Any(br => br.Type != null || br.Parent is not Run run || run.Parent != first ||
                    run.ChildElements.Any(x => x != br && x is not RunProperties))) return;
            var current = first;
            foreach (var br in breaks)
            {
                var boundary = br.Parent!;
                var next = current.InsertAfterSelf(new Paragraph());
                foreach (var element in boundary.ElementsAfter().ToArray())
                {
                    element.Remove();
                    next.Append(element);
                }
                boundary.Remove();
                current = next;
            }
        }
        foreach (var (before, after) in original.Zip(cell.Elements<Paragraph>()))
        {
            var properties = after.ParagraphProperties ??= new ParagraphProperties();
            Copy<ParagraphStyleId>(before.ParagraphProperties, properties);
            Copy<Justification>(before.ParagraphProperties, properties);
        }
    }
}
