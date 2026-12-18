using System.Buffers.Binary;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Drawing.Pictures;
using D = DocumentFormat.OpenXml.Drawing.Wordprocessing;

static class Png
{
    public static Paragraph Insert(MainDocumentPart main,string folder,string path,uint id)
    {
        if (!Regex.IsMatch(path,@"\A(?:\./)?media/[A-Za-z0-9_ -][A-Za-z0-9_. -]*\.[Pp][Nn][Gg]\z"))
            throw new InvalidDataException("Expected a local PNG in media/ with a simple filename");
        var dir = new DirectoryInfo(Path.Combine(folder,"media"));
        var file = new FileInfo(Path.Combine(dir.FullName,Path.GetFileName(path)));
        if (!dir.Exists || dir.LinkTarget!=null || !file.Exists || file.LinkTarget!=null || file.Length is < 33 or > 16777216)
            throw new InvalidDataException("Missing, linked or oversized PNG: "+path);
        using var input=file.OpenRead();
        Span<byte> header=stackalloc byte[24];
        input.ReadExactly(header);
        if (!header[..16].SequenceEqual(Convert.FromHexString("89504E470D0A1A0A0000000D49484452")))
            throw new InvalidDataException("Invalid PNG header");
        int w=BinaryPrimitives.ReadInt32BigEndian(header[16..]);
        int h=BinaryPrimitives.ReadInt32BigEndian(header[20..]);
        if (w<=0 || h<=0 || (long)w*h>40000000) throw new InvalidDataException("Invalid PNG dimensions");
        double scale=Math.Min(9525d,Math.Min(5486400d/w,5486400d/h));
        long cx=Math.Max(1,(long)(w*scale)), cy=Math.Max(1,(long)(h*scale));
        var part=main.AddImagePart(ImagePartType.Png);
        input.Position=0;
        part.FeedData(input);
        var picture=new P.Picture(
            new P.NonVisualPictureProperties(new P.NonVisualDrawingProperties {Id=id,Name="Picture "+id},
                new P.NonVisualPictureDrawingProperties()),
            new P.BlipFill(new A.Blip {Embed=main.GetIdOfPart(part)},new A.Stretch(new A.FillRectangle())),
            new P.ShapeProperties(new A.Transform2D(new A.Offset {X=0,Y=0},new A.Extents {Cx=cx,Cy=cy}),
                new A.PresetGeometry(new A.AdjustValueList()) {Preset=A.ShapeTypeValues.Rectangle}));
        var inline=new D.Inline(new D.Extent {Cx=cx,Cy=cy},new D.DocProperties {Id=id,Name="Picture "+id},
            new A.Graphic(new A.GraphicData(picture) {Uri="http://schemas.openxmlformats.org/drawingml/2006/picture"}));
        return new Paragraph(new Run(new Drawing(inline)));
    }
}
