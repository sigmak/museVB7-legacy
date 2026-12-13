using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using VB7.Compiler;

namespace VB7.Designer;

// ---------------------------------------------------------------------
// Toolbox icon rendering (2026-12-13): turns a ToolboxIconDescriptor
// (VB7.Designer.Core) into a bitmap at the exact DPI pixel size.
//
//  - Built-in controls: vector glyphs drawn with GDI+ on a 16x16
//    grid and scaled by transform, so 150%/200% renders are crisp
//    redraws, not bitmap stretches. No binary assets. One glyph
//    per control, in the VB/Delphi/C# designer tradition (check
//    box with a tick, clock for Timer, folder for dialogs…), flat
//    modern style: slate ink + one accent per group.
//  - Extracted: the control's own ToolboxBitmapAttribute bitmap
//    (.NET) or .ocx PE icon/bitmap, decoded and fitted into the
//    icon box. BMP transparency key (magenta / bottom-left pixel,
//    the classic toolbox-bitmap convention) is honored.
//  - Generated / extraction failure: initials tile (shape by
//    origin, deterministic accent) — never blank.
//
// Bitmaps are cached by (icon id, pixel size, source stamp) and
// shared by every row; callers must not dispose them. UI thread
// only (the palette).
// ---------------------------------------------------------------------

public static class ToolboxIconRenderer
{
    private static readonly Dictionary<string, Bitmap> Cache = new();

    private static readonly Color Ink = Color.FromArgb(0x33, 0x41, 0x55);
    private static readonly Color Paper = Color.White;
    private static readonly Color Faint = Color.FromArgb(0xCBD5E1);

    /// <summary>Icon bitmap for a palette item at
    /// <paramref name="pixelSize"/> (ToolboxIcons.PixelSize of the
    /// current DPI scale). Cached; do not dispose.</summary>
    public static Bitmap Render(PaletteItem item, int pixelSize)
    {
        var descriptor = ToolboxIcons.For(item);
        var key = descriptor.Id + "|" + pixelSize + "|" +
                  SourceStamp(descriptor);
        if (Cache.TryGetValue(key, out var cached)) return cached;
        var bitmap = descriptor.Kind switch
        {
            ToolboxIconKind.BuiltIn =>
                DrawBuiltIn(descriptor.Id, GroupAccent(item.Group),
                    pixelSize),
            ToolboxIconKind.Extracted =>
                DrawExtracted(descriptor, pixelSize) ??
                DrawGenerated(descriptor, pixelSize),
            _ => DrawGenerated(descriptor, pixelSize),
        };
        Cache[key] = bitmap;
        return bitmap;
    }

    /// <summary>Accent color per toolbox group (built-in glyphs).</summary>
    private static Color GroupAccent(string group) => group switch
    {
        ControlCatalog.AdditionalGroup =>
            Color.FromArgb(0x7C, 0x3A, 0xED),
        ControlCatalog.NetGroup => Color.FromArgb(0x0D, 0x94, 0x88),
        ControlCatalog.DialogsGroup =>
            Color.FromArgb(0xD9, 0x77, 0x06),
        ControlCatalog.CustomGroup =>
            Color.FromArgb(0xE1, 0x1D, 0x48),
        _ => Theme.Accent,
    };

    private static string SourceStamp(ToolboxIconDescriptor d)
    {
        string Stamp(string? path)
        {
            if (path is null) return "";
            try
            {
                var info = new FileInfo(path);
                return info.Exists
                    ? path + ":" + info.Length + ":" +
                      info.LastWriteTimeUtc.Ticks
                    : path + ":missing";
            }
            catch
            {
                return path;
            }
        }
        return Stamp(d.AssemblyPath) + Stamp(d.OcxPath) +
               Stamp(d.ImageFile);
    }

    // ---- extracted original icons ------------------------------------

    private static Bitmap? DrawExtracted(
        ToolboxIconDescriptor descriptor, int pixelSize)
    {
        ToolboxImage? image = null;
        if (descriptor.OcxPath is { } ocxPath)
            image = ToolboxBitmap.FromFile(ocxPath);
        if (image is null && descriptor.AssemblyPath is { } assembly)
            image = ToolboxBitmap.FromAssembly(assembly,
                descriptor.ResourceNames);
        if (image is null && descriptor.ImageFile is { } file)
            image = ToolboxBitmap.FromFile(file,
                descriptor.AssemblyPath is { } asm
                    ? Path.GetDirectoryName(asm) : null);
        if (image is null) return null;
        try
        {
            using var stream = new MemoryStream(image.Bytes);
            Bitmap source;
            if (image.Format == ToolboxImageFormat.Ico)
            {
                using var icon = new Icon(stream, pixelSize,
                    pixelSize);
                source = icon.ToBitmap();
            }
            else
            {
                using var decoded = Image.FromStream(stream);
                source = new Bitmap(decoded);
            }
            using (source)
            {
                if (image.Format == ToolboxImageFormat.Bmp &&
                    source.Width > 0 && source.Height > 0)
                {
                    // Classic toolbox-bitmap transparency: magenta
                    // and/or the bottom-left pixel color.
                    source.MakeTransparent(
                        Color.FromArgb(255, 0, 255));
                    source.MakeTransparent(source.GetPixel(
                        0, source.Height - 1));
                }
                var result = new Bitmap(pixelSize, pixelSize,
                    PixelFormat.Format32bppArgb);
                using var g = Graphics.FromImage(result);
                g.InterpolationMode =
                    InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.Half;
                var scale = Math.Min(
                    (float)pixelSize / source.Width,
                    (float)pixelSize / source.Height);
                var w = Math.Max(1, (int)Math.Round(
                    source.Width * scale));
                var h = Math.Max(1, (int)Math.Round(
                    source.Height * scale));
                g.DrawImage(source,
                    (pixelSize - w) / 2, (pixelSize - h) / 2, w, h);
                return result;
            }
        }
        catch (Exception ex) when (ex is ArgumentException or
                                   InvalidOperationException or
                                   OutOfMemoryException)
        {
            return null; // undecodable: generated tile instead
        }
    }

    // ---- generated initials tile --------------------------------------

    private static Bitmap DrawGenerated(
        ToolboxIconDescriptor descriptor, int pixelSize)
    {
        var bitmap = NewCanvas(pixelSize, out var g);
        using (g)
        {
            var accent = Color.FromArgb(
                unchecked((int)(0xFF000000u |
                                (uint)descriptor.AccentRgb)));
            using var fill = new SolidBrush(accent);
            switch (descriptor.Shape)
            {
                case ToolboxIconShape.Circle:
                    g.FillEllipse(fill, 1f, 1f, 14f, 14f);
                    break;
                case ToolboxIconShape.Diamond:
                    using (var path = new GraphicsPath())
                    {
                        path.AddPolygon(new[]
                        {
                            new PointF(8f, 0.8f),
                            new PointF(15.2f, 8f),
                            new PointF(8f, 15.2f),
                            new PointF(0.8f, 8f),
                        });
                        g.FillPath(fill, path);
                    }
                    break;
                default:
                    using (var path = RoundedRect(1f, 1f, 14f, 14f,
                               3.5f))
                        g.FillPath(fill, path);
                    break;
            }
            using var font = new Font("Segoe UI",
                descriptor.Initials.Length > 1 ? 6.2f : 8f,
                FontStyle.Bold, GraphicsUnit.Pixel);
            using var format = new StringFormat
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center,
            };
            g.DrawString(descriptor.Initials, font, Brushes.White,
                new RectangleF(0f, 0.5f, 16f, 15f), format);
        }
        return bitmap;
    }

    // ---- built-in vector glyphs ----------------------------------------
    //
    // Drawn on a 16x16 grid; the graphics transform scales to the
    // target pixel size, so every glyph is a crisp redraw at any
    // DPI. Ink = slate outline, accent = group color, paper = fill.

    private static Bitmap NewCanvas(int pixelSize, out Graphics g)
    {
        var bitmap = new Bitmap(pixelSize, pixelSize,
            PixelFormat.Format32bppArgb);
        g = Graphics.FromImage(bitmap);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.Half;
        g.TextRenderingHint = TextRenderingHint.AntiAlias;
        g.ScaleTransform(pixelSize / 16f, pixelSize / 16f);
        return bitmap;
    }

    private static GraphicsPath RoundedRect(
        float x, float y, float w, float h, float r)
    {
        var path = new GraphicsPath();
        path.AddArc(x, y, r * 2, r * 2, 180, 90);
        path.AddArc(x + w - r * 2, y, r * 2, r * 2, 270, 90);
        path.AddArc(x + w - r * 2, y + h - r * 2, r * 2, r * 2,
            0, 90);
        path.AddArc(x, y + h - r * 2, r * 2, r * 2, 90, 90);
        path.CloseFigure();
        return path;
    }

    private sealed class Glyph : IDisposable
    {
        public readonly Graphics G;
        public readonly Color Accent;
        public readonly Pen InkPen = new(Ink, 1.15f);
        public readonly Pen AccentPen;
        public readonly Pen FaintPen = new(Faint, 1f);
        public readonly SolidBrush AccentBrush;
        public readonly SolidBrush PaperBrush = new(Paper);
        public readonly SolidBrush InkBrush = new(Ink);
        public readonly SolidBrush SoftBrush;

        public Glyph(Graphics g, Color accent)
        {
            G = g;
            Accent = accent;
            AccentPen = new Pen(accent, 1.15f);
            AccentBrush = new SolidBrush(accent);
            SoftBrush = new SolidBrush(Color.FromArgb(
                36, accent.R, accent.G, accent.B));
            InkPen.LineJoin = LineJoin.Round;
            AccentPen.LineJoin = LineJoin.Round;
        }

        public void Box(float x, float y, float w, float h,
            bool fill = true)
        {
            if (fill) G.FillRectangle(PaperBrush, x, y, w, h);
            G.DrawRectangle(InkPen, x, y, w, h);
        }

        public void RoundBox(float x, float y, float w, float h,
            float r, bool soft = false)
        {
            using var path = RoundedRect(x, y, w, h, r);
            G.FillPath(soft ? SoftBrush : PaperBrush, path);
            G.DrawPath(InkPen, path);
        }

        public void Line(float x1, float y1, float x2, float y2,
            Pen? pen = null) =>
            G.DrawLine(pen ?? InkPen, x1, y1, x2, y2);

        public void Lines(Pen pen, params PointF[] points) =>
            G.DrawLines(pen, points);

        public void Dot(float cx, float cy, float r,
            Brush? brush = null) =>
            G.FillEllipse(brush ?? AccentBrush,
                cx - r, cy - r, r * 2, r * 2);

        public void Circle(float x, float y, float d,
            bool fill = true)
        {
            if (fill) G.FillEllipse(PaperBrush, x, y, d, d);
            G.DrawEllipse(InkPen, x, y, d, d);
        }

        public void Triangle(PointF a, PointF b, PointF c,
            Brush? brush = null) =>
            G.FillPolygon(brush ?? InkBrush, new[] { a, b, c });

        public void Text(string text, float size, float x, float y,
            float w, float h, Color? color = null,
            FontStyle style = FontStyle.Bold)
        {
            using var font = new Font("Segoe UI", size, style,
                GraphicsUnit.Pixel);
            using var brush = new SolidBrush(color ?? Ink);
            using var format = new StringFormat
            {
                Alignment = StringAlignment.Center,
                LineAlignment = StringAlignment.Center,
            };
            G.DrawString(text, font, brush,
                new RectangleF(x, y, w, h), format);
        }

        public void Dispose()
        {
            InkPen.Dispose();
            AccentPen.Dispose();
            FaintPen.Dispose();
            AccentBrush.Dispose();
            PaperBrush.Dispose();
            InkBrush.Dispose();
            SoftBrush.Dispose();
        }
    }

    private static Bitmap DrawBuiltIn(
        string id, Color accent, int pixelSize)
    {
        var bitmap = NewCanvas(pixelSize, out var graphics);
        using (graphics)
        using (var p = new Glyph(graphics, accent))
        {
            switch (id)
            {
                case "label":
                    p.Text("A", 10f, 0f, 0f, 10f, 12f, accent);
                    p.Line(2f, 13.5f, 14f, 13.5f, p.FaintPen);
                    p.Line(10.5f, 5f, 14f, 5f, p.FaintPen);
                    p.Line(10.5f, 8.5f, 14f, 8.5f, p.FaintPen);
                    break;
                case "textbox":
                    p.Box(1.5f, 4f, 13f, 8f);
                    p.Line(4f, 6.2f, 4f, 9.8f, p.AccentPen);
                    p.Line(6f, 8f, 11.5f, 8f, p.FaintPen);
                    break;
                case "commandbutton":
                    p.RoundBox(1.5f, 4f, 13f, 8f, 2f, soft: true);
                    p.Line(5f, 8f, 11f, 8f, p.AccentPen);
                    break;
                case "checkbox":
                    p.Box(1.5f, 3.5f, 7f, 7f);
                    p.Lines(p.AccentPen, new PointF(3f, 7f),
                        new PointF(4.8f, 9f), new PointF(7.5f, 5f));
                    p.Line(10.5f, 5.5f, 14.5f, 5.5f, p.FaintPen);
                    p.Line(10.5f, 8.5f, 13.5f, 8.5f, p.FaintPen);
                    break;
                case "optionbutton":
                    p.Circle(1.5f, 3.5f, 7f);
                    p.Dot(5f, 7f, 1.9f);
                    p.Line(10.5f, 5.5f, 14.5f, 5.5f, p.FaintPen);
                    p.Line(10.5f, 8.5f, 13.5f, 8.5f, p.FaintPen);
                    break;
                case "combobox":
                    p.Box(1.5f, 4f, 13f, 8f);
                    p.Line(10f, 4f, 10f, 12f);
                    p.Triangle(new PointF(10.9f, 6.8f),
                        new PointF(13.6f, 6.8f),
                        new PointF(12.25f, 9.6f), p.AccentBrush);
                    p.Line(3.5f, 8f, 8f, 8f, p.FaintPen);
                    break;
                case "listbox":
                    p.Box(1.5f, 2.5f, 13f, 11f);
                    p.G.FillRectangle(p.SoftBrush, 2.5f, 3.5f,
                        11f, 2.8f);
                    p.Line(4.5f, 4.9f, 10f, 4.9f, p.AccentPen);
                    p.Line(4.5f, 8.2f, 11.5f, 8.2f, p.FaintPen);
                    p.Line(4.5f, 11.2f, 9f, 11.2f, p.FaintPen);
                    break;
                case "frame":
                    p.Line(1.5f, 5f, 1.5f, 13.5f);
                    p.Line(1.5f, 13.5f, 14.5f, 13.5f);
                    p.Line(14.5f, 13.5f, 14.5f, 3.5f);
                    p.Line(14.5f, 3.5f, 7.5f, 3.5f);
                    p.Line(1.5f, 3.5f, 3f, 3.5f);
                    p.Text("F", 5.5f, 2.8f, 0.8f, 5f, 5.5f, accent);
                    p.Box(5f, 7.5f, 6f, 3.5f);
                    break;
                case "picturebox":
                    p.Box(1.5f, 2.5f, 13f, 11f);
                    p.Dot(11f, 5.5f, 1.4f,
                        new SolidBrush(Color.FromArgb(0xF5, 0x9E,
                            0x0B)));
                    p.Lines(p.AccentPen, new PointF(2.5f, 12.5f),
                        new PointF(6f, 8f), new PointF(8.5f, 10.5f),
                        new PointF(10.5f, 8.8f),
                        new PointF(13.5f, 12.5f));
                    break;
                case "image":
                    p.Dot(11.5f, 4.5f, 1.7f,
                        new SolidBrush(Color.FromArgb(0xF5, 0x9E,
                            0x0B)));
                    p.Lines(p.AccentPen, new PointF(1.5f, 13.5f),
                        new PointF(6f, 7f), new PointF(9f, 10.5f),
                        new PointF(11f, 8.5f),
                        new PointF(14.5f, 13.5f));
                    p.Line(1.5f, 13.5f, 14.5f, 13.5f);
                    break;
                case "timer":
                    p.Circle(2.5f, 2.5f, 11f);
                    p.Line(8f, 8f, 8f, 4.8f, p.AccentPen);
                    p.Line(8f, 8f, 10.6f, 9.4f, p.AccentPen);
                    p.Dot(8f, 8f, 0.9f, p.InkBrush);
                    break;
                case "hscrollbar":
                    p.RoundBox(1f, 5.5f, 14f, 5f, 2.5f);
                    p.G.FillRectangle(p.AccentBrush, 5.5f, 6.3f,
                        5f, 3.4f);
                    p.Triangle(new PointF(3.6f, 6.8f),
                        new PointF(3.6f, 9.2f),
                        new PointF(2.2f, 8f));
                    p.Triangle(new PointF(12.4f, 6.8f),
                        new PointF(12.4f, 9.2f),
                        new PointF(13.8f, 8f));
                    break;
                case "vscrollbar":
                    p.RoundBox(5.5f, 1f, 5f, 14f, 2.5f);
                    p.G.FillRectangle(p.AccentBrush, 6.3f, 5.5f,
                        3.4f, 5f);
                    p.Triangle(new PointF(6.8f, 3.6f),
                        new PointF(9.2f, 3.6f),
                        new PointF(8f, 2.2f));
                    p.Triangle(new PointF(6.8f, 12.4f),
                        new PointF(9.2f, 12.4f),
                        new PointF(8f, 13.8f));
                    break;
                case "menu":
                    p.Box(1.5f, 2f, 13f, 3.4f);
                    p.Line(3.5f, 3.7f, 6f, 3.7f, p.AccentPen);
                    p.Line(8f, 3.7f, 10.5f, 3.7f, p.FaintPen);
                    p.Box(2.5f, 5.4f, 8f, 8f);
                    p.G.FillRectangle(p.SoftBrush, 3.3f, 6.2f,
                        6.4f, 2.4f);
                    p.Line(4.3f, 9.8f, 9.3f, 9.8f, p.FaintPen);
                    p.Line(4.3f, 12.2f, 8f, 12.2f, p.FaintPen);
                    break;
                case "datagrid":
                    p.Box(1.5f, 3f, 13f, 10f);
                    p.G.FillRectangle(p.SoftBrush, 2.1f, 3.6f,
                        11.8f, 2.6f);
                    p.Line(1.5f, 6.4f, 14.5f, 6.4f);
                    p.Line(1.5f, 9.7f, 14.5f, 9.7f, p.FaintPen);
                    p.Line(5.8f, 3f, 5.8f, 13f, p.FaintPen);
                    p.Line(10.2f, 3f, 10.2f, 13f, p.FaintPen);
                    break;
                case "shape":
                    p.G.DrawEllipse(p.AccentPen, 1.5f, 5f, 8f, 8f);
                    p.Box(7f, 2.5f, 7f, 7f, fill: false);
                    break;
                case "line":
                    p.Line(3f, 13f, 13f, 3f, p.AccentPen);
                    p.Box(1.8f, 11.8f, 2.6f, 2.6f);
                    p.Box(11.6f, 1.8f, 2.6f, 2.6f);
                    break;
                case "treeview":
                    p.Box(2f, 2f, 3.4f, 3.4f);
                    p.Line(3.7f, 5.4f, 3.7f, 12f, p.FaintPen);
                    p.Line(3.7f, 8f, 6.5f, 8f, p.FaintPen);
                    p.Line(3.7f, 12f, 6.5f, 12f, p.FaintPen);
                    p.Box(6.5f, 6.3f, 3.4f, 3.4f);
                    p.Box(6.5f, 10.3f, 3.4f, 3.4f);
                    p.Line(11f, 3.7f, 14.5f, 3.7f, p.AccentPen);
                    p.Line(11f, 8f, 14.5f, 8f, p.FaintPen);
                    p.Line(11f, 12f, 13.5f, 12f, p.FaintPen);
                    break;
                case "listview":
                    p.Box(1.5f, 2.5f, 13f, 11f);
                    p.G.FillRectangle(p.SoftBrush, 2.1f, 3.1f,
                        11.8f, 2.6f);
                    p.Line(1.5f, 5.9f, 14.5f, 5.9f, p.FaintPen);
                    foreach (var y in new[] { 7.6f, 10.6f })
                    {
                        p.G.FillRectangle(p.AccentBrush, 3f, y,
                            2.2f, 2.2f);
                        p.Line(6.4f, y + 1.1f, 12.5f, y + 1.1f,
                            p.FaintPen);
                    }
                    break;
                case "tabcontrol":
                    p.Box(2f, 5.5f, 12f, 8f);
                    using (var path = new GraphicsPath())
                    {
                        path.AddLine(2f, 5.5f, 2f, 3f);
                        path.AddLine(2f, 3f, 7f, 3f);
                        path.AddLine(7f, 3f, 8.5f, 5.5f);
                        p.G.FillPath(p.SoftBrush, path);
                        p.G.DrawPath(p.InkPen, path);
                    }
                    p.Line(9.5f, 3.8f, 13.5f, 3.8f, p.FaintPen);
                    p.Line(4.5f, 9.5f, 11.5f, 9.5f, p.FaintPen);
                    break;
                case "tabpage":
                    p.Box(2.5f, 4.5f, 11f, 9f);
                    p.G.FillRectangle(p.SoftBrush, 2.5f, 4.5f,
                        5.5f, 2.6f);
                    p.Line(2.5f, 7.1f, 13.5f, 7.1f, p.FaintPen);
                    p.Line(5f, 10.5f, 11f, 10.5f, p.FaintPen);
                    break;
                case "datetimepicker":
                    p.Box(1f, 4f, 14f, 8f);
                    p.Line(3f, 8f, 8.5f, 8f, p.FaintPen);
                    p.Line(10.5f, 4f, 10.5f, 12f);
                    p.Box(11.3f, 5.2f, 3f, 3f, fill: false);
                    p.Line(11.3f, 6.4f, 14.3f, 6.4f, p.AccentPen);
                    p.Dot(12.8f, 10f, 0.8f);
                    break;
                case "numericupdown":
                    p.Box(1f, 4f, 14f, 8f);
                    p.Text("7", 7f, 1.5f, 4.5f, 8f, 7f, accent);
                    p.Line(10.5f, 4f, 10.5f, 12f);
                    p.Line(10.5f, 8f, 15f, 8f, p.FaintPen);
                    p.Triangle(new PointF(11.6f, 6.8f),
                        new PointF(13.9f, 6.8f),
                        new PointF(12.75f, 5.2f), p.AccentBrush);
                    p.Triangle(new PointF(11.6f, 9.2f),
                        new PointF(13.9f, 9.2f),
                        new PointF(12.75f, 10.8f), p.AccentBrush);
                    break;
                case "richtextbox":
                    p.Box(1.5f, 2.5f, 13f, 11f);
                    p.Text("B", 6f, 2f, 2.8f, 5f, 5f, accent);
                    p.Line(7.5f, 5.3f, 12.5f, 5.3f, p.FaintPen);
                    p.Line(3.5f, 8.6f, 12.5f, 8.6f, p.FaintPen);
                    p.Lines(new Pen(Color.FromArgb(0xE1, 0x1D, 0x48),
                            0.9f),
                        new PointF(3.5f, 11.4f),
                        new PointF(5f, 10.7f), new PointF(6.5f, 11.4f),
                        new PointF(8f, 10.7f), new PointF(9.5f, 11.4f));
                    break;
                case "progressbar":
                    p.RoundBox(1f, 5.5f, 14f, 5f, 2.5f);
                    using (var clip = RoundedRect(1.6f, 6.1f,
                               8.5f, 3.8f, 1.9f))
                        p.G.FillPath(p.AccentBrush, clip);
                    break;
                case "trackbar":
                    p.Line(1.5f, 8f, 14.5f, 8f);
                    foreach (var x in new[] { 3f, 5.5f, 8f, 10.5f,
                                 13f })
                        p.Line(x, 10.8f, x, 12.2f, p.FaintPen);
                    p.RoundBox(6.8f, 4.5f, 2.6f, 7f, 1.2f,
                        soft: true);
                    break;
                case "monthcalendar":
                    p.Box(2f, 3f, 12f, 11f);
                    p.G.FillRectangle(p.AccentBrush, 2.6f, 3.6f,
                        10.8f, 2.8f);
                    p.Line(5f, 1.8f, 5f, 4.2f);
                    p.Line(11f, 1.8f, 11f, 4.2f);
                    foreach (var y in new[] { 8.4f, 11f })
                        foreach (var x in new[] { 4.4f, 6.8f,
                                     9.2f, 11.6f })
                            p.Dot(x, y, 0.75f, p.InkBrush);
                    p.Dot(9.2f, 8.4f, 1.15f);
                    break;
                case "splitcontainer":
                    p.Box(1.5f, 2.5f, 13f, 11f);
                    p.G.FillRectangle(p.SoftBrush, 7.2f, 3.1f,
                        1.6f, 9.8f);
                    p.Line(7.2f, 2.5f, 7.2f, 13.5f, p.FaintPen);
                    p.Line(8.8f, 2.5f, 8.8f, 13.5f, p.FaintPen);
                    p.Dot(8f, 6.5f, 0.6f, p.InkBrush);
                    p.Dot(8f, 8f, 0.6f, p.InkBrush);
                    p.Dot(8f, 9.5f, 0.6f, p.InkBrush);
                    break;
                case "toolstrip":
                    p.RoundBox(1f, 5f, 14f, 6f, 2f);
                    p.Dot(3.2f, 8f, 0.7f, p.InkBrush);
                    p.Dot(3.2f, 6.8f, 0.55f, p.InkBrush);
                    p.Dot(3.2f, 9.2f, 0.55f, p.InkBrush);
                    p.Box(5.2f, 6.3f, 3.4f, 3.4f, fill: false);
                    p.Dot(6.9f, 8f, 1f);
                    p.Box(9.8f, 6.3f, 3.4f, 3.4f, fill: false);
                    p.Line(10.6f, 8f, 12.4f, 8f, p.FaintPen);
                    break;
                case "toolstripbutton":
                    p.RoundBox(2.5f, 2.5f, 11f, 11f, 2.5f,
                        soft: true);
                    p.Lines(p.AccentPen, new PointF(8f, 4.8f),
                        new PointF(9.1f, 7.2f),
                        new PointF(11.6f, 7.5f),
                        new PointF(9.8f, 9.2f),
                        new PointF(10.3f, 11.6f),
                        new PointF(8f, 10.4f),
                        new PointF(5.7f, 11.6f),
                        new PointF(6.2f, 9.2f),
                        new PointF(4.4f, 7.5f),
                        new PointF(6.9f, 7.2f),
                        new PointF(8f, 4.8f));
                    break;
                case "statusstrip":
                    p.Box(1.5f, 2.5f, 13f, 11f);
                    p.G.FillRectangle(p.SoftBrush, 2.1f, 10f,
                        11.8f, 2.9f);
                    p.Line(1.5f, 10f, 14.5f, 10f, p.FaintPen);
                    p.Line(6f, 10f, 6f, 13.5f, p.FaintPen);
                    p.Line(10.5f, 10f, 10.5f, 13.5f, p.FaintPen);
                    p.Dot(12.6f, 11.7f, 0.8f);
                    break;
                case "statuslabel":
                    p.RoundBox(1f, 5f, 14f, 6f, 2f);
                    p.Text("A", 6.5f, 1.5f, 5.3f, 5.5f, 5.4f,
                        accent);
                    p.Line(7.5f, 8f, 13f, 8f, p.FaintPen);
                    break;
                case "notifyicon":
                    p.Lines(p.InkPen, new PointF(5f, 12f),
                        new PointF(5f, 8f));
                    using (var path = new GraphicsPath())
                    {
                        path.AddArc(4.5f, 3f, 7f, 7f, 180, 180);
                        path.AddLine(11.5f, 6.5f, 12.5f, 11.5f);
                        path.AddLine(12.5f, 11.5f, 3.5f, 11.5f);
                        path.AddLine(3.5f, 11.5f, 4.5f, 6.5f);
                        path.CloseFigure();
                        p.G.FillPath(p.SoftBrush, path);
                        p.G.DrawPath(p.InkPen, path);
                    }
                    p.Dot(8f, 13.2f, 1.2f);
                    p.Dot(8f, 2.6f, 0.9f, p.InkBrush);
                    break;
                case "openfiledialog":
                    Folder(p, open: true);
                    p.Lines(p.AccentPen, new PointF(8f, 12.5f),
                        new PointF(8f, 8.5f));
                    p.Triangle(new PointF(6.4f, 9.8f),
                        new PointF(9.6f, 9.8f),
                        new PointF(8f, 7.6f), p.AccentBrush);
                    break;
                case "folderbrowserdialog":
                    Folder(p, open: false);
                    break;
                case "savefiledialog":
                    p.Box(3f, 2.5f, 10f, 11f);
                    p.Box(5f, 2.5f, 6f, 4.5f);
                    p.G.FillRectangle(p.AccentBrush, 9.2f, 3.4f,
                        1.4f, 2.8f);
                    p.Box(5f, 9f, 6f, 4.5f);
                    p.Line(6.2f, 11.2f, 9.8f, 11.2f, p.FaintPen);
                    break;
                case "colordialog":
                    p.Circle(2f, 2f, 12f);
                    p.Dot(5.6f, 5.6f, 1.5f,
                        new SolidBrush(Color.FromArgb(0xE1, 0x1D,
                            0x48)));
                    p.Dot(10.4f, 5.6f, 1.5f,
                        new SolidBrush(Color.FromArgb(0xF5, 0x9E,
                            0x0B)));
                    p.Dot(5.6f, 10.4f, 1.5f,
                        new SolidBrush(Color.FromArgb(0x16, 0xA3,
                            0x4A)));
                    p.Dot(10.4f, 10.4f, 1.5f,
                        new SolidBrush(Color.FromArgb(0x25, 0x63,
                            0xEB)));
                    break;
                case "fontdialog":
                    p.Text("A", 11f, 0f, 0f, 16f, 12f, accent);
                    p.G.FillRectangle(
                        new SolidBrush(Color.FromArgb(0xE1, 0x1D,
                            0x48)), 3.5f, 13f, 9f, 1.8f);
                    break;
                default:
                    // Unknown id: generated-style tile, never blank.
                    p.RoundBox(1f, 1f, 14f, 14f, 3.5f, soft: true);
                    p.Text("?", 9f, 0f, 1f, 16f, 14f, accent);
                    break;
            }
        }
        return bitmap;
    }

    private static void Folder(Glyph p, bool open)
    {
        var amber = Color.FromArgb(0xF5, 0x9E, 0x0B);
        using var fill = new SolidBrush(Color.FromArgb(
            70, amber.R, amber.G, amber.B));
        using var path = new GraphicsPath();
        path.AddLine(1.5f, 13f, 1.5f, 4.5f);
        path.AddLine(1.5f, 4.5f, 6f, 4.5f);
        path.AddLine(7.5f, 6.2f, 14.5f, 6.2f);
        path.AddLine(14.5f, 6.2f, 14.5f, 13f);
        path.CloseFigure();
        p.G.FillPath(fill, path);
        p.G.DrawPath(p.InkPen, path);
        if (open)
            p.Line(1.5f, 8.2f, 14.5f, 8.2f, p.FaintPen);
    }
}
