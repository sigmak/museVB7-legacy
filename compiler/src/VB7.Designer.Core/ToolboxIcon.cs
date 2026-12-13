namespace VB7.Designer;

// ---------------------------------------------------------------------
// Toolbox icons (2026-12-13 user request: every Toolbox item shows
// its own icon before the text, like VB/Delphi/C# form designers —
// text-only rows were not acceptable).
//
// This is the headless half: which icon each palette item gets.
// Rendering (GDI+ vector glyphs, extracted bitmaps, generated
// initials tiles) is VB7.Designer.UI.ToolboxIconRenderer.
//
// Resolution, never blank:
//  - Built-in controls (Standard/Additional/.NET/Dialogs): a
//    programmatic vector glyph per control, drawn at the exact
//    DPI pixel size (16px at 100%, 24px at 150%, 32px at 200%) —
//    no binary assets (GitHub push is UTF-8 only).
//  - Custom .NET controls: their own ToolboxBitmapAttribute
//    bitmap extracted from the assembly (VB7.Compiler.
//    ToolboxBitmap), else a generated tile.
//  - OCX controls: the .ocx PE icon/bitmap resource, else a
//    generated tile.
//  - Generated tile: initials of the control name on a flat
//    accent shape (rounded square = .NET custom, diamond = OCX,
//    circle = dialog/component), accent color picked
//    deterministically from the name so an item keeps its color
//    across sessions. Every descriptor carries the generated
//    fallback, so a failed extraction still renders an icon.
// ---------------------------------------------------------------------

/// <summary>Where a toolbox icon comes from.</summary>
public enum ToolboxIconKind
{
    /// <summary>Programmatic vector glyph (built-in controls).</summary>
    BuiltIn,
    /// <summary>The control's own bitmap/icon, extracted from its
    /// assembly (ToolboxBitmapAttribute) or .ocx PE resources.</summary>
    Extracted,
    /// <summary>Generated initials tile (no original icon).</summary>
    Generated,
}

/// <summary>Generated-tile shape, by control origin.</summary>
public enum ToolboxIconShape
{
    RoundedSquare,
    Circle,
    Diamond,
}

/// <summary>Resolved toolbox icon for one palette item. Initials /
/// AccentRgb / Shape always describe the generated fallback tile,
/// used directly for Generated and when extraction fails.</summary>
public sealed record ToolboxIconDescriptor(
    ToolboxIconKind Kind,
    string Id,
    string Initials,
    int AccentRgb,
    ToolboxIconShape Shape,
    string? AssemblyPath = null,
    IReadOnlyList<string>? ResourceNames = null,
    string? ImageFile = null,
    string? OcxPath = null);

public static class ToolboxIcons
{
    /// <summary>Logical icon size at 100% DPI.</summary>
    public const int LogicalSize = 16;

    /// <summary>Exact pixel size for a DPI scale (1.0 = 96 DPI):
    /// 16 at 100%, 20 at 125%, 24 at 150%, 32 at 200%. Icons are
    /// rendered at this size, never bitmap-scaled, so they stay
    /// crisp at every scale.</summary>
    public static int PixelSize(double dpiScale) =>
        Math.Clamp((int)Math.Round(LogicalSize * dpiScale), 16, 64);

    // Flat accent palette for generated tiles (RGB).
    private static readonly int[] Accents =
    {
        0x2563EB, 0x0D9488, 0x7C3AED, 0xD97706,
        0xE11D48, 0x16A34A, 0x0284C7, 0x4F46E5,
        0xEA580C, 0x0891B2, 0xC026D3, 0x65A30D,
    };

    /// <summary>Deterministic accent color for a control name
    /// (FNV-1a hash; stable across processes/sessions).</summary>
    public static int AccentFor(string name)
    {
        var hash = 2166136261u;
        foreach (var c in name.ToLowerInvariant())
        {
            hash ^= c;
            hash *= 16777619u;
        }
        return Accents[hash % (uint)Accents.Length];
    }

    /// <summary>Two-letter initials for a generated tile:
    /// "fpSpread" -> "FS", "MSFlexGrid" -> "MS", "Gauge" -> "Ga",
    /// "TreeView" -> "TV".</summary>
    public static string InitialsFor(string name)
    {
        var letters = name.Where(char.IsLetterOrDigit).ToList();
        if (letters.Count == 0) return "?";
        var first = char.ToUpperInvariant(letters[0]);
        for (var i = 1; i < letters.Count; i++)
            if (char.IsUpper(letters[i]))
                return new string(new[]
                    { first, char.ToUpperInvariant(letters[i]) });
        return letters.Count > 1
            ? new string(new[]
                { first, char.ToLowerInvariant(letters[1]) })
            : first.ToString();
    }

    // Built-in glyph ids by .frm type name. Every built-in palette
    // entry must appear here (DesignerCheck enforces it); the
    // renderer draws one vector glyph per id.
    private static readonly IReadOnlyDictionary<string, string>
        BuiltInIds = new Dictionary<string, string>(
            StringComparer.OrdinalIgnoreCase)
        {
            ["VB.Label"] = "label",
            ["VB.TextBox"] = "textbox",
            ["VB.CommandButton"] = "commandbutton",
            ["VB.CheckBox"] = "checkbox",
            ["VB.OptionButton"] = "optionbutton",
            ["VB.ComboBox"] = "combobox",
            ["VB.ListBox"] = "listbox",
            ["VB.Frame"] = "frame",
            ["VB.PictureBox"] = "picturebox",
            ["VB.Timer"] = "timer",
            ["VB.HScrollBar"] = "hscrollbar",
            ["VB.VScrollBar"] = "vscrollbar",
            ["VB.Menu"] = "menu",
            ["MSDataGridLib.DataGrid"] = "datagrid",
            ["VB.Shape"] = "shape",
            ["VB.Line"] = "line",
            ["VB.Image"] = "image",
            ["VB7.TreeView"] = "treeview",
            ["VB7.ListView"] = "listview",
            ["VB7.TabControl"] = "tabcontrol",
            ["VB7.TabPage"] = "tabpage",
            ["VB7.DateTimePicker"] = "datetimepicker",
            ["VB7.NumericUpDown"] = "numericupdown",
            ["VB7.RichTextBox"] = "richtextbox",
            ["VB7.ProgressBar"] = "progressbar",
            ["VB7.TrackBar"] = "trackbar",
            ["VB7.MonthCalendar"] = "monthcalendar",
            ["VB7.SplitContainer"] = "splitcontainer",
            ["VB7.ToolStrip"] = "toolstrip",
            ["VB7.ToolStripButton"] = "toolstripbutton",
            ["VB7.StatusStrip"] = "statusstrip",
            ["VB7.ToolStripStatusLabel"] = "statuslabel",
            ["VB7.NotifyIcon"] = "notifyicon",
            ["VB7.OpenFileDialog"] = "openfiledialog",
            ["VB7.SaveFileDialog"] = "savefiledialog",
            ["VB7.FolderBrowserDialog"] = "folderbrowserdialog",
            ["VB7.ColorDialog"] = "colordialog",
            ["VB7.FontDialog"] = "fontdialog",
        };

    /// <summary>All built-in glyph ids (renderer coverage).</summary>
    public static IReadOnlyCollection<string> BuiltInIconIds =>
        BuiltInIds.Values.Distinct().ToList();

    /// <summary>True when the type name is a built-in control with
    /// a vector glyph.</summary>
    public static bool IsBuiltIn(string typeName) =>
        BuiltInIds.ContainsKey(typeName);

    /// <summary>Resolve the toolbox icon for one palette item.
    /// Always returns a descriptor with a generated fallback —
    /// never null, never blank.</summary>
    public static ToolboxIconDescriptor For(PaletteItem item)
    {
        var initials = InitialsFor(item.DisplayName);
        var accent = AccentFor(item.TypeName);
        if (BuiltInIds.TryGetValue(item.TypeName, out var builtIn))
            return new ToolboxIconDescriptor(
                ToolboxIconKind.BuiltIn, builtIn, initials, accent,
                item.Group == ControlCatalog.DialogsGroup
                    ? ToolboxIconShape.Circle
                    : ToolboxIconShape.RoundedSquare);
        if (item.IsOcx)
        {
            var shape = ToolboxIconShape.Diamond;
            return item.OcxPath is { Length: > 0 } ocxPath
                ? new ToolboxIconDescriptor(
                    ToolboxIconKind.Extracted,
                    "ocx:" + item.TypeName, initials, accent, shape,
                    OcxPath: ocxPath)
                : new ToolboxIconDescriptor(
                    ToolboxIconKind.Generated,
                    "ocx:" + item.TypeName, initials, accent, shape);
        }
        // Custom .NET control (or anything else reference-loaded).
        var hasBitmap = item.ToolboxBitmapResources is
                            { Count: > 0 } ||
                        item.ToolboxBitmapFile is { Length: > 0 };
        return new ToolboxIconDescriptor(
            hasBitmap
                ? ToolboxIconKind.Extracted
                : ToolboxIconKind.Generated,
            "custom:" + item.TypeName, initials, accent,
            ToolboxIconShape.RoundedSquare,
            AssemblyPath: item.AssemblyPath,
            ResourceNames: item.ToolboxBitmapResources,
            ImageFile: item.ToolboxBitmapFile);
    }
}
