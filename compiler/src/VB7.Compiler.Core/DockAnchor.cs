namespace VB7.Compiler;

// ---------------------------------------------------------------------
// Dock / Anchors (2026-12-13 Windows feedback: every control should
// have a Dock property — Top/Left/Right/Bottom/Fill/None — and
// Anchors, Delphi/VS style).
//
// VB6 has neither property, so storage is a VB7 extension line in
// the .frm designer section, written only when non-default (a pure
// VB6 file stays byte-identical and untouched controls gain no
// lines):
//
//   VB7Dock    =   1  'Top
//   VB7Anchors =   13 'Top, Left, Right
//
// Values are the WinForms DockStyle / AnchorStyles numbers, so
// codegen is a direct enum assignment. Two legacy spellings are
// read (never written for new controls): ToolStrip/StatusStrip
// and custom .NET controls stored a plain `Dock = n` before this
// feature existed, so DockOf falls back to it and the designer
// keeps writing that name for strips (see ControlCatalog).
//
// Interaction rule (WinForms): Dock != None overrides Anchors —
// the dock layout engine positions the control and Anchor is
// ignored until Dock returns to None. The Object Inspector greys
// the Anchors row while docked; codegen emits both as stored
// (Anchor first, then Dock) so undocking restores the anchors.
// ---------------------------------------------------------------------

/// <summary>Dock edge; values match System.Windows.Forms.DockStyle
/// (and the Dock numbers strips already stored in .frm files).</summary>
public enum VbDock
{
    None = 0,
    Top = 1,
    Bottom = 2,
    Left = 3,
    Right = 4,
    Fill = 5,
}

/// <summary>Anchor sides; values match
/// System.Windows.Forms.AnchorStyles flags.</summary>
[Flags]
public enum VbAnchors
{
    None = 0,
    Top = 1,
    Bottom = 2,
    Left = 4,
    Right = 8,
}

public static class DockAnchor
{
    /// <summary>.frm storage name for Dock (VB7 extension).</summary>
    public const string DockStorageName = "VB7Dock";

    /// <summary>.frm storage name for Anchors (VB7 extension).</summary>
    public const string AnchorsStorageName = "VB7Anchors";

    /// <summary>Legacy storage name strips/custom controls used
    /// before VB7Dock existed; read as a fallback.</summary>
    public const string LegacyDockStorageName = "Dock";

    /// <summary>WinForms/VS default anchor: Top + Left. Stored
    /// only when different, so default controls write no line.</summary>
    public const VbAnchors DefaultAnchors = VbAnchors.Top | VbAnchors.Left;

    /// <summary>Dock choices in inspector order; index = value.</summary>
    public static readonly string[] DockChoices =
        { "None", "Top", "Bottom", "Left", "Right", "Fill" };

    public static string DockName(VbDock dock) =>
        DockChoices[(int)dock];

    /// <summary>Effective Dock of a control: VB7Dock, else the
    /// legacy Dock line, else None. Out-of-range values clamp to
    /// None rather than crashing the designer/codegen.</summary>
    public static VbDock DockOf(FrmControl control)
    {
        var value = control.GetInt(DockStorageName)
                    ?? control.GetInt(LegacyDockStorageName);
        return value is >= 0 and <= 5 ? (VbDock)value.Value : VbDock.None;
    }

    /// <summary>Effective Anchors: VB7Anchors when stored (0 is an
    /// explicit None), else the Top+Left default.</summary>
    public static VbAnchors AnchorsOf(FrmControl control) =>
        control.GetInt(AnchorsStorageName) is { } value
            ? (VbAnchors)(value & 0xF)
            : DefaultAnchors;

    /// <summary>Inspector summary, VS style: "[Top, Left]",
    /// "[None]" when no side is anchored.</summary>
    public static string AnchorsSummary(VbAnchors anchors)
    {
        if (anchors == VbAnchors.None) return "[None]";
        var sides = new List<string>();
        if (anchors.HasFlag(VbAnchors.Top)) sides.Add("Top");
        if (anchors.HasFlag(VbAnchors.Bottom)) sides.Add("Bottom");
        if (anchors.HasFlag(VbAnchors.Left)) sides.Add("Left");
        if (anchors.HasFlag(VbAnchors.Right)) sides.Add("Right");
        return "[" + string.Join(", ", sides) + "]";
    }

    /// <summary>.frm trailing comment for a VB7Anchors line:
    /// "Top, Left, Right" (summary without the brackets).</summary>
    public static string AnchorsComment(VbAnchors anchors) =>
        AnchorsSummary(anchors).Trim('[', ']');

    /// <summary>Parse inspector Anchors text: "[Top, Right]",
    /// "Top, Right", "None", or the numeric flags value.
    /// Throws FormatException with a user-readable message.</summary>
    public static VbAnchors ParseAnchors(string text)
    {
        var body = text.Trim().Trim('[', ']').Trim();
        if (body.Length == 0 ||
            body.Equals("None", StringComparison.OrdinalIgnoreCase))
            return VbAnchors.None;
        if (int.TryParse(body, out var numeric) &&
            numeric is >= 0 and <= 15)
            return (VbAnchors)numeric;
        var result = VbAnchors.None;
        foreach (var part in body.Split(',',
                     StringSplitOptions.RemoveEmptyEntries |
                     StringSplitOptions.TrimEntries))
        {
            result |= part.ToLowerInvariant() switch
            {
                "top" => VbAnchors.Top,
                "bottom" => VbAnchors.Bottom,
                "left" => VbAnchors.Left,
                "right" => VbAnchors.Right,
                _ => throw new FormatException(
                    $"Anchors: '{part}' is not a side " +
                    "(Top, Bottom, Left, Right)"),
            };
        }
        return result;
    }

    /// <summary>C# AnchorStyles expression for codegen, e.g.
    /// "System.Windows.Forms.AnchorStyles.Top | …Right".</summary>
    public static string AnchorStylesExpr(VbAnchors anchors)
    {
        if (anchors == VbAnchors.None)
            return "System.Windows.Forms.AnchorStyles.None";
        var parts = new List<string>();
        if (anchors.HasFlag(VbAnchors.Top)) parts.Add("Top");
        if (anchors.HasFlag(VbAnchors.Bottom)) parts.Add("Bottom");
        if (anchors.HasFlag(VbAnchors.Left)) parts.Add("Left");
        if (anchors.HasFlag(VbAnchors.Right)) parts.Add("Right");
        return string.Join(" | ", parts.Select(
            p => "System.Windows.Forms.AnchorStyles." + p));
    }
}
