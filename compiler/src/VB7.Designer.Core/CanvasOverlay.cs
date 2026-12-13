namespace VB7.Designer;

// ---------------------------------------------------------------------
// Design-canvas overlay policy + geometry (headless, unit-tested).
//
// Selection frames, resize grips and snap guides are designer-owned
// Panels. They must NEVER be parented into a designed control:
// several WinForms controls restrict their children and throw
// ArgumentException on Controls.Add of a Panel — TabControl accepts
// only TabPages (the 2026-12-13 Windows test crash: clicking a
// placed TabControl stopped the IDE), SplitContainer only its two
// splitter panels, ToolStrip/StatusStrip only strip items. Even
// where parenting into the designed container is legal (Frame,
// PictureBox, TabPage), adornments inside it get clipped, laid out
// and z-ordered by user content.
//
// So every adornment lives in the canvas overlay layer: the
// designer-owned form surface panel, positioned in surface pixel
// coordinates, front-most. The frame is four thin edge panels (not
// one solid panel behind the control), so it can sit in front
// without covering the control it selects.
// ---------------------------------------------------------------------

/// <summary>Which child visuals a designed control accepts.</summary>
public enum ChildRestriction
{
    /// <summary>Any child visual may be parented in.</summary>
    None,
    /// <summary>TabControl: TabPage visuals only.</summary>
    TabPagesOnly,
    /// <summary>SplitContainer: its two SplitterPanels only.</summary>
    SplitterPanelsOnly,
    /// <summary>ToolStrip/StatusStrip: strip items only (added via
    /// Items, never Controls).</summary>
    StripItemsOnly,
}

/// <summary>Where a designer overlay element (selection frame,
/// resize grip, snap guide) is parented.</summary>
public enum OverlayHost
{
    /// <summary>The designer-owned form surface panel (overlay
    /// layer), front-most, in surface pixel coordinates.</summary>
    Surface,
}

/// <summary>Pixel rectangle on the design surface.</summary>
public readonly record struct PxRect(int Left, int Top, int Width, int Height)
{
    public int Right => Left + Width;
    public int Bottom => Top + Height;
    public PxRect Inflate(int dx, int dy) =>
        new(Left - dx, Top - dy, Width + 2 * dx, Height + 2 * dy);
}

public static class CanvasOverlay
{
    /// <summary>Child restriction of a designed control type.
    /// Audited against the WinForms controls behind the catalog:
    /// TabControl/SplitContainer/strips throw on foreign children;
    /// DataGridView, MonthCalendar, TreeView, ListView and the
    /// other leaf controls accept child controls but the designer
    /// still never parents overlay elements into them.</summary>
    public static ChildRestriction RestrictionFor(string shortType) =>
        shortType switch
        {
            "TabControl" => ChildRestriction.TabPagesOnly,
            "SplitContainer" => ChildRestriction.SplitterPanelsOnly,
            "ToolStrip" or "StatusStrip" =>
                ChildRestriction.StripItemsOnly,
            _ => ChildRestriction.None,
        };

    /// <summary>May a visual of childShortType be parented directly
    /// into a designed control of parentShortType? False means the
    /// canvas must route the visual elsewhere (e.g. a stray
    /// non-TabPage child of a TabControl renders inside the
    /// selected TabPage) instead of letting WinForms throw.</summary>
    public static bool CanParentVisual(string parentShortType,
        string childShortType) =>
        RestrictionFor(parentShortType) switch
        {
            ChildRestriction.TabPagesOnly => childShortType == "TabPage",
            ChildRestriction.SplitterPanelsOnly =>
                childShortType == "SplitterPanel",
            ChildRestriction.StripItemsOnly =>
                childShortType is "ToolStripButton" or
                    "ToolStripStatusLabel",
            _ => true,
        };

    /// <summary>Overlay elements are parented to the surface for
    /// every control type — never into the designed control, never
    /// into its parent container. (The form's own frame is the one
    /// exception in placement only: it rings the surface itself, so
    /// the canvas hosts it; still designer-owned, still overlay.)</summary>
    public static OverlayHost HostFor(string shortType) =>
        OverlayHost.Surface;

    /// <summary>Layout-owned controls get no selection frame/grips:
    /// their parent (TabControl/SplitContainer) owns their bounds;
    /// the inspector shows the selection instead.</summary>
    public static bool IsLayoutOwned(string shortType) =>
        shortType is "TabPage" or "SplitterPanel";

    /// <summary>The four thin edge panels of a selection frame,
    /// 2px outside the control rect. Edges only, so the frame can
    /// be front-most in the overlay without covering (or eating
    /// clicks meant for) the selected control.</summary>
    public static IReadOnlyList<PxRect> FrameEdges(PxRect rect)
    {
        var outer = rect.Inflate(2, 2);
        return new[]
        {
            new PxRect(outer.Left, outer.Top, outer.Width, 2),          // top
            new PxRect(outer.Left, outer.Bottom - 2, outer.Width, 2),   // bottom
            new PxRect(outer.Left, outer.Top + 2, 2, outer.Height - 4), // left
            new PxRect(outer.Right - 2, outer.Top + 2, 2,
                outer.Height - 4),                                     // right
        };
    }

    /// <summary>Resize-grip centers for a rect, in handle order
    /// nw, n, ne, e, se, s, sw, w.</summary>
    public static IReadOnlyList<(string Handle, int X, int Y)> GripPoints(
        PxRect r) => new[]
    {
        ("nw", r.Left, r.Top),
        ("n", r.Left + r.Width / 2, r.Top),
        ("ne", r.Right, r.Top),
        ("e", r.Right, r.Top + r.Height / 2),
        ("se", r.Right, r.Bottom),
        ("s", r.Left + r.Width / 2, r.Bottom),
        ("sw", r.Left, r.Bottom),
        ("w", r.Left, r.Top + r.Height / 2),
    };

    /// <summary>Snap-guide positions (surface pixels) where the
    /// moving rect's edges/centers align with a sibling rect's.
    /// Vertical guides are X positions, horizontal are Y.</summary>
    public static (IReadOnlyList<int> VerticalX,
        IReadOnlyList<int> HorizontalY) GuidePositions(
        PxRect moving, PxRect sibling)
    {
        var xs = new List<int>();
        var ys = new List<int>();
        foreach (var x in new[]
                 { sibling.Left, sibling.Left + sibling.Width / 2,
                   sibling.Right })
            if (x == moving.Left || x == moving.Left + moving.Width / 2 ||
                x == moving.Right)
                xs.Add(x);
        foreach (var y in new[]
                 { sibling.Top, sibling.Top + sibling.Height / 2,
                   sibling.Bottom })
            if (y == moving.Top || y == moving.Top + moving.Height / 2 ||
                y == moving.Bottom)
                ys.Add(y);
        return (xs, ys);
    }
}
