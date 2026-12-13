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

/// <summary>Resize cursor shape for a handle / edge band. The
/// WinForms shell maps these to Cursors.SizeNWSE etc.; keeping the
/// choice in the core makes hover feedback headless-testable.</summary>
public enum ResizeCursorKind
{
    None,
    SizeNWSE,
    SizeNESW,
    SizeWE,
    SizeNS,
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

    // ---- resize handles: visible size + generous hit area --------------
    //
    // 2026-12-13 Windows test: "the point where the cursor changes
    // to the resize icon passes too fleetingly, resizing is hard."
    // The grips were 8x8px with exact-hit testing only, so the
    // resize cursor existed on an 8px island. Modern designers
    // (VS/Delphi) keep handles a constant SCREEN size (zoom does
    // not shrink them), show the resize cursor over a band along
    // the whole selection border, and accept grabs in a larger
    // invisible zone around each handle. All sizes here are device
    // pixels at the given DPI scale (1.0 = 96 DPI); zoom is
    // deliberately NOT an input — the rect passed in is already in
    // surface pixels, and the band stays grabbable at 50% zoom.

    /// <summary>Visible handle square, device px: 9px at 100% DPI,
    /// scaling with DPI so the physical size stays constant.</summary>
    public static int HandleVisualSizePx(double dpiScale = 1.0) =>
        Math.Max(7, (int)Math.Round(9 * dpiScale));

    /// <summary>Invisible square hit zone centered on each handle,
    /// device px: 18px at 100% DPI (twice the visible handle), so
    /// corners/midpoints are easy to grab without pixel hunting.</summary>
    public static int HandleHitSizePx(double dpiScale = 1.0) =>
        Math.Max(12, (int)Math.Round(18 * dpiScale));

    /// <summary>Half-width of the resize band along each selection
    /// edge, device px: the band extends this far inside AND
    /// outside the border (8px total at 100% DPI), and the resize
    /// cursor shows over the whole band, not just the handles.</summary>
    public static int EdgeBandHalfPx(double dpiScale = 1.0) =>
        Math.Max(3, (int)Math.Round(4 * dpiScale));

    /// <summary>Visible handle squares for a rect, in handle order
    /// nw, n, ne, e, se, s, sw, w, centered on the grip points.</summary>
    public static IReadOnlyList<(string Handle, PxRect Rect)>
        GripRects(PxRect rect, double dpiScale = 1.0)
    {
        var size = HandleVisualSizePx(dpiScale);
        return GripPoints(rect)
            .Select(g => (g.Handle, new PxRect(
                g.X - size / 2, g.Y - size / 2, size, size)))
            .ToList();
    }

    /// <summary>Which resize handle a surface-pixel point grabs, or
    /// null. Corner/midpoint hit zones win first (nearest grip when
    /// zones overlap on a small control); otherwise a point in the
    /// band along an edge grabs that edge, and a point in two
    /// bands at once (near a corner, outside the handle zone)
    /// grabs the corner. Points deep inside or far outside the
    /// rect grab nothing, so move/select clicks are unaffected.</summary>
    public static string? HitTestResize(PxRect rect, int x, int y,
        double dpiScale = 1.0)
    {
        var hit = HandleHitSizePx(dpiScale);
        string? best = null;
        var bestDist = int.MaxValue;
        foreach (var (handle, gx, gy) in GripPoints(rect))
        {
            if (Math.Abs(x - gx) * 2 > hit ||
                Math.Abs(y - gy) * 2 > hit)
                continue;
            var dist = (x - gx) * (x - gx) + (y - gy) * (y - gy);
            if (dist < bestDist)
            {
                bestDist = dist;
                best = handle;
            }
        }
        if (best is not null) return best;

        var band = EdgeBandHalfPx(dpiScale);
        var nearLeft = Math.Abs(x - rect.Left) <= band;
        var nearRight = Math.Abs(x - rect.Right) <= band;
        var nearTop = Math.Abs(y - rect.Top) <= band;
        var nearBottom = Math.Abs(y - rect.Bottom) <= band;
        // Along the edge's span (extended by the band at the ends,
        // so the corner squares just outside the rect still count).
        var inXSpan = x >= rect.Left - band && x <= rect.Right + band;
        var inYSpan = y >= rect.Top - band && y <= rect.Bottom + band;
        var vertical = inYSpan
            ? nearLeft ? "w" : nearRight ? "e" : null
            : null;
        var horizontal = inXSpan
            ? nearTop ? "n" : nearBottom ? "s" : null
            : null;
        // "n"+"w" -> "nw", "s"+"e" -> "se", single band -> edge.
        return (horizontal, vertical) switch
        {
            (null, null) => null,
            (var h, null) => h,
            (null, var v) => v,
            (var h, var v) => h + v,
        };
    }

    /// <summary>Cursor shape for a handle ("nw".."w"); None for
    /// null/unknown, so hover code can clear the resize cursor.</summary>
    public static ResizeCursorKind CursorForHandle(string? handle) =>
        handle switch
        {
            "nw" or "se" => ResizeCursorKind.SizeNWSE,
            "ne" or "sw" => ResizeCursorKind.SizeNESW,
            "n" or "s" => ResizeCursorKind.SizeNS,
            "e" or "w" => ResizeCursorKind.SizeWE,
            _ => ResizeCursorKind.None,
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
