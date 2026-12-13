namespace VB7.Designer;

// ---------------------------------------------------------------------
// Design-canvas coordinate math (headless, unit-tested).
//
// The .frm model is twips; the canvas is pixels. 15 twips = 1 px at
// 96 DPI, scaled by the canvas zoom. Mouse coordinates and control
// Bounds live in the same pixel space, so a drag delta converts
// identically regardless of where the control sits (form client area
// or nested inside a Frame) or what the display DPI is — dpiScale is
// only a rendering scale factor, applied consistently to both the
// rendered bounds and the mouse delta.
//
// Extracted from DesignCanvas after the 2026-12-13 Windows test
// ("clicking a control moves it to a strange place") so the drag
// math is verified headlessly at several zooms/DPI scales instead
// of only by eye on Windows.
// ---------------------------------------------------------------------

public static class CanvasGeometry
{
    public const double TwipsPerPixel = 15.0; // at 96 DPI, zoom 1

    public static int TwipsToPx(int twips, double zoom,
        double dpiScale = 1.0) =>
        (int)Math.Round(twips / TwipsPerPixel * zoom * dpiScale);

    public static int PxToTwips(int px, double zoom,
        double dpiScale = 1.0) =>
        (int)Math.Round(px * TwipsPerPixel / (zoom * dpiScale));

    /// <summary>Mouse movement since drag start, in twips. A zero
    /// pixel movement is exactly zero twips at every zoom/DPI —
    /// selecting a control must never move it.</summary>
    public static (int DeltaLeft, int DeltaTop) DragDeltaTwips(
        int startPxX, int startPxY, int nowPxX, int nowPxY,
        double zoom, double dpiScale = 1.0) =>
        (PxToTwips(nowPxX - startPxX, zoom, dpiScale),
         PxToTwips(nowPxY - startPxY, zoom, dpiScale));

    /// <summary>Bounds after dragging by a twip delta from the
    /// drag-start bounds (absolute, not incremental, so grid snap
    /// in the session cannot accumulate rounding drift).</summary>
    public static TwipRect MovedBounds(TwipRect startBounds,
        int deltaLeftTwips, int deltaTopTwips) =>
        startBounds with
        {
            Left = startBounds.Left + deltaLeftTwips,
            Top = startBounds.Top + deltaTopTwips,
        };

    /// <summary>Bounds after dragging a resize handle ("nw","n",
    /// "ne","e","se","s","sw","w") by a twip delta.</summary>
    public static TwipRect ResizedBounds(TwipRect startBounds,
        string handle, int deltaLeftTwips, int deltaTopTwips)
    {
        var (left, top, width, height) = (startBounds.Left,
            startBounds.Top, startBounds.Width, startBounds.Height);
        if (handle.Contains('e')) width += deltaLeftTwips;
        if (handle.Contains('s')) height += deltaTopTwips;
        if (handle.Contains('w'))
        {
            left += deltaLeftTwips;
            width -= deltaLeftTwips;
        }
        if (handle.Contains('n'))
        {
            top += deltaTopTwips;
            height -= deltaTopTwips;
        }
        return new TwipRect(left, top, width, height);
    }

    /// <summary>ResizedBounds with a minimum size enforced in the
    /// drag math itself: dragging past the opposite edge clamps
    /// instead of flipping the rect, and for west/north handles
    /// the opposite (east/south) edge stays fixed while clamping.
    /// (The session also floors the stored size at one grid step;
    /// clamping here keeps Left/Top consistent with that floor.)</summary>
    public static TwipRect ResizedBoundsClamped(TwipRect startBounds,
        string handle, int deltaLeftTwips, int deltaTopTwips,
        int minWidthTwips, int minHeightTwips)
    {
        var b = ResizedBounds(startBounds, handle,
            deltaLeftTwips, deltaTopTwips);
        var (left, top, width, height) =
            (b.Left, b.Top, b.Width, b.Height);
        if (width < minWidthTwips)
        {
            if (handle.Contains('w'))
                left -= minWidthTwips - width;
            width = minWidthTwips;
        }
        if (height < minHeightTwips)
        {
            if (handle.Contains('n'))
                top -= minHeightTwips - height;
            height = minHeightTwips;
        }
        return new TwipRect(left, top, width, height);
    }

    /// <summary>Live size readout shown while resizing, e.g.
    /// "3615 × 1815 twips (241 × 121 px)". Twips first: that is
    /// the unit .frm files and the Object Inspector use.</summary>
    public static string SizeIndicatorText(int widthTwips,
        int heightTwips) =>
        $"{widthTwips} × {heightTwips} twips " +
        $"({Math.Round(widthTwips / TwipsPerPixel)} × " +
        $"{Math.Round(heightTwips / TwipsPerPixel)} px)";

    /// <summary>Palette-drop position: the new control is centered
    /// on the cursor, in the parent container's twip coordinates.
    /// clientPointPx is in form-client pixels; containerOriginPx is
    /// the container's top-left in the same space (0,0 for the
    /// form itself), so nested drops land where the cursor is.</summary>
    public static (int Left, int Top) DropPositionTwips(
        int clientPointPxX, int clientPointPxY,
        int containerOriginPxX, int containerOriginPxY,
        int defaultWidthTwips, int defaultHeightTwips,
        double zoom, double dpiScale = 1.0) =>
        (PxToTwips(clientPointPxX - containerOriginPxX, zoom, dpiScale)
            - defaultWidthTwips / 2,
         PxToTwips(clientPointPxY - containerOriginPxY, zoom, dpiScale)
            - defaultHeightTwips / 2);
}
