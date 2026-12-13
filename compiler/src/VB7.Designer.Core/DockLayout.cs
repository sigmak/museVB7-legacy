using VB7.Compiler;

namespace VB7.Designer;

// ---------------------------------------------------------------------
// Dock / anchor layout math for the design surface (headless,
// unit-tested). All units are twips, the .frm model unit; the
// canvas converts to pixels only for display.
//
// The session keeps stored Left/Top/Width/Height equal to the
// laid-out bounds (like VS serializing docked controls), so the
// canvas renders stored bounds and this math runs when the parent
// resizes, a Dock value changes, or docked siblings are added /
// removed / reordered. At runtime WinForms' own layout engine
// reproduces the same result from the generated Dock/Anchor
// assignments — design surface == runtime.
//
// Dock order: .frm child order is back-to-front and WinForms docks
// back-most first (outermost edge), so children are processed in
// list order: the first docked child takes the outermost strip,
// later ones stack inside it, Fill takes what remains.
// ---------------------------------------------------------------------

public static class DockLayout
{
    /// <summary>One child taking part in a container layout.</summary>
    public readonly record struct Child(VbDock Dock, TwipRect Bounds);

    /// <summary>
    /// Lay out a container's children in a client area of
    /// parentWidth × parentHeight twips. Docked children are
    /// placed against the remaining rect in list order (Top/
    /// Bottom keep their height, Left/Right their width, Fill
    /// takes the remainder); non-docked children keep their
    /// bounds. Sizes clamp at zero when docked strips overfill
    /// the parent (WinForms squeezes later controls the same
    /// way). Returns one rect per input child, same order.
    /// </summary>
    public static IReadOnlyList<TwipRect> LayoutChildren(
        int parentWidth, int parentHeight,
        IReadOnlyList<Child> children)
    {
        var result = new TwipRect[children.Count];
        var remaining = new TwipRect(0, 0,
            Math.Max(0, parentWidth), Math.Max(0, parentHeight));
        for (var i = 0; i < children.Count; i++)
        {
            var (dock, bounds) = children[i];
            switch (dock)
            {
                case VbDock.Top:
                {
                    var height = Math.Clamp(bounds.Height, 0,
                        remaining.Height);
                    result[i] = new TwipRect(remaining.Left,
                        remaining.Top, remaining.Width, height);
                    remaining = remaining with
                    {
                        Top = remaining.Top + height,
                        Height = remaining.Height - height,
                    };
                    break;
                }
                case VbDock.Bottom:
                {
                    var height = Math.Clamp(bounds.Height, 0,
                        remaining.Height);
                    result[i] = new TwipRect(remaining.Left,
                        remaining.Bottom - height,
                        remaining.Width, height);
                    remaining = remaining with
                    {
                        Height = remaining.Height - height,
                    };
                    break;
                }
                case VbDock.Left:
                {
                    var width = Math.Clamp(bounds.Width, 0,
                        remaining.Width);
                    result[i] = new TwipRect(remaining.Left,
                        remaining.Top, width, remaining.Height);
                    remaining = remaining with
                    {
                        Left = remaining.Left + width,
                        Width = remaining.Width - width,
                    };
                    break;
                }
                case VbDock.Right:
                {
                    var width = Math.Clamp(bounds.Width, 0,
                        remaining.Width);
                    result[i] = new TwipRect(
                        remaining.Right - width, remaining.Top,
                        width, remaining.Height);
                    remaining = remaining with
                    {
                        Width = remaining.Width - width,
                    };
                    break;
                }
                case VbDock.Fill:
                    result[i] = remaining;
                    remaining = remaining with { Width = 0, Height = 0 };
                    break;
                default: // None: free position, untouched
                    result[i] = bounds;
                    break;
            }
        }
        return result;
    }

    /// <summary>
    /// Bounds of a non-docked child after its parent's client size
    /// changes from (oldWidth, oldHeight) to (newWidth, newHeight),
    /// WinForms anchor rules: anchored to both opposite sides
    /// stretches; anchored to Right/Bottom only moves with that
    /// edge; anchored to neither side floats (moves by half the
    /// delta, staying centered). Sizes clamp at zero.
    /// </summary>
    public static TwipRect AnchoredBounds(TwipRect bounds,
        VbAnchors anchors,
        int oldParentWidth, int oldParentHeight,
        int newParentWidth, int newParentHeight)
    {
        var dx = newParentWidth - oldParentWidth;
        var dy = newParentHeight - oldParentHeight;
        var (left, top, width, height) =
            (bounds.Left, bounds.Top, bounds.Width, bounds.Height);

        var anchorLeft = anchors.HasFlag(VbAnchors.Left);
        var anchorRight = anchors.HasFlag(VbAnchors.Right);
        if (anchorLeft && anchorRight) width += dx;
        else if (anchorRight) left += dx;
        else if (!anchorLeft) left += dx / 2;

        var anchorTop = anchors.HasFlag(VbAnchors.Top);
        var anchorBottom = anchors.HasFlag(VbAnchors.Bottom);
        if (anchorTop && anchorBottom) height += dy;
        else if (anchorBottom) top += dy;
        else if (!anchorTop) top += dy / 2;

        return new TwipRect(left, top,
            Math.Max(0, width), Math.Max(0, height));
    }

    /// <summary>
    /// Resize handles a control offers for its Dock value, modern
    /// designer behavior: a docked control resizes only by its
    /// free edge (the thickness dimension), Fill not at all, and
    /// an undocked control by every handle. Handle names match
    /// CanvasOverlay ("nw","n","ne","e","se","s","sw","w").
    /// </summary>
    public static IReadOnlyList<string> AllowedResizeHandles(
        VbDock dock) => dock switch
    {
        VbDock.Top => new[] { "s" },
        VbDock.Bottom => new[] { "n" },
        VbDock.Left => new[] { "e" },
        VbDock.Right => new[] { "w" },
        VbDock.Fill => Array.Empty<string>(),
        _ => new[] { "nw", "n", "ne", "e", "se", "s", "sw", "w" },
    };

    /// <summary>True when the control may be drag-moved on the
    /// canvas. Docked controls are positioned by the layout, so
    /// dragging one only selects it (VS re-docks by drag position;
    /// VB7 changes Dock in the inspector instead — documented).</summary>
    public static bool CanDragMove(VbDock dock) => dock == VbDock.None;
}
