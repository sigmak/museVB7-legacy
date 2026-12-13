namespace VB7.Designer;

// ---------------------------------------------------------------------
// Design-canvas mouse routing + gesture state machine (headless).
//
// 2026-12-14 Windows test: fpSpread finally hosted for real in the
// x86 IDE and resized fine, but could not be mouse-dragged to move
// it. Root cause: the canvas attached MouseDown/Move/Up to the
// VbAxHost wrapper, but the real OCX owns a child window that
// covers the whole host, so every mouse message goes to the OCX
// window and the designer's drag never starts. Resize worked only
// because the grips are overlay panels in front of the control.
//
// The same applies to any designed visual with foreign child
// windows (OCX hosts, custom .NET controls with inner windows,
// ComboBox/NumericUpDown/DataGridView parts): in design mode the
// control must be inert and the designer owns the mouse, exactly
// like the VS/Delphi designers. The shell therefore installs an
// Application message filter: messages whose target window is a
// foreign descendant of a designed visual are routed to the
// designer gesture handlers (select / drag-move / resize band /
// double-click handler / context menu) and swallowed, so the
// control never acts at design time. Messages to the designed
// visual itself, to designer surfaces/adornments, or outside the
// canvas pass through untouched — standard controls keep their
// existing handler path, so nothing double-fires.
//
// The decision logic and the gesture state machine live here so
// they are unit-tested headlessly; DesignCanvas only translates
// Win32 messages to/from these types.
// ---------------------------------------------------------------------

/// <summary>Mouse message kinds the designer cares about.</summary>
public enum DesignerMouseMessage
{
    Other,
    LeftDown,
    LeftUp,
    LeftDoubleClick,
    RightDown,
    RightUp,
    Move,
    Wheel,
    ContextMenu,
}

/// <summary>Where a mouse message was aimed, relative to the
/// design canvas.</summary>
public enum DesignerMouseTarget
{
    /// <summary>Not inside this canvas at all.</summary>
    OutsideCanvas,

    /// <summary>Designer-owned surface (form client, header,
    /// tray, surface panel): existing surface handlers apply.</summary>
    CanvasSurface,

    /// <summary>The designed visual's own window: its MouseDown/
    /// Move/Up handlers already fire, pass through.</summary>
    DesignedVisual,

    /// <summary>A foreign child window inside a designed visual —
    /// the real OCX window inside VbAxHost, an inner edit/grid
    /// part of a custom/.NET control. The designed visual's
    /// handlers never see these messages; the designer must
    /// intercept them or the control eats the mouse.</summary>
    ForeignChildWindow,

    /// <summary>Selection frame/grip/guide overlay panel.</summary>
    Adornment,
}

/// <summary>What the shell should do with the message.</summary>
public enum DesignerMouseAction
{
    /// <summary>Let WinForms deliver it normally.</summary>
    PassThrough,

    /// <summary>Feed it to the designer gesture handlers
    /// (down = select/drag/resize-band, move = drag/hover,
    /// up = finish) and swallow the original.</summary>
    DesignerGesture,

    /// <summary>Double-click: create/open the default event
    /// handler; swallow the original.</summary>
    DesignerDoubleClick,

    /// <summary>Right-click: select the control and show its
    /// designer context menu (OCX property pages); swallow.</summary>
    DesignerContextMenu,

    /// <summary>Swallow without acting, so the designed control
    /// stays inert at design time (paired up, wheel).</summary>
    Swallow,
}

public static class CanvasMouseRouting
{
    /// <summary>Routing decision for one mouse message.
    /// <paramref name="gestureActive"/> is whether a drag/resize/
    /// rubber-band gesture is in progress.</summary>
    public static DesignerMouseAction Decide(
        DesignerMouseMessage message, DesignerMouseTarget target,
        bool gestureActive)
    {
        // While a gesture runs, the designer owns the mouse
        // outright — capture semantics, for every control kind.
        // 2026-12-14 Windows retest: OCX drag-move worked but felt
        // cumbersome/odd next to standard controls. The paths
        // differed: a standard control tracked through its own
        // captured window, while an OCX depended on capture
        // sticking to the AxHost wrapper plus per-message foreign-
        // child routing, so adornment/guide panels, the OCX window
        // moving under the mouse, or capture loss could drop or
        // reroute moves mid-drag. Now move/up are routed to the
        // gesture by screen position whatever window they were
        // aimed at (designed visual, foreign OCX child, adornment,
        // surface, even outside the canvas — the mouse may leave
        // the control while dragging), and other buttons are
        // swallowed so nothing else starts mid-gesture. One path
        // for standard, custom, and OCX controls alike.
        if (gestureActive)
            return message switch
            {
                DesignerMouseMessage.Move or
                DesignerMouseMessage.LeftUp =>
                    DesignerMouseAction.DesignerGesture,
                DesignerMouseMessage.Other =>
                    DesignerMouseAction.PassThrough,
                _ => DesignerMouseAction.Swallow,
            };
        // Idle: only foreign child windows need interception:
        // everything else already reaches the right handler (or
        // is not ours).
        if (target != DesignerMouseTarget.ForeignChildWindow)
            return DesignerMouseAction.PassThrough;
        return message switch
        {
            // Down starts select/drag (or the resize band when the
            // point is on the selection edge — the gesture handler
            // decides, same as a visual mouse-down).
            DesignerMouseMessage.LeftDown =>
                DesignerMouseAction.DesignerGesture,
            // Move: drag tracking while a gesture runs, hover
            // (resize cursor over the edge band) otherwise. Either
            // way the OCX must not react to design-time hover.
            DesignerMouseMessage.Move =>
                DesignerMouseAction.DesignerGesture,
            // Up finishes the gesture; without one it is the pair
            // of a swallowed down, still not the control's.
            DesignerMouseMessage.LeftUp => gestureActive
                ? DesignerMouseAction.DesignerGesture
                : DesignerMouseAction.Swallow,
            DesignerMouseMessage.LeftDoubleClick =>
                DesignerMouseAction.DesignerDoubleClick,
            DesignerMouseMessage.RightDown or
            DesignerMouseMessage.ContextMenu =>
                DesignerMouseAction.DesignerContextMenu,
            // Paired right-up and wheel: design surface is inert.
            DesignerMouseMessage.RightUp or
            DesignerMouseMessage.Wheel =>
                DesignerMouseAction.Swallow,
            _ => DesignerMouseAction.PassThrough,
        };
    }
}

/// <summary>Which canvas gesture is in progress.</summary>
public enum CanvasGestureKind
{
    None,
    Move,
    Resize,
    RubberBand,
}

/// <summary>
/// Canvas gesture state machine: idle -> move/resize/rubber-band
/// -> idle (finish or Esc-cancel). One gesture at a time; a second
/// Begin while active is rejected so a stray mouse-down (e.g. the
/// second click of a double-click, or an intercepted OCX message
/// racing the visual's own) can never restart or corrupt the
/// running gesture. Start point/bounds/handle are captured at
/// Begin so drag math is absolute from the gesture start (no snap
/// drift) and Esc can restore the exact pre-gesture layout.
/// </summary>
public sealed class CanvasGestureMachine
{
    public CanvasGestureKind Kind { get; private set; } =
        CanvasGestureKind.None;

    public bool IsActive => Kind != CanvasGestureKind.None;
    public bool IsMoving => Kind == CanvasGestureKind.Move;
    public bool IsResizing => Kind == CanvasGestureKind.Resize;
    public bool IsRubberBand => Kind == CanvasGestureKind.RubberBand;

    /// <summary>Gesture start point, form-client pixels.</summary>
    public (int X, int Y) StartPx { get; private set; }

    /// <summary>Primary control bounds at gesture start, twips.</summary>
    public TwipRect StartBounds { get; private set; }

    /// <summary>Resize handle ("nw".."w") while resizing.</summary>
    public string ResizeHandle { get; private set; } = "";

    public bool BeginMove(int startPxX, int startPxY,
        TwipRect startBounds) =>
        Begin(CanvasGestureKind.Move, startPxX, startPxY,
            startBounds, "");

    public bool BeginResize(string handle, int startPxX,
        int startPxY, TwipRect startBounds) =>
        Begin(CanvasGestureKind.Resize, startPxX, startPxY,
            startBounds, handle);

    public bool BeginRubberBand(int startPxX, int startPxY) =>
        Begin(CanvasGestureKind.RubberBand, startPxX, startPxY,
            default, "");

    private bool Begin(CanvasGestureKind kind, int startPxX,
        int startPxY, TwipRect startBounds, string handle)
    {
        if (IsActive) return false;
        Kind = kind;
        StartPx = (startPxX, startPxY);
        StartBounds = startBounds;
        ResizeHandle = handle;
        return true;
    }

    /// <summary>Update the primary start bounds after selection
    /// settles (mouse-down selects first, then drag math anchors
    /// to the primary selection, which may differ from the
    /// clicked control in a multi-selection).</summary>
    public void AnchorStartBounds(TwipRect startBounds)
    {
        if (IsActive) StartBounds = startBounds;
    }

    /// <summary>End the gesture (mouse-up / lost capture). Returns
    /// the kind that ended, None if already idle.</summary>
    public CanvasGestureKind Finish() => End();

    /// <summary>Esc-cancel: same state transition as Finish; the
    /// caller restores the snapshot bounds. Returns the kind that
    /// was cancelled, None if already idle.</summary>
    public CanvasGestureKind Cancel() => End();

    private CanvasGestureKind End()
    {
        var ended = Kind;
        Kind = CanvasGestureKind.None;
        ResizeHandle = "";
        return ended;
    }
}
