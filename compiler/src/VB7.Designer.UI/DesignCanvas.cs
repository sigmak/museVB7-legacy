using VB7.Compiler;
using VB7.Compiler.ActiveX;
using VB7.WinForms;

namespace VB7.Designer;

// ---------------------------------------------------------------------
// Design surface (phase 3B; extracted to VB7.Designer.UI in phase 4
// so the standalone designer and the integrated IDE share it). Renders the form and its controls
// as REAL VB7.WinForms wrapper controls, so the design surface looks
// like the compiled program. All edits go through DesignerSession in
// twips; this class only converts twips<->pixels (15 twips/px at
// 96 DPI, times zoom) and translates mouse gestures into session
// calls (select / drag-move / handle-resize / rubber-band / drop).
//
// Menus and timers have no runtime visual: menus render as a menu bar
// strip under the form title bar, timers as a labeled placeholder.
// OCX controls render as the REAL ActiveX control (VbAxHost) when
// the type-library model is known, the OCX is registered, and its
// bitness matches this process; otherwise a labeled placeholder
// with the reason plus a guidance banner (never a crash).
//
// Mouse + cursor ownership: a real OCX (and any designed visual
// with inner windows) receives mouse messages on its own child
// window, never on the wrapper the canvas wired handlers to —
// fpSpread displayed and resized but could not be drag-moved
// (2026-12-14). Like the VS/Delphi designers, the canvas owns
// the mouse AND the cursor at design time over the whole
// designed-control area (geometric hit test, not HWND ancestry:
// an OCX window parented to the site, a windowless OCX, or one
// answering WM_SETCURSOR with its own cursor must not change
// the move affordance — 2026-12-14 retest, some OCXs showed the
// move cross and dragged, others did neither). An Application
// message filter routes those messages to the gesture handlers
// and swallows the originals, so the control stays inert:
// design-time click/drag selects/moves, handles resize,
// double-click opens the default handler, right-click shows
// the designer menu (OCX verbs/property pages are the only
// entry into the control's internal designer). Internal OCX
// interaction happens only at run time (F5 / made exe).
// Policy: CanvasMouseRouting (Designer.Core).
// ---------------------------------------------------------------------

public sealed class DesignCanvas : Panel, IMessageFilter
{
    private DesignerSession _session;
    private double _zoom = 1.0;
    private Panel _surface = new();
    private Panel _header = new();
    private Panel _menuBar = new();
    private Panel _client = new();
    private Panel _tray = new();
    private readonly Dictionary<FrmControl, Control> _visuals = new();
    private readonly List<Control> _adornments = new();
    // Selection frame = four edge panels in the overlay layer
    // (CanvasOverlay: never parented into a designed control —
    // TabControl throws ArgumentException on a child Panel).
    private readonly Dictionary<FrmControl, List<Panel>> _frames = new();
    private readonly List<(FrmControl Control, string Handle, Panel Grip)>
        _grips = new();
    private readonly List<Panel> _guides = new();

    // Drag state: one gesture at a time (move / resize /
    // rubber-band), start point+bounds captured at Begin.
    // State machine + mouse routing policy: CanvasMouseRouting
    // (Designer.Core, headless-tested).
    private readonly CanvasGestureMachine _gesture = new();
    private Panel? _rubberPanel;
    // Bounds of every selected control at gesture start, so Esc
    // can restore the exact pre-gesture layout (move or resize).
    private readonly Dictionary<FrmControl, TwipRect>
        _gestureStartBounds = new();
    private Control? _gestureSender;     // captured mouse sender
    private string? _hoverHandle;        // resize handle under mouse
    private Label? _sizeIndicator;       // live W×H chip while resizing
    private bool _restoringGesture;      // Esc-restore in progress
    private bool _handlingChange;        // OnSessionChanged guard
    private bool _changePending;         // queued re-raise
    // OleObjectBlob capture failures remembered per control:
    // fpSpread's IPersistStream.Save fails 0x80004005 every
    // time, and retrying it on every snapshot/sync/menu action
    // only spammed the log. Attempted once, logged once.
    private readonly Dictionary<string, string>
        _ocxBlobFailures = new(StringComparer.OrdinalIgnoreCase);
    private ContextMenuStrip? _contextMenu; // shown popup (see
    // DesignerContextMenuLifetime: disposed only on the deferred
    // tick after Closed, never inside Closed itself)
    // Deferred OCX property-change notifications (dispid per
    // control), coalesced onto one BeginInvoke round.
    private readonly HashSet<(FrmControl Control, int DispId)>
        _pendingOcxNotify = new();
    private bool _ocxNotifyScheduled;
    // OLE palette drag in progress: mouse messages belong to
    // the drag-drop machinery, not the gesture filter.
    private bool _paletteDragActive;

    /// <summary>Display DPI scale (1.0 = 96 DPI). Handle/band sizes
    /// are constant physical size: they scale with DPI, not zoom.</summary>
    private double DpiScale => Math.Max(0.5, DeviceDpi / 96.0);

    /// <summary>Double-click on a control: create/open its default
    /// event handler (MainForm shows the code).</summary>
    public event Action<FrmControl, string>? HandlerRequested;

    /// <summary>Context-menu "Properties": the shell focuses the
    /// Object Inspector for this control.</summary>
    public event Action<FrmControl>? PropertiesRequested;

    /// <summary>OCX hosting attempt results (hosted real control /
    /// placeholder + specific reason / activation failure). The IDE
    /// shell routes this to the Output log; deduped per control so
    /// canvas rebuilds don't spam it. Subscribing replays the
    /// current entries (the first Rebuild runs in the constructor,
    /// before the shell can subscribe).</summary>
    public event Action<string>? DiagnosticLog
    {
        add
        {
            _diagnosticLog += value;
            if (value is not null)
                foreach (var line in _ocxLogged.Values)
                    value(line);
        }
        remove => _diagnosticLog -= value;
    }

    private Action<string>? _diagnosticLog;

    private readonly Dictionary<string, string> _ocxLogged = new();
    private readonly Dictionary<FrmControl, string> _ocxReasons =
        new();

    private void LogOcxOnce(string controlName, string line)
    {
        if (_ocxLogged.TryGetValue(controlName, out var previous) &&
            previous == line)
            return;
        _ocxLogged[controlName] = line;
        _diagnosticLog?.Invoke(line);
    }

    /// <summary>Non-deduped diagnostic (property-page sync
    /// results: every edit session reports its own outcome).</summary>
    private void LogOcx(string line) =>
        _diagnosticLog?.Invoke(line);

    /// <summary>Live-value getter for snapshot/sync: Font as
    /// StdFont values, Picture as image bytes, everything else
    /// via IDispatch get.</summary>
    private static object? ReadLiveOcxValue(VbAxHost host,
        AxProperty property)
    {
        if (property.Type.IsFont)
            return host.GetOcxFont(property.Name,
                    property.DispId) is { } font
                ? new AxFontValue(font.Name, font.Size,
                    font.Bold, font.Italic,
                    font.Underline, font.Strikethrough,
                    font.Weight, font.Charset)
                : null;
        if (property.Type.IsPicture)
            return host.GetOcxPictureBytes(
                property.Name, property.DispId);
        return host.GetOcxProperty(property.Name,
            property.DispId);
    }

    /// <summary>Persisted-state capture for snapshot/sync:
    /// IPersistStream blob, else IPersistPropertyBag as a VB7
    /// bag blob. May throw — callers isolate (non-fatal).</summary>
    private byte[]? CaptureLiveOcxBlob(FrmControl control,
        VbAxHost host)
    {
        // Remembered failure: no COM retry on every menu action.
        if (_ocxBlobFailures.TryGetValue(control.Name,
                out var cached))
            throw new InvalidOperationException(cached);
        try
        {
            try
            {
                if (host.SaveOcxBlob() is { Length: > 0 } blob)
                    return blob;
            }
            catch (Exception ex)
                when (ex is not OutOfMemoryException)
            {
                // Stream persistence refused (fpSpread
                // 0x80004005): fall back to the property bag
                // instead of giving up on persisted state.
                if (host.TrySaveOcxPropertyBag() is not { } bagEntries)
                    throw;
                return BagBytes(control, bagEntries);
            }
            if (host.TrySaveOcxPropertyBag() is { } entries)
                return BagBytes(control, entries);
            return null;
        }
        catch (Exception ex)
            when (ex is not OutOfMemoryException)
        {
            _ocxBlobFailures[control.Name] =
                ex.Message.Split('\n')[0];
            throw;
        }
    }

    private byte[] BagBytes(FrmControl control,
        IReadOnlyList<(string Name, object? Value)> entries)
    {
        var diagnostics = new List<string>();
        var bag = OcxPropertySync
            .BagBytesFromEntries(entries, diagnostics);
        foreach (var line in diagnostics)
            LogOcxOnce(control.Name + "\nbag" + line,
                $"ActiveX: {control.Name}." + line);
        return bag;
    }

    /// <summary>Snapshot the live OCX BEFORE its property pages /
    /// a verb opens, so the post-dialog sync persists only what
    /// the dialog actually changed. Isolated: a snapshot
    /// failure logs and returns null (sync then falls back to
    /// model comparison) — it never blocks the dialog.</summary>
    private OcxPropertySnapshot? CaptureOcxSnapshot(
        FrmControl control, VbAxHost host)
    {
        try
        {
            return _session.CaptureOcxSnapshot(control,
                property => ReadLiveOcxValue(host, property),
                () => CaptureLiveOcxBlob(control, host));
        }
        catch (Exception ex)
            when (ex is not OutOfMemoryException)
        {
            LogOcx(
                $"ActiveX: {control.Name} pre-dialog snapshot " +
                $"failed: {ex.Message.Split('\n')[0]}");
            return null;
        }
    }

    /// <summary>Read the live OCX back into the designer model
    /// after its property pages / a verb closed: sync-eligible
    /// type-library properties via IDispatch plus the persisted
    /// state, diffed against the pre-dialog
    /// <paramref name="snapshot"/> so only dialog edits reach
    /// .frm/.frx (one undo step, document dirty; the Changed
    /// notification rebuilds canvas + inspector). ANY sync
    /// failure is isolated here: the control stays hosted, the
    /// designer continues, the error goes to Output only —
    /// never a placeholder swap (fpSpread font-dialog
    /// regression, 2026-12-14).</summary>
    private void SyncOcxFromLive(FrmControl control, VbAxHost host,
        OcxPropertySnapshot? snapshot)
    {
        try
        {
            var result = _session.SyncOcxProperties(control,
                property => ReadLiveOcxValue(host, property),
                () => CaptureLiveOcxBlob(control, host),
                snapshot);
            foreach (var line in result.Diagnostics)
                if (line.Contains("OleObjectBlob"))
                    LogOcxOnce(control.Name + "\nblob",
                        "ActiveX: " + line);
                else
                    LogOcx("ActiveX: " + line);
            if (result.AnyChange)
                LogOcx(
                    $"ActiveX: {control.Name} property-page " +
                    $"edits synced to .frm/.frx: " +
                    string.Join(", ", result.Changed) +
                    " (document dirty; undo available)");
        }
        catch (Exception ex)
            when (ex is not OutOfMemoryException)
        {
            LogOcx(
                $"ActiveX: {control.Name} read-back sync " +
                $"failed: {ex.Message.Split('\n')[0]}");
        }
    }

    public DesignCanvas(DesignerSession session)
    {
        _session = session;
        AutoScroll = true;
        BackColor = Theme.Background;
        AllowDrop = true;
        TabStop = true; // keyboard focus for Esc-cancel during drags
        MouseMove += OnMouseMove;
        MouseUp += OnMouseUp;
        _session.Changed += OnSessionChanged;
        DragEnter += (_, e) =>
        {
            _paletteDragActive =
                e.Data?.GetDataPresent(typeof(PaletteItem)) == true;
            e.Effect = _paletteDragActive
                ? DragDropEffects.Copy : DragDropEffects.None;
        };
        DragOver += (_, e) =>
        {
            _paletteDragActive =
                e.Data?.GetDataPresent(typeof(PaletteItem)) == true;
            e.Effect = _paletteDragActive
                ? DragDropEffects.Copy : DragDropEffects.None;
        };
        DragLeave += (_, _) => _paletteDragActive = false;
        DragDrop += (_, e) =>
        {
            _paletteDragActive = false;
            OnPaletteDrop(null, e);
        };
        // Intercept mouse messages aimed at foreign child windows
        // of designed visuals (the real OCX window inside
        // VbAxHost, inner parts of custom/.NET controls): they
        // never reach the visual's MouseDown/Move/Up handlers, so
        // without this the control eats select/drag/double-click.
        Application.AddMessageFilter(this);
        Rebuild();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            Application.RemoveMessageFilter(this);
            _contextMenu?.Dispose();
            _contextMenu = null;
        }
        base.Dispose(disposing);
    }

    // ---- designer mouse + cursor ownership ---------------------------
    //
    // Routing policy (which messages, swallow or pass, which
    // cursor) is CanvasMouseRouting in Designer.Core; this is
    // only the Win32 translation. The owner of a mouse point is
    // decided GEOMETRICALLY (innermost/front-most shown visual
    // containing the point), not by HWND ancestry: an OCX whose
    // in-place window is parented to the site/client instead of
    // the AxHost wrapper, a windowless OCX, or one covering only
    // part of its host bounds routes exactly like a standard
    // control. Ancestry is only a fallback for child windows
    // extending outside the visual's bounds. WM_SETCURSOR is
    // intercepted too — answering it is cursor ownership;
    // setting Cursor.Current on mouse-move alone lets the OCX
    // restore its own cursor right after (the per-OCX move-cross
    // difference, 2026-12-14). Adornments (grips/frame) and
    // designer surfaces outside any designed control keep their
    // existing handler path; popups/dialogs (different root
    // window, or a WinForms control outside this canvas) are
    // never stolen.

    private const int WmSetCursor = 0x0020;
    private const int WmMouseMove = 0x0200;
    private const int WmLButtonDown = 0x0201;
    private const int WmLButtonUp = 0x0202;
    private const int WmLButtonDblClk = 0x0203;
    private const int WmRButtonDown = 0x0204;
    private const int WmRButtonUp = 0x0205;
    private const int WmMouseWheel = 0x020A;
    private const int WmContextMenu = 0x007B;
    private const int MkLButton = 0x0001;
    private const int GaRoot = 2;

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern bool IsChild(IntPtr parent, IntPtr child);

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern IntPtr GetAncestor(IntPtr hwnd, int flags);

    bool IMessageFilter.PreFilterMessage(ref Message m)
    {
        var kind = m.Msg switch
        {
            WmSetCursor => DesignerMouseMessage.SetCursor,
            WmMouseMove => DesignerMouseMessage.Move,
            WmLButtonDown => DesignerMouseMessage.LeftDown,
            WmLButtonUp => DesignerMouseMessage.LeftUp,
            WmLButtonDblClk => DesignerMouseMessage.LeftDoubleClick,
            WmRButtonDown => DesignerMouseMessage.RightDown,
            WmRButtonUp => DesignerMouseMessage.RightUp,
            WmMouseWheel => DesignerMouseMessage.Wheel,
            WmContextMenu => DesignerMouseMessage.ContextMenu,
            _ => DesignerMouseMessage.Other,
        };
        if (kind == DesignerMouseMessage.Other) return false;
        // Palette drag-drop owns the mouse until the drop.
        if (_paletteDragActive && !_gesture.IsActive)
            return false;
        if (_gesture.IsActive)
        {
            // Gesture running: the designer owns the mouse for
            // every control kind (CanvasMouseRouting). Move/up
            // are fed to the gesture by SCREEN position whatever
            // window they were aimed at — designed visual, foreign
            // OCX child, adornment/guide panel, surface, outside
            // the canvas — so OCX drag tracking is identical to a
            // standard control's and never depends on capture
            // sticking to the AxHost wrapper. The cursor stays
            // locked to the gesture. Other buttons are swallowed:
            // nothing else starts mid-gesture.
            var gestureAction = CanvasMouseRouting.Decide(kind,
                DesignerMouseTarget.OutsideCanvas,
                gestureActive: true);
            if (gestureAction == DesignerMouseAction.PassThrough)
                return false;
            if (gestureAction == DesignerMouseAction.DesignerCursor)
                Cursor.Current = MapCursor(
                    CanvasMouseRouting.GestureCursor(
                        _gesture.Kind, _gesture.ResizeHandle));
            else if (gestureAction ==
                     DesignerMouseAction.DesignerGesture)
            {
                if (kind == DesignerMouseMessage.Move)
                {
                    var buttons =
                        (m.WParam.ToInt64() & MkLButton) != 0
                            ? MouseButtons.Left
                            : MouseButtons.None;
                    HandleGestureMove(
                        _client.PointToClient(MousePosition),
                        buttons);
                }
                else // LeftUp
                    FinishGesture();
            }
            return true; // swallowed either way
        }
        // Non-client cursor queries (scrollbars, borders) are
        // not the designer's, even where a scrolled visual's
        // rect extends underneath them.
        if (kind == DesignerMouseMessage.SetCursor &&
            (m.LParam.ToInt64() & 0xFFFF) != 1) // HTCLIENT
            return false;
        // Adornment windows (grips/frame edges) are front-most
        // designer UI: their own handlers run, but the cursor
        // over them is still designer-decided (resize shape).
        if (FindAdornment(m.HWnd) is { } adornment)
        {
            if (kind == DesignerMouseMessage.SetCursor)
            {
                var adornPoint =
                    adornment.PointToClient(MousePosition);
                UpdateHover(adornment, new MouseEventArgs(
                    MouseButtons.None, 0,
                    adornPoint.X, adornPoint.Y, 0));
                Cursor.Current = adornment.Cursor;
                return true;
            }
            return false;
        }
        if (FindMouseOwner(m.HWnd, MousePosition) is not { } owner)
            return false; // not ours: normal delivery
        var (control, visual, target) = owner;
        var action = CanvasMouseRouting.Decide(kind, target,
            gestureActive: false);
        switch (action)
        {
            case DesignerMouseAction.PassThrough:
                return false;
            case DesignerMouseAction.Swallow:
                return true;
            case DesignerMouseAction.DesignerCursor:
                ApplyDesignerCursor(control, visual, MousePosition);
                return true;
            case DesignerMouseAction.DesignerDoubleClick:
                RequestDefaultHandler(control);
                return true;
            case DesignerMouseAction.DesignerContextMenu:
                // Right-down selects + shows the menu; the paired
                // WM_CONTEXTMENU is swallowed (already shown).
                if (kind == DesignerMouseMessage.RightDown)
                    ShowDesignerContextMenu(control, visual);
                return true;
            default: // DesignerGesture
                var point = visual.PointToClient(MousePosition);
                switch (kind)
                {
                    case DesignerMouseMessage.LeftDown:
                        // Unselected or selected, one gesture:
                        // OnControlMouseDown begins the move
                        // before selecting, so click-select and
                        // drag-move are the same motion (VS).
                        OnControlMouseDown(control,
                            new MouseEventArgs(MouseButtons.Left, 1,
                                point.X, point.Y, 0), visual);
                        break;
                    case DesignerMouseMessage.Move:
                        var buttons =
                            (m.WParam.ToInt64() & MkLButton) != 0
                                ? MouseButtons.Left
                                : MouseButtons.None;
                        OnMouseMove(visual,
                            new MouseEventArgs(buttons, 0,
                                point.X, point.Y, 0));
                        ApplyDesignerCursor(control, visual,
                            MousePosition);
                        break;
                    case DesignerMouseMessage.LeftUp:
                        OnMouseUp(visual,
                            new MouseEventArgs(MouseButtons.Left, 1,
                                point.X, point.Y, 0));
                        break;
                }
                return true;
        }
    }

    /// <summary>Cursor classification of a designed control.</summary>
    private DesignerControlKind KindOf(FrmControl control) =>
        control.IsForm ? DesignerControlKind.Form
        : control.IsMenu ? DesignerControlKind.Menu
        : CanvasOverlay.IsLayoutOwned(control.ShortType)
            ? DesignerControlKind.LayoutOwned
        : IsTray(control) ? DesignerControlKind.NonVisual
        : CustomControlType.IsExternalOcxType(control.TypeName)
            ? DesignerControlKind.Ocx
        : CustomControlType.IsCustom(control.TypeName)
            ? DesignerControlKind.Custom
            : DesignerControlKind.Standard;

    private static Cursor MapCursor(DesignerCursorKind kind) =>
        kind switch
        {
            DesignerCursorKind.Move => Cursors.SizeAll,
            DesignerCursorKind.ResizeNWSE => Cursors.SizeNWSE,
            DesignerCursorKind.ResizeNESW => Cursors.SizeNESW,
            DesignerCursorKind.ResizeWE => Cursors.SizeWE,
            DesignerCursorKind.ResizeNS => Cursors.SizeNS,
            _ => Cursors.Default,
        };

    /// <summary>Apply the designer cursor for a mouse point over
    /// a designed control: resize shape on the primary
    /// selection's handle band, move cross over every movable
    /// interior (selected or not, every kind/window shape),
    /// default over locked/docked/layout-owned/menu/form.
    /// Sets both the current cursor and the visual's, so no
    /// later WM_SETCURSOR answer from the control can undo it
    /// (those are intercepted and re-decided here anyway).</summary>
    private void ApplyDesignerCursor(FrmControl control,
        Control visual, Point screenPoint)
    {
        var point = visual.PointToClient(screenPoint);
        var handle = ResizeHitAt(visual, new MouseEventArgs(
            MouseButtons.None, 0, point.X, point.Y, 0), out _);
        if (handle != _hoverHandle)
        {
            _hoverHandle = handle;
            InvalidateGrips();
        }
        var movable = !_session.IsLocked(control) &&
            DockLayout.CanDragMove(DesignerSession.DockOf(control));
        var cursor = MapCursor(CanvasMouseRouting.HoverCursor(
            KindOf(control),
            visual is VbAxHost
                ? DesignerWindowShape.ForeignChild
                : DesignerWindowShape.OwnWindow,
            _session.IsSelected(control), movable, handle));
        visual.Cursor = cursor;
        Cursor.Current = cursor;
    }

    /// <summary>The adornment control owning this window
    /// (grip/frame edge/guide/size chip), or null.</summary>
    private Control? FindAdornment(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) return null;
        foreach (var adornment in _adornments)
            if (adornment.IsHandleCreated &&
                (adornment.Handle == hwnd ||
                 IsChild(adornment.Handle, hwnd)))
                return adornment;
        if (_sizeIndicator is { IsHandleCreated: true } chip &&
            chip.Handle == hwnd)
            return chip;
        return null;
    }

    /// <summary>Owner of a mouse message: the designed control
    /// whose AREA contains the point (geometric, innermost /
    /// front-most), falling back to HWND ancestry for foreign
    /// child windows extending outside the visual's bounds.
    /// Null when the message is not the designer's: outside
    /// every designed control, aimed at a popup/dialog (other
    /// root window), or at WinForms UI outside this canvas
    /// (inspector/toolbox/menu strip) that happens to overlap
    /// the point. A native window (no WinForms control) in the
    /// same root over a designed control IS the designer's —
    /// that is exactly the OCX window parented to the site
    /// instead of the host wrapper.</summary>
    private (FrmControl Control, Control Visual,
        DesignerMouseTarget Target)? FindMouseOwner(
        IntPtr hwnd, Point screenPoint)
    {
        if (hwnd == IntPtr.Zero || !IsHandleCreated) return null;
        var geometric = FindGeometricOwner(screenPoint);
        var ancestry = FindForeignChildOwner(hwnd);
        if (geometric is { } hit)
        {
            // Only the visible client area is designer-owned:
            // a scrolled visual extending under the canvas
            // scrollbars must not steal their mouse/wheel.
            var clientScreen = new Rectangle(
                PointToScreen(Point.Empty), ClientSize);
            if (!clientScreen.Contains(screenPoint) &&
                ancestry is null)
                return null;
            var ours = hwnd == Handle || IsChild(Handle, hwnd) ||
                ancestry is not null ||
                (GetAncestor(hwnd, GaRoot) ==
                     GetAncestor(Handle, GaRoot) &&
                 Control.FromHandle(hwnd) is null);
            if (!ours) return null;
            return (hit.Control, hit.Visual,
                ancestry is not null &&
                ReferenceEquals(ancestry.Value.Control, hit.Control)
                    ? DesignerMouseTarget.ForeignChildWindow
                    : DesignerMouseTarget.DesignedControlArea);
        }
        return ancestry is { } foreign
            ? (foreign.Control, foreign.Visual,
               DesignerMouseTarget.ForeignChildWindow)
            : null;
    }

    /// <summary>Innermost/front-most shown visual whose screen
    /// rect contains the point (CanvasMouseRouting.
    /// ChooseHitCandidate), or null.</summary>
    private (FrmControl Control, Control Visual)?
        FindGeometricOwner(Point screenPoint)
    {
        var hits = new List<(FrmControl, Control)>();
        var candidates = new List<DesignerHitCandidate>();
        foreach (var (control, visual) in _visuals)
        {
            if (!visual.IsHandleCreated || !IsShown(visual))
                continue;
            var rect = new Rectangle(
                visual.PointToScreen(Point.Empty), visual.Size);
            if (rect.Width <= 0 || rect.Height <= 0 ||
                !rect.Contains(screenPoint))
                continue;
            var depth = 0;
            for (var parent = control.Parent;
                 parent is not null; parent = parent.Parent)
                depth++;
            var zOrder = visual.Parent?.Controls
                .GetChildIndex(visual) ?? 0;
            hits.Add((control, visual));
            candidates.Add(new DesignerHitCandidate(depth,
                (long)rect.Width * rect.Height, zOrder));
        }
        var winner = CanvasMouseRouting.ChooseHitCandidate(
            candidates);
        return winner >= 0 ? hits[winner] : null;
    }

    /// <summary>The designed control owning the foreign child
    /// window <paramref name="hwnd"/> (innermost visual
    /// containing it), or null. A message aimed at a designed
    /// visual itself is not foreign — geometric ownership
    /// decides that case, so an ancestor visual under a nested
    /// OCX point does not steal it.</summary>
    private (FrmControl Control, Control Visual)?
        FindForeignChildOwner(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) return null;
        (FrmControl, Control)? best = null;
        var bestArea = long.MaxValue;
        foreach (var (control, visual) in _visuals)
        {
            if (!visual.IsHandleCreated) continue;
            if (visual.Handle == hwnd) continue;
            if (!IsChild(visual.Handle, hwnd)) continue;
            // Innermost owner wins (OCX inside a Frame: the OCX,
            // not the frame). Area is a reliable depth proxy here:
            // a nested visual is smaller than its container.
            var area = (long)visual.Width * visual.Height;
            if (area < bestArea)
            {
                bestArea = area;
                best = (control, visual);
            }
        }
        return best;
    }

    /// <summary>Right-click on a designed control (possibly via
    /// its foreign child window — the message filter routes it
    /// here, so it works over a real AxHost): select it (keeping
    /// an existing multi-selection it belongs to) and show the
    /// designer popup menu. Menu shape per control kind is
    /// DesignerContextMenu.Build (Designer.Core, tested); OCX
    /// entries open the control's property pages / execute its
    /// verbs. The control's own menu never shows at design
    /// time.</summary>
    private void ShowDesignerContextMenu(FrmControl control,
        Control? visual)
    {
        if (!_session.IsSelected(control))
            _session.Select(control);
        Focus();
        var kind = control.IsForm
            ? DesignerMenuTargetKind.Form
            : control.IsMenu
                ? DesignerMenuTargetKind.Menu
                : CustomControlType.IsCustom(control.TypeName)
                    ? DesignerMenuTargetKind.Custom
                    : CustomControlType.IsExternalOcxType(
                          control.TypeName)
                        ? DesignerMenuTargetKind.Ocx
                        : DesignerMenuTargetKind.Standard;
        var host = visual as VbAxHost;
        var hasPages = false;
        IReadOnlyList<OcxVerbInfo> verbs = Array.Empty<OcxVerbInfo>();
        if (host is not null && _session.Selection.Count <= 1)
        {
            try
            {
                hasPages = host.HasOcxPropertyPages;
                verbs = host.GetOcxVerbs()
                    .Select(v => new OcxVerbInfo(v.VerbId, v.Name,
                        v.Enabled, v.Checked)).ToList();
            }
            catch (Exception ex) when (
                ex is InvalidOperationException or
                System.Runtime.InteropServices.COMException)
            {
                // Broken OCX: menu without its entries, designer up.
                LogOcxOnce(control.Name + "\nverbs",
                    $"ActiveX: {control.Name} verb enumeration " +
                    $"failed: {ex.Message}");
            }
        }
        var canPaste = false;
        try
        {
            canPaste = Clipboard.ContainsText() &&
                DesignerSession.IsClipboardText(Clipboard.GetText());
        }
        catch (System.Runtime.InteropServices.ExternalException)
        {
            // Clipboard busy: Paste just stays disabled.
        }
        var model = DesignerContextMenu.Build(kind,
            _session.Selection.Count, canPaste,
            locked: _session.Selection.Any(c => _session.IsLocked(c)),
            hasPages, verbs);
        // Lifetime: WinForms raises Closed BEFORE dispatching the
        // clicked item's Click, so disposing the strip in Closed
        // (the old code) made every pick throw
        // ObjectDisposedException on the fpSpread popup
        // (2026-12-14). DesignerContextMenuLifetime defers
        // disposal to a posted tick that runs after the click.
        _contextMenu?.Close();
        _contextMenu?.Dispose();
        var menu = new ContextMenuStrip { Font = Theme.Ui };
        _contextMenu = menu;
        var lifetime = new DesignerContextMenuLifetime();
        foreach (var entry in model)
        {
            if (entry.Command == DesignerMenuCommand.Separator)
            {
                menu.Items.Add(new ToolStripSeparator());
                continue;
            }
            var item = new ToolStripMenuItem(entry.Text)
            {
                Enabled = entry.Enabled,
                Checked = entry.Checked,
                ShortcutKeyDisplayString = entry.Command switch
                {
                    DesignerMenuCommand.Cut => "Ctrl+X",
                    DesignerMenuCommand.Copy => "Ctrl+C",
                    DesignerMenuCommand.Paste => "Ctrl+V",
                    DesignerMenuCommand.Delete => "Del",
                    _ => "",
                },
            };
            var captured = entry;
            item.Click += (_, _) =>
            {
                if (lifetime.ItemClicked())
                    ExecuteMenuCommand(captured, control, host);
            };
            menu.Items.Add(item);
        }
        menu.Closed += (_, _) =>
        {
            if (!lifetime.Closed()) return;
            void DisposeDeferred()
            {
                if (!lifetime.DeferredDispose()) return;
                if (_contextMenu == menu) _contextMenu = null;
                menu.Dispose();
            }
            // Posted, not synchronous: runs after the item Click
            // dispatch that follows Closed. If the canvas is
            // already gone there is no click left to protect.
            if (IsHandleCreated && !IsDisposed)
                BeginInvoke(DisposeDeferred);
            else
                DisposeDeferred();
        };
        menu.Show(MousePosition);
    }

    private void ExecuteMenuCommand(DesignerMenuItem entry,
        FrmControl control, VbAxHost? host)
    {
        // Single routing table (Designer.Core, headless-tested):
        // every enabled item executes exactly its own action;
        // OCX verbs carry their verb id to DoVerb.
        DesignerMenuDispatch.Dispatch(entry,
            new DesignerMenuActions(
                Cut: () =>
                {
                    if (_session.CutSelectionToText() is { } cut)
                        Clipboard.SetText(cut);
                },
                Copy: () =>
                {
                    if (_session.CopySelectionToText() is { } copy)
                        Clipboard.SetText(copy);
                },
                Paste: () =>
                {
                    try
                    {
                        _session.PasteFromText(
                            Clipboard.GetText());
                    }
                    catch (System.Runtime.InteropServices
                               .ExternalException)
                    {
                        // Clipboard busy: nothing pasted.
                    }
                },
                Delete: () => _session.DeleteSelection(),
                BringToFront: () =>
                {
                    if (_session.PrimarySelection is { } front)
                        _session.BringToFront(front);
                },
                SendToBack: () =>
                {
                    if (_session.PrimarySelection is { } back)
                        _session.SendToBack(back);
                },
                Lock: () => _session.ToggleLockSelection(),
                Properties: () =>
                    PropertiesRequested?.Invoke(control),
                OcxPropertyPages: () =>
                    RunOcxDialog(control, host, () =>
                        host!.ShowPropertyPages(this,
                            control.Name + " Properties")),
                OcxVerb: verbId =>
                    RunOcxDialog(control, host, () =>
                    {
                        host!.ExecuteOcxVerb(verbId, this);
                        return true;
                    }, verbId)));
    }

    /// <summary>Run an OCX property-pages/verb dialog with the
    /// pre-dialog snapshot + post-dialog read-back sync. The
    /// snapshot is taken only when a dialog will actually run,
    /// sync runs only when it did, and any failure is isolated
    /// to the Output log (control stays hosted).</summary>
    private void RunOcxDialog(FrmControl control,
        VbAxHost? host, Func<bool> show, int? verbId = null)
    {
        if (host is null) return;
        try
        {
            // Freeze events for snapshot + dialog + sync: edits
            // inside the dialog are persisted by the snapshot
            // sync, and notify dispatch must not rebuild the
            // canvas under the modal dialog. The host also
            // freezes inside ShowPropertyPages/ExecuteOcxVerb;
            // the freeze is ref-counted, so nesting pairs.
            using var frozen = host.FreezeOcxEventScope();
            var snapshot = CaptureOcxSnapshot(control, host);
            if (show())
                SyncOcxFromLive(control, host, snapshot);
        }
        catch (Exception ex)
            when (ex is not OutOfMemoryException)
        {
            LogOcxOnce(
                control.Name + "\n" +
                (verbId is { } id ? "verb" + id : "pages"),
                $"ActiveX: {control.Name} " +
                (verbId is { } v
                    ? $"verb {v} failed: "
                    : "property pages failed: ") +
                ex.Message.Split('\n')[0]);
        }
    }

    /// <summary>Live OCX property-change notification
    /// (IPropertyNotifySink.OnChanged / IAdviseSink data
    /// change). Queued and coalesced: the callback can arrive
    /// from inside a property get or activation, where reading
    /// back or rebuilding would recurse/destroy the host.
    /// Isolated: a notification failure logs, never crashes
    /// the designer or unwinds into the OCX.</summary>
    private void OnOcxPropertyChanged(FrmControl control,
        VbAxHost host, int dispid)
    {
        try
        {
            // Only the current visual for this control counts:
            // a host replaced by a rebuild/placeholder must not
            // dirty the document from beyond the grave.
            if (!_visuals.TryGetValue(control, out var visual) ||
                !ReferenceEquals(visual, host))
                return;
            _pendingOcxNotify.Add((control, dispid));
            if (_ocxNotifyScheduled || !IsHandleCreated) return;
            _ocxNotifyScheduled = true;
            BeginInvoke(ProcessOcxNotify);
        }
        catch (Exception ex)
            when (ex is not OutOfMemoryException)
        {
            LogOcx(
                $"ActiveX: {control.Name} property-change " +
                $"notification failed: {ex.Message.Split('\n')[0]}");
        }
    }

    private void ProcessOcxNotify()
    {
        _ocxNotifyScheduled = false;
        var pending = _pendingOcxNotify.ToList();
        _pendingOcxNotify.Clear();
        foreach (var (control, dispid) in pending)
        {
            try
            {
                if (!_visuals.TryGetValue(control, out var visual) ||
                    visual is not VbAxHost host)
                    continue;
                switch (_session.ClassifyOcxNotify(control, dispid))
                {
                    case DesignerSession.OcxNotifyDisposition
                        .SyncProperty:
                    {
                        // Read back just this property into the
                        // model: dirty via serialization, Changed
                        // refreshes canvas + inspector. Frozen so
                        // the read-back get cannot re-notify.
                        using var frozen =
                            host.FreezeOcxEventScope();
                        var result = _session
                            .SyncOcxPropertyByDispId(control, dispid,
                                property => ReadLiveOcxValue(
                                    host, property));
                        foreach (var line in result.Diagnostics)
                            LogOcx("ActiveX: " + line);
                        if (result.AnyChange)
                            LogOcx(
                                $"ActiveX: {control.Name}." +
                                string.Join(", ", result.Changed) +
                                " changed on the live control; " +
                                "synced to .frm (document dirty)");
                        break;
                    }
                    case DesignerSession.OcxNotifyDisposition
                        .MarkLiveDirty:
                        if (_session.NoteOcxLiveChange(
                                control, dispid))
                            LogOcx(
                                $"ActiveX: {control.Name} live " +
                                $"state changed (dispid {dispid}); " +
                                "document dirty");
                        break;
                    case DesignerSession.OcxNotifyDisposition
                        .Ignore:
                        break; // volatile/runtime state
                }
            }
            catch (Exception ex)
                when (ex is not OutOfMemoryException)
            {
                LogOcx(
                    $"ActiveX: {control.Name} property-change " +
                    $"sync failed: {ex.Message.Split('\n')[0]}");
            }
        }
    }

    public void SetSession(DesignerSession session)
    {
        _session.Changed -= OnSessionChanged;
        _session = session;
        _session.Changed += OnSessionChanged;
        Rebuild();
    }

    public double Zoom
    {
        get => _zoom;
        set { _zoom = Math.Clamp(value, 0.25, 3.0); Rebuild(); }
    }

    private int TwipsToPx(int twips) =>
        CanvasGeometry.TwipsToPx(twips, _zoom);

    private void OnSessionChanged()
    {
        // Reentrancy guard: Rebuild creates real controls (incl.
        // AxHost OCXs); anything raised back into the session
        // while handling a change queues one more round instead
        // of recursing until StackOverflow (2026-12-13).
        if (_handlingChange)
        {
            _changePending = true;
            return;
        }
        _handlingChange = true;
        try
        {
            for (var round = 0; round < 16; round++)
            {
                _changePending = false;
                OnSessionChangedCore();
                if (!_changePending) break;
            }
        }
        finally
        {
            _handlingChange = false;
            _changePending = false;
        }
    }

    private void OnSessionChangedCore()
    {
        if (_restoringGesture) return; // Esc-restore: one Rebuild after
        if (_gesture.IsActive)
        {
            // Mid-gesture: don't destroy the control under the mouse
            // (Rebuild would drop mouse capture and the MouseUp,
            // leaving the drag stuck on so the control then follows
            // the mouse to a strange place — the 2026-12-13 Windows
            // test bug). Just follow the model and redraw
            // adornments/guides. Selection adornments are recreated
            // only when the selection itself changed (select-then-
            // drag), never on every move (grip capture).
            SyncVisualPositions();
            if (AdornmentsStale()) DrawAdornments();
            else RepositionAdornments();
            DrawGuides();
        }
        else
        {
            Rebuild();
        }
    }

    // ---- rendering ------------------------------------------------------

    public void Rebuild()
    {
        HideSizeIndicator();
        _hoverHandle = null;
        SuspendLayout();
        Controls.Clear();
        _visuals.Clear();
        _adornments.Clear();
        _frames.Clear();
        _grips.Clear();
        _guides.Clear();

        var root = _session.Document.Root;
        var formBounds = _session.GetBounds(root);
        var clientW = Math.Max(80, TwipsToPx(formBounds.Width));
        var clientH = Math.Max(60, TwipsToPx(formBounds.Height));
        var topMenus = root.Children.Where(c => c.IsMenu).ToList();
        var menuH = topMenus.Count > 0 ? 24 : 0;
        var trayControls = _session.Document.AllControls()
            .Where(IsTray).ToList();
        var trayH = trayControls.Count > 0 ? 84 : 0;

        // OCX guidance banner: shown when any OCX control cannot be
        // hosted for real here (missing model/registration or
        // bitness mismatch), with the fix — not a silent placeholder.
        var ocxBanner = OcxBannerText(root);
        var bannerH = ocxBanner is null ? 0 : 30;
        _surface = new Panel
        {
            Location = new Point(28, 28 + bannerH),
            Size = new Size(clientW + 2, 30 + menuH + clientH + trayH + 1),
            BackColor = Theme.Surface,
            BorderStyle = BorderStyle.FixedSingle,
        };
        _header = new Panel
        {
            Location = new Point(0, 0),
            Size = new Size(clientW + 2, 30),
            BackColor = Theme.Accent,
        };
        // Form icon in the title bar, as at runtime: the form's
        // VB7Icon when set and loadable, the VB7 default when
        // unset, and a "?" placeholder when the file is
        // missing/invalid (never a crash, never silent).
        var iconBox = new PictureBox
        {
            Location = new Point(7, 7),
            Size = new Size(16, 16),
            SizeMode = PictureBoxSizeMode.StretchImage,
            BackColor = Color.Transparent,
        };
        var iconState = _session.IconState(root);
        try
        {
            var iconBytes = iconState == DesignerSession.FormIconState.Ok
                ? File.ReadAllBytes(_session.FormIconPath(root)!)
                : iconState == DesignerSession.FormIconState.Unset
                    ? DefaultIcon.Bytes
                    : null;
            if (iconBytes is not null)
            {
                using var iconStream = new MemoryStream(iconBytes);
                using var icon = new Icon(iconStream, 16, 16);
                iconBox.Image = icon.ToBitmap();
            }
        }
        catch
        {
            iconState = DesignerSession.FormIconState.Invalid;
        }
        if (iconBox.Image is null)
        {
            iconBox.BackColor = Color.FromArgb(120, 255, 255, 255);
            var placeholder = new Label
            {
                Text = "?",
                ForeColor = Color.White,
                Font = Theme.UiBold,
                TextAlign = ContentAlignment.MiddleCenter,
                Dock = DockStyle.Fill,
            };
            iconBox.Controls.Add(placeholder);
            iconBox.Tag = iconState; // Missing/Invalid placeholder
        }
        var title = new Label
        {
            Text = root.GetString("Caption") ?? root.Name,
            ForeColor = Color.White,
            Font = Theme.UiBold,
            AutoSize = false,
            Location = new Point(29, 6),
            Size = new Size(Math.Max(40, clientW - 109), 18),
        };
        var windowButtons = new Label
        {
            Text = "—   □   ✕",
            ForeColor = Color.White,
            Font = Theme.Ui,
            AutoSize = false,
            TextAlign = ContentAlignment.MiddleRight,
            Location = new Point(clientW - 78, 6),
            Size = new Size(72, 18),
        };
        _header.Controls.Add(iconBox);
        _header.Controls.Add(title);
        _header.Controls.Add(windowButtons);
        _header.MouseDown += (s, e) =>
            OnSurfaceMouseDown((Control)s!, e, root, rubberBand: false);
        title.MouseDown += (s, e) =>
            OnSurfaceMouseDown((Control)s!, e, root, rubberBand: false);
        iconBox.MouseDown += (s, e) =>
            OnSurfaceMouseDown((Control)s!, e, root, rubberBand: false);
        foreach (var part in new Control[]
                 { _header, title, windowButtons, iconBox })
        {
            part.MouseMove += OnMouseMove;
            part.MouseUp += OnMouseUp;
        }
        _surface.MouseMove += OnMouseMove;
        _surface.MouseUp += OnMouseUp;
        _header.DoubleClick += (_, _) => RequestDefaultHandler(root);
        _surface.Controls.Add(_header);

        if (menuH > 0)
        {
            _menuBar = new Panel
            {
                Location = new Point(1, 30),
                Size = new Size(clientW, menuH),
                BackColor = Theme.Surface,
            };
            var x = 6;
            foreach (var menu in topMenus)
            {
                var caption = (menu.GetString("Caption") ?? menu.Name)
                    .Replace("&", "");
                var item = new Label
                {
                    Text = caption,
                    Font = Theme.Ui,
                    ForeColor = Theme.Text,
                    AutoSize = true,
                    Location = new Point(x, 4),
                    Cursor = Cursors.Hand,
                    Tag = menu,
                };
                item.MouseDown += (_, e) => OnControlMouseDown(menu, e, item);
                item.MouseMove += OnMouseMove;
                item.MouseUp += OnMouseUp;
                item.DoubleClick += (_, _) => RequestDefaultHandler(menu);
                _menuBar.Controls.Add(item);
                x += item.PreferredWidth + 14;
            }
            _surface.Controls.Add(_menuBar);
        }

        _client = new Panel
        {
            Location = new Point(1, 30 + menuH),
            Size = new Size(clientW, clientH),
            BackColor = root.GetInt("BackColor") is { } back
                ? VbConvert.FromOle(back) : Theme.Surface,
            // Ambient contract: AxHost's site answers ambient
            // Back/ForeColor/Font from the immediate parent, so
            // the form client area must carry the FORM's values,
            // not the canvas theme (2026-12-14 site audit).
            ForeColor = root.GetInt("ForeColor") is { } fore
                ? VbConvert.FromOle(fore) : Theme.Text,
            Font = FontFrom(root) ?? Theme.Ui,
        };
        _client.Paint += PaintDotGrid;
        _client.MouseDown += (s, e) =>
            OnSurfaceMouseDown((Control)s!, e, root, rubberBand: true);
        _client.MouseMove += OnMouseMove;
        _client.MouseUp += OnMouseUp;
        _client.DoubleClick += (_, _) =>
        {
            if (_session.PrimarySelection == root)
                RequestDefaultHandler(root);
        };
        _surface.Controls.Add(_client);

        // Component tray: non-visual components (NotifyIcon,
        // dialogs) live here, VS-style, below the form surface.
        _tray = new Panel
        {
            Location = new Point(1, 30 + menuH + clientH),
            Size = new Size(clientW, trayH),
            BackColor = Theme.Background,
            Visible = trayH > 0,
        };
        if (trayH > 0)
        {
            _tray.Controls.Add(new Label
            {
                Text = "COMPONENT TRAY",
                Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
                ForeColor = Theme.Muted,
                Location = new Point(8, 4),
                AutoSize = true,
            });
            _tray.MouseMove += OnMouseMove;
            _tray.MouseUp += OnMouseUp;
            _surface.Controls.Add(_tray);
        }

        AddVisuals(root, _client);
        // Activation failures are only known after AddVisuals tried
        // to host the real controls; pick the banner up then too.
        if (ocxBanner is null && OcxBannerText(root) is { } late)
        {
            ocxBanner = late;
            _surface.Location = new Point(_surface.Location.X,
                _surface.Location.Y + 30);
        }
        if (ocxBanner is not null)
        {
            var banner = new Label
            {
                Text = ocxBanner,
                Font = Theme.UiSmall,
                ForeColor = Theme.Accent,
                BackColor = Theme.AccentSoft,
                Location = new Point(28, 4),
                Size = new Size(Math.Max(200, clientW + 2), 26),
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(8, 0, 8, 0),
            };
            Controls.Add(banner);
        }
        Controls.Add(_surface);
        DrawAdornments();
        ResumeLayout();
    }

    private void PaintDotGrid(object? sender, PaintEventArgs e)
    {
        if (!_session.SnapEnabled) return;
        var step = Math.Max(4, TwipsToPx(_session.GridTwips));
        using var brush = new SolidBrush(Theme.CanvasDots);
        for (var x = step; x < _client.Width; x += step)
            for (var y = step; y < _client.Height; y += step)
                e.Graphics.FillRectangle(brush, x, y, 1, 1);
    }

    /// <summary>Add child visuals. .frm order is back-to-front and
    /// WinForms puts first-added front-most, so add in reverse —
    /// same as the codegen, keeping design surface == runtime.</summary>
    private void AddVisuals(FrmControl parent, Control parentVisual)
    {
        foreach (var child in parent.Children.AsEnumerable().Reverse())
        {
            if (child.IsMenu) continue;
            if (IsTray(child))
            {
                var trayVisual = CreateVisual(child);
                _visuals[child] = trayVisual;
                _tray.Controls.Add(trayVisual);
                EndInitOcx(child, trayVisual);
                continue;
            }
            if (ControlCatalog.IsStripItem(child))
            {
                // Real item inside the strip; no separate canvas
                // visual (select it via the inspector selector).
                if (parentVisual is ToolStrip strip)
                {
                    ToolStripItem item = child.ShortType == "ToolStripButton"
                        ? new VbToolStripButton()
                        : new VbToolStripStatusLabel();
                    item.Text = (child.GetString("Caption") ?? child.Name)
                        .Replace("&", "");
                    item.Tag = child;
                    strip.Items.Insert(0, item);
                }
                continue;
            }
            if (child.ShortType == "SplitterPanel" &&
                parentVisual is SplitContainer split)
            {
                var panels = parent.Children
                    .Where(c => c.ShortType == "SplitterPanel").ToList();
                var panel = panels.IndexOf(child) == 1 ||
                            child.Name.EndsWith("Panel2",
                                StringComparison.OrdinalIgnoreCase)
                    ? split.Panel2 : split.Panel1;
                panel.Tag = child;
                _visuals[child] = panel;
                panel.MouseDown += (_, e) =>
                    OnControlMouseDown(child, e, panel);
                panel.DoubleClick += (_, _) => RequestDefaultHandler(child);
                if (child.GetInt("BackColor") is { } panelBack)
                    panel.BackColor = VbConvert.FromOle(panelBack);
                AddVisuals(child, panel);
                continue;
            }
            var visual = CreateVisual(child);
            _visuals[child] = visual;
            if (parentVisual is TabControl tabs && visual is TabPage page)
                tabs.TabPages.Add(page);
            else if (CanvasOverlay.CanParentVisual(
                         parent.ShortType, child.ShortType))
                parentVisual.Controls.Add(visual);
            else
                // Child-restricting parent with a foreign child in
                // the model (e.g. a non-TabPage nested in a
                // TabControl block): WinForms would throw
                // ArgumentException here. Route the visual to a
                // legal host instead — the model is untouched, the
                // control stays visible/selectable, and saving
                // round-trips the file as-is.
                RouteForeignChild(parent, parentVisual, visual)
                    .Controls.Add(visual);
            EndInitOcx(child, visual);
            if (ControlCatalog.IsContainer(child) ||
                child.ShortType is "TabControl" or "SplitContainer" or
                    "ToolStrip" or "StatusStrip")
                AddVisuals(child, visual);
        }
        // TabPages were added back-to-front above; restore file order.
        if (parentVisual is TabControl tabControl)
        {
            var pages = parent.Children
                .Where(c => c.ShortType == "TabPage")
                .Select(c => _visuals.TryGetValue(c, out var v)
                    ? v as TabPage : null)
                .Where(p => p is not null).Cast<TabPage>().ToList();
            tabControl.TabPages.Clear();
            tabControl.TabPages.AddRange(pages.ToArray());
            if (parent.GetInt("SelectedIndex") is { } selected &&
                selected >= 0 && selected < pages.Count)
                tabControl.SelectedIndex = selected;
        }
    }

    /// <summary>Legal visual host for a model child its parent
    /// control rejects (CanvasOverlay.CanParentVisual == false):
    /// TabControl strays render inside the selected/first TabPage,
    /// SplitContainer strays in Panel1, strip strays next to the
    /// strip. Falls back to the form client area.</summary>
    private Control RouteForeignChild(FrmControl parent,
        Control parentVisual, Control visual)
    {
        switch (parentVisual)
        {
            case TabControl tabs:
                return (Control?)tabs.SelectedTab ??
                       tabs.TabPages.Cast<TabPage>().FirstOrDefault() ??
                       _client;
            case SplitContainer split:
                return split.Panel1;
            case ToolStrip:
                return parentVisual.Parent ?? _client;
            default:
                return _client;
        }
    }

    private bool IsTray(FrmControl control) =>
        ControlCatalog.IsNonVisual(control) ||
        _session.IsCustomNonVisual(control);

    private string PlaceholderText(FrmControl control)
    {
        if (CustomControlType.IsCustom(control.TypeName))
        {
            var info = _session.CustomInfoFor(control);
            return control.Name + "\n" + control.ShortType +
                   (info is null
                       ? "\n(assembly missing)"
                       : "\n(" + info.AssemblyName + ")");
        }
        if (CustomControlType.IsExternalOcxType(control.TypeName))
            return control.Name + "\n" + control.TypeName +
                   "\n(OCX placeholder)" +
                   (OcxPlaceholderReason(control) is { } reason
                       ? "\n" + reason : "");
        return IsTray(control)
            ? control.Name + "\n" + control.ShortType
            : control.Name;
    }

    // Custom-control assemblies loaded for design-time rendering,
    // one collectible context per assembly path. Cataloging and
    // codegen never load them (metadata only); only placing/
    // rendering a control on the canvas does, isolated so a broken
    // dll yields a placeholder, not a crashed IDE.
    private static readonly Dictionary<string,
        System.Runtime.Loader.AssemblyLoadContext> CustomContexts =
        new(StringComparer.OrdinalIgnoreCase);

    private Control? TryCreateCustomVisual(FrmControl control)
    {
        var info = _session.CustomInfoFor(control);
        if (info?.AssemblyPath is not { } path || !File.Exists(path))
            return null;
        try
        {
            if (!CustomContexts.TryGetValue(path, out var context))
            {
                context = new CustomLoadContext(
                    Path.GetDirectoryName(Path.GetFullPath(path))!);
                CustomContexts[path] = context;
            }
            System.Reflection.Assembly assembly;
            using (var stream = File.OpenRead(path))
                assembly = context.LoadFromStream(stream);
            var type = assembly.GetType(info.FullTypeName);
            if (type is null ||
                Activator.CreateInstance(type) is not Control visual)
                return null;
            return visual;
        }
        catch
        {
            return null; // placeholder + message, never a crash
        }
    }

    private sealed class CustomLoadContext
        : System.Runtime.Loader.AssemblyLoadContext
    {
        private readonly string _directory;
        public CustomLoadContext(string directory)
            : base("VB7Custom:" + directory, isCollectible: true) =>
            _directory = directory;

        protected override System.Reflection.Assembly? Load(
            System.Reflection.AssemblyName name)
        {
            var candidate = Path.Combine(_directory, name.Name + ".dll");
            if (!File.Exists(candidate)) return null; // framework fallback
            using var stream = File.OpenRead(candidate);
            return LoadFromStream(stream);
        }
    }

    // ---- OCX real hosting ----------------------------------------------

    /// <summary>Hosting decision for this OCX control from the
    /// facts available here: model, effective bitness (model, else
    /// PE header of the registered server), registration. Pure
    /// decision logic lives in AxHosting (headless-tested).</summary>
    private AxHostingDecision OcxDecision(FrmControl control)
    {
        var model = _session.ActiveXInfoFor(control);
        string? clsid = null;
        string? serverPath = null;
        var bitness = AxBitness.Unknown;
        if (model is { } known)
        {
            clsid = known.CoClass.Clsid.ToString("B");
            serverPath = VbAxHost.RegisteredServerPath(clsid);
            bitness = known.Library.Bitness;
            if (bitness == AxBitness.Unknown &&
                serverPath is not null)
                bitness = PeBitness.ReadFile(serverPath);
        }
        return AxHosting.Decide(new AxHostingFacts(
            control.Name, control.TypeName,
            ModelPresent: model is not null,
            ModelDiagnostic: model is null
                ? string.Join("; ", _session.ActiveXDiagnostics)
                : null,
            OcxBitness: bitness,
            ProcessBitness: PeBitness.CurrentProcess,
            Registered: serverPath is not null,
            Clsid: clsid,
            RegisteredServerPath: serverPath));
    }

    /// <summary>Why this OCX control is a placeholder, or null when
    /// it hosts for real. Activation failures from the last attempt
    /// win over the pre-check decision.</summary>
    private string? OcxPlaceholderReason(FrmControl control) =>
        _ocxReasons.TryGetValue(control, out var stored)
            ? stored
            : OcxDecision(control).Reason;

    private string? OcxBannerText(FrmControl root)
    {
        foreach (var control in root.Descendants())
        {
            if (!CustomControlType.IsExternalOcxType(control.TypeName) ||
                CustomControlType.IsCustom(control.TypeName))
                continue;
            if (OcxPlaceholderReason(control) is { } reason)
                return "ActiveX: " + control.Name + " (" +
                       control.TypeName + ") is a placeholder — " +
                       reason;
        }
        return null;
    }

    /// <summary>Host the real OCX control on the design surface.
    /// Any failure (unregistered, bitness, control error) returns
    /// null and the caller shows the placeholder with the reason:
    /// the designer never crashes on a broken OCX.</summary>
    private Control? TryCreateOcxVisual(FrmControl control)
    {
        var decision = OcxDecision(control);
        if (!decision.CanHost)
        {
            _ocxReasons[control] = decision.Reason!;
            LogOcxOnce(control.Name, decision.LogLine);
            return null;
        }
        var model = _session.ActiveXInfoFor(control)!.Value;
        try
        {
            var host = new VbAxHost(
                model.CoClass.Clsid.ToString("B"),
                model.Library.Name + "." + model.CoClass.Name,
                model.CoClass.EventInterfaceId == Guid.Empty
                    ? null
                    : model.CoClass.EventInterfaceId.ToString("B"));
            // AxHost initialization protocol (what the WinForms
            // designer generates): BeginInit before siting,
            // EndInit after the host is parented (AddVisuals).
            ((System.ComponentModel.ISupportInitialize)host)
                .BeginInit();
            // Design mode ambient: the OCX must know it is being
            // designed (UserMode = False), like VB6.
            // Unknown/extender design-time properties are logged
            // and skipped by the host, never activation failures.
            host.OcxDiagnostic += line =>
                LogOcxOnce(control.Name + "\n" + line, line);
            host.OcxApplyFailed += (name, _) =>
                _session.NoteOcxApplyFailure(control, name);
            // Ambient DisplayName is answered from the container
            // name / Site.Name / host Name: give the host the
            // control's name (it was never set, so the answer
            // was ""), then design-mode ambient. AmbientLocaleId
            // defaults to the current culture in the host;
            // Back/ForeColor/Font sync from the parent form
            // client area / container on siting (VbAxHost).
            host.Name = control.Name;
            host.AmbientDisplayName = control.Name;
            host.AmbientUserMode = false;
            // Bindable-property / data-change notifications from
            // the live control: deferred + coalesced, then
            // synced into the model or marked dirty (never
            // synchronous — OnChanged can fire from a property
            // get, and rebuilding mid-call would destroy the
            // host under the control).
            host.OcxPropertyChanged += dispid =>
                OnOcxPropertyChanged(control, host, dispid);
            // Do NOT force creation here: the host is not sited yet
            // (no parent, no IOleClientSite), and controls like
            // Farpoint Spread refuse or misbehave when created
            // unsited. Creation is forced in EndInitOcx, after
            // AddVisuals parents the host — the WinForms designer
            // order (BeginInit -> site -> EndInit).
            _ocxReasons.Remove(control);
            LogOcxOnce(control.Name, decision.LogLine);
            return host;
        }
        catch (Exception ex) when (ex is InvalidOperationException or
                                       System.Runtime.InteropServices
                                           .COMException)
        {
            // Specific reason on the placeholder + Output log —
            // never a generic rectangle (2026-12-13).
            var (reason, log) = AxHosting.ActivationFailure(
                control.Name, control.TypeName,
                model.CoClass.Clsid.ToString("B"), ex);
            _ocxReasons[control] = reason;
            LogOcxOnce(control.Name, log);
            return null;
        }
    }

    /// <summary>Complete the AxHost BeginInit/EndInit protocol
    /// after the host is sited in its parent, then force creation
    /// so a broken OCX is swapped for the labeled placeholder
    /// (specific reason + Output log) instead of a dead rectangle.
    /// The canvas stays up either way.</summary>
    private void EndInitOcx(FrmControl control, Control visual)
    {
        if (visual is not VbAxHost host) return;
        try
        {
            // Activation + queued design-time state application
            // is not a user edit: suppress notify dispatch (the
            // host also suppresses inside its queue flush).
            using var suppressed = host.SuppressOcxPropertyNotify();
            ((System.ComponentModel.ISupportInitialize)host)
                .EndInit();
            host.EnsureOcx();
            // Right-click menu (incl. the OCX's property pages and
            // verbs) is built dynamically in
            // ShowDesignerContextMenu — probed there, after sited
            // creation, never assigned as a static ContextMenuStrip
            // (the foreign OCX window would eat the right-click).
        }
        catch (Exception ex) when (ex is InvalidOperationException or
                                       System.Runtime.InteropServices
                                           .COMException)
        {
            var (reason, log) = AxHosting.ActivationFailure(
                control.Name, control.TypeName, host.Clsid, ex);
            _ocxReasons[control] = reason;
            LogOcxOnce(control.Name, log);
            ReplaceWithOcxPlaceholder(control, host, reason);
        }
    }

    /// <summary>Swap a failed OCX host for the labeled placeholder
    /// in place (same parent, index, bounds and gestures), so the
    /// reason is visible on the canvas, not just in the log.</summary>
    private void ReplaceWithOcxPlaceholder(FrmControl control,
        VbAxHost host, string reason)
    {
        if (host.Parent is not { } parent) return;
        var placeholder = new VbOcxPlaceholder
        {
            OcxTypeName = control.TypeName,
            Caption = control.GetString("Caption") ?? control.Name,
            Reason = reason,
            Tag = control,
            Bounds = host.Bounds,
            Font = FontFrom(control) ?? Theme.Ui,
        };
        placeholder.MouseDown += (_, e) =>
            OnControlMouseDown(control, e, placeholder);
        placeholder.MouseMove += OnMouseMove;
        placeholder.MouseUp += OnMouseUp;
        placeholder.DoubleClick += (_, _) =>
            RequestDefaultHandler(control);
        var index = parent.Controls.GetChildIndex(host);
        parent.Controls.Remove(host);
        parent.Controls.Add(placeholder);
        parent.Controls.SetChildIndex(placeholder, index);
        _visuals[control] = placeholder;
        host.Dispose();
    }

    /// <summary>Apply stored .frm properties to the hosted OCX
    /// (design-time only; the model stays the source of truth).
    /// Failures are ignored per property — a misbehaving setter
    /// must not break the designer.</summary>
    private void ApplyOcxDesignProperties(FrmControl control,
        VbAxHost host)
    {
        // Design-time state application is not a user edit:
        // OnChanged fired by these sets must not dirty the
        // document (queued sets are also suppressed in the
        // host's queue flush).
        using var suppressed = host.SuppressOcxPropertyNotify();
        if (_session.ActiveXInfoFor(control) is not { } model) return;
        // Persisted state first (VB6 order): OleObjectBlob /
        // property-bag blob, Font blocks, Picture .frx data —
        // the values property-page sync wrote. Text properties
        // below then override, as in VB6 and in codegen. All of
        // these queue on the host until siting/EndInit.
        foreach (var property in control.Properties)
        {
            try
            {
                if (property.IsBlock)
                {
                    var descriptor = model.CoClass
                        .FindProperty(property.Name);
                    if (descriptor?.Type.IsFont == true ||
                        property.Name.Equals("Font",
                            StringComparison.OrdinalIgnoreCase))
                        host.SetOcxFontProperty(property.Name,
                            property.GetSubString("Name") ??
                                "MS Sans Serif",
                            property.GetSubNumber("Size") ?? 8.25,
                            (property.GetSubNumber("Bold") ??
                             ((property.GetSubNumber("Weight") ??
                               400) >= 700 ? -1 : 0)) != 0,
                            (property.GetSubNumber("Italic") ??
                             0) != 0,
                            (property.GetSubNumber("Underline") ??
                             0) != 0,
                            (property.GetSubNumber("Strikethrough")
                             ?? 0) != 0);
                    continue;
                }
                if (property.Value is not FrmValue.FrxReference)
                    continue;
                if (_session.ReadFrxBlob(property) is not
                    { Length: > 0 } blob)
                    continue;
                if (FrxPropertyBag.TryParse(blob) is { } bag)
                {
                    // VB7 bag (array property / property-bag
                    // persistence): apply entries late-bound.
                    // Volatile runtime entries (a .frm polluted
                    // by the pre-snapshot sync) are never
                    // re-applied.
                    foreach (var (entryName, entryValue) in
                             bag.Entries)
                        if (!OcxPropertySync.IsVolatile(entryName) &&
                            entryValue.Value is string or bool or
                            IConvertible)
                            host.TrySetMember(entryName,
                                entryValue.Value);
                }
                else if (property.Name.Equals("OleObjectBlob",
                             StringComparison.OrdinalIgnoreCase))
                {
                    host.LoadOcxBlob(blob);
                }
                else
                {
                    // Picture/Icon .frx data. VB6 wraps image
                    // bytes in a 12-byte header (total-4, 'lt',
                    // data size); VB7 sync stores raw image
                    // bytes. Strip the header when present.
                    var image = blob.Length > 12 &&
                                blob[4] == (byte)'l' &&
                                blob[5] == (byte)'t'
                        ? blob[12..]
                        : blob;
                    host.SetOcxPicture(property.Name, image);
                }
            }
            catch (Exception ex) when (
                ex is InvalidOperationException or
                System.Runtime.InteropServices.COMException)
            {
                LogOcxOnce(control.Name + "\nfrx" + property.Name,
                    $"ActiveX: {control.Name}.{property.Name} " +
                    $"stored state not applied: {ex.Message}");
            }
        }
        foreach (var property in control.Properties)
        {
            if (property.IsBlock ||
                property.Value is FrmValue.FrxReference)
                continue;
            // Volatile runtime state stored in the .frm (the
            // pre-snapshot sync wrote fpSpread's ActiveCol/hWnd/
            // Action/...): never re-apply at design time —
            // setting ActiveCol failed activation with
            // 0x8000FFFF and dropped the control to a
            // placeholder. Skipping keeps an already-polluted
            // .frm opening hosted.
            if (OcxPropertySync.IsVolatile(property.Name))
            {
                LogOcxOnce(
                    control.Name + "\nvolatile" + property.Name,
                    $"ActiveX: {control.Name}.{property.Name} " +
                    "is volatile runtime state; stored value " +
                    "not applied (not an activation failure).");
                continue;
            }
            var descriptor = model.CoClass.FindProperty(property.Name);
            var writable = descriptor is { IsIndexed: false } &&
                (descriptor.CanPut || descriptor.CanPutRef);
            // Extender properties (Height/Width/Left/Top/Visible/
            // TabIndex/Tag/Name/Container/...) belong to the
            // container, not the OCX: bounds come from the model
            // (GetBounds), the rest is inspector/model state.
            // Forwarding them via IDispatch made fpSpread fail
            // activation with DISP_E_UNKNOWNNAME (2026-12-14) —
            // VB6/VS never send them to the control.
            switch (AxExtender.Route(property.Name, writable))
            {
                case AxPropertyRoute.Host:
                case AxPropertyRoute.Skip:
                    continue;
                case AxPropertyRoute.HostAndOcxTry:
                    // BackColor/ForeColor applied after the loop
                    // through the host (which forwards if present);
                    // Caption/MousePointer try-forward here.
                    if (property.Name.Equals("Caption",
                            StringComparison.OrdinalIgnoreCase))
                        host.Caption =
                            control.GetString("Caption") ?? "";
                    else if (property.Name.Equals("MousePointer",
                                 StringComparison.OrdinalIgnoreCase) &&
                             control.GetInt("MousePointer") is { } mp)
                        host.MousePointer = mp;
                    continue;
            }
            object? value = property.Value switch
            {
                FrmValue.String text => text.Value,
                FrmValue.Number number => descriptor is not null &&
                    descriptor.Type.Kind == AxVarType.Boolean
                    ? number.Value != 0
                    : number.Value,
                _ => null,
            };
            if (value is null) continue;
            try
            {
                if (writable)
                    host.SetOcxProperty(descriptor!.Name,
                        descriptor.DispId, value,
                        (int)descriptor.Type.Kind);
                else
                    // Unknown to the type library: late-bound try;
                    // a missing member is logged + skipped by the
                    // host, never an activation failure.
                    host.TrySetMember(property.Name, value);
            }
            catch (Exception ex) when (ex is InvalidOperationException
                                           or System.Runtime
                                               .InteropServices
                                               .COMException)
            {
                // Design-time only; queued sets are guarded in
                // VbAxHost.FlushQueue the same way. Remember
                // the failure so sync stops re-persisting it.
                _session.NoteOcxApplyFailure(control,
                    property.Name);
            }
        }
        if (control.GetInt("BackColor") is { } back)
            host.BackColor = back;
        if (control.GetInt("ForeColor") is { } fore)
            host.ForeColor = fore;
    }

    private Control CreateVisual(FrmControl control)
    {
        Control visual;
        if (CustomControlType.IsCustom(control.TypeName))
        {
            visual = TryCreateCustomVisual(control) ?? new Panel();
        }
        else if (CustomControlType.IsExternalOcxType(control.TypeName))
        {
            visual = TryCreateOcxVisual(control) ??
                new VbOcxPlaceholder
                {
                    OcxTypeName = control.TypeName,
                    Caption = control.GetString("Caption") ??
                              control.Name,
                    Reason = OcxPlaceholderReason(control) ??
                             "real control could not be created " +
                             "(see Output log)",
                };
        }
        else
        {
            visual = control.ShortType switch
            {
            "Label" => new VbLabel(),
            "TextBox" => new VbTextBox(),
            "CommandButton" => new VbButton(),
            "CheckBox" => new VbCheckBox(),
            "OptionButton" => new VbOptionButton(),
            "ComboBox" => new VbComboBox(),
            "ListBox" => new VbListBox(),
            "Frame" => new VbFrame(),
            "PictureBox" => new VbPictureBox(),
            "Image" => new VbImage(),
            "HScrollBar" => new VbHScrollBar(),
            "VScrollBar" => new VbVScrollBar(),
            "Shape" => new VbShape(),
            "Line" => new VbLine(),
            "DataGrid" => new VbDataGrid(),
            "TreeView" => new VbTreeView(),
            "ListView" => new VbListView(),
            "TabControl" => new VbTabControl(),
            "TabPage" => new VbTabPage(),
            "DateTimePicker" => new VbDateTimePicker(),
            "NumericUpDown" => new VbNumericUpDown(),
            "RichTextBox" => new VbRichTextBox(),
            "ProgressBar" => new VbProgressBar(),
            "TrackBar" => new VbTrackBar(),
            "MonthCalendar" => new VbMonthCalendar(),
            "SplitContainer" => new VbSplitContainer(),
            "ToolStrip" => new VbToolStrip(),
            "StatusStrip" => new VbStatusStrip(),
                _ => new Panel(), // Timer / tray placeholder + unknown
            };
        }
        visual.Tag = control;
        if (visual is not VbAxHost)
            // Container visuals carry the ambient font for any
            // OCX nested inside: the control's own Font block,
            // else the form's, else theme (site audit).
            visual.Font = FontFrom(control) ??
                          FontFrom(_session.Document.Root) ??
                          Theme.Ui;
        ApplyDesignProperties(control, visual);
        var bounds = _session.GetBounds(control);
        visual.Bounds = IsTray(control)
            ? new Rectangle(TwipsToPx(bounds.Left),
                18 + TwipsToPx(bounds.Top), 92, 52)
            : new Rectangle(
                TwipsToPx(bounds.Left), TwipsToPx(bounds.Top),
                Math.Max(6, TwipsToPx(bounds.Width)),
                Math.Max(6, TwipsToPx(bounds.Height)));
        // Design-time: controls must not act (a Button must not click,
        // a TextBox must not take typing). Mouse gestures are ours.
        visual.MouseDown += (_, e) => OnControlMouseDown(control, e, visual);
        visual.MouseMove += OnMouseMove;
        visual.MouseUp += OnMouseUp;
        visual.DoubleClick += (_, _) => RequestDefaultHandler(control);
        // Disabled controls receive no mouse events in WinForms, so
        // keep everything enabled and neutralize editing instead.
        switch (visual)
        {
            case VbTextBox textBox: textBox.ReadOnly = true; break;
            case VbComboBox comboBox:
                comboBox.DropDownStyle = ComboBoxStyle.Simple; break;
            case VbCheckBox checkBox: checkBox.AutoCheck = false; break;
            case VbOptionButton optionButton:
                optionButton.AutoCheck = false; break;
            case VbDataGrid dataGrid: dataGrid.ReadOnly = true; break;
            case VbRichTextBox richText: richText.ReadOnly = true; break;
            case VbTreeView tree: tree.LabelEdit = false; break;
            case VbListView list: list.LabelEdit = false; break;
        }
        return visual;
    }

    private void ApplyDesignProperties(FrmControl control, Control visual)
    {
        var caption = control.GetString("Caption");
        switch (visual)
        {
            case VbLabel label:
                label.Caption = caption ?? control.Name;
                label.AutoSize = false;
                if (control.GetInt("Alignment") is { } alignment)
                    label.TextAlign = alignment switch
                    {
                        1 => ContentAlignment.TopRight,
                        2 => ContentAlignment.TopCenter,
                        _ => ContentAlignment.TopLeft,
                    };
                break;
            case VbButton button:
                button.Caption = (caption ?? control.Name).Replace("&", "");
                break;
            case VbCheckBox check:
                check.Caption = (caption ?? control.Name).Replace("&", "");
                check.Value = control.GetInt("Value") ?? 0;
                break;
            case VbOptionButton option:
                option.Caption = (caption ?? control.Name).Replace("&", "");
                option.Value = control.GetBool("Value") ?? false;
                break;
            case VbFrame frame:
                frame.Caption = (caption ?? control.Name).Replace("&", "");
                break;
            case VbTextBox text:
                text.Text = control.GetString("Text") ?? "";
                text.MultiLine = control.GetBool("MultiLine") ?? false;
                if (control.GetString("PasswordChar") is { Length: > 0 } pw)
                    text.PasswordChar = pw[0];
                break;
            case VbComboBox combo:
                combo.Text = control.GetString("Text") ?? "";
                break;
            case VbPictureBox picture:
                picture.BorderStyle = BorderStyle.FixedSingle;
                break;
            case VbImage image:
                image.BorderStyle = BorderStyle.FixedSingle;
                break;
            case VbShape shape:
                shape.Shape = control.GetInt("Shape") ?? 0;
                shape.FillColor = control.GetInt("FillColor") ?? 0;
                shape.FillStyle = control.GetInt("FillStyle") ?? 1;
                shape.BorderColor = control.GetInt("BorderColor") ?? 0;
                break;
            case VbLine line:
                line.BorderColor = control.GetInt("BorderColor") ?? 0;
                line.X1 = control.GetInt("X1") ?? 0;
                line.Y1 = control.GetInt("Y1") ?? 0;
                line.X2 = control.GetInt("X2") ?? 0;
                line.Y2 = control.GetInt("Y2") ?? 0;
                break;
            case VbDataGrid grid:
                grid.Caption = caption ?? "";
                break;
            case VbTabPage page:
                page.Caption = (caption ?? control.Name).Replace("&", "");
                break;
            case VbRichTextBox rich:
                rich.Text = control.GetString("Text") ?? "";
                break;
            case VbProgressBar progress:
                progress.Minimum = control.GetInt("Min") ?? 0;
                progress.Maximum = Math.Max(progress.Minimum,
                    control.GetInt("Max") ?? 100);
                progress.Value = Math.Clamp(
                    control.GetInt("Value") ?? 0,
                    progress.Minimum, progress.Maximum);
                break;
            case VbTrackBar track:
                track.Minimum = control.GetInt("Min") ?? 0;
                track.Maximum = Math.Max(track.Minimum,
                    control.GetInt("Max") ?? 10);
                track.Value = Math.Clamp(control.GetInt("Value") ?? 0,
                    track.Minimum, track.Maximum);
                break;
            case VbNumericUpDown numeric:
                numeric.Minimum = control.GetNumber("Minimum") ?? 0;
                numeric.Maximum = Math.Max(numeric.Minimum,
                    control.GetNumber("Maximum") ?? 100);
                numeric.Value = Math.Clamp(
                    control.GetNumber("Value") ?? 0,
                    numeric.Minimum, numeric.Maximum);
                numeric.DecimalPlaces =
                    control.GetInt("DecimalPlaces") ?? 0;
                break;
            case VbDateTimePicker picker:
                picker.Format = (DateTimePickerFormat)Math.Clamp(
                    control.GetInt("Format") ?? 0, 0, 3);
                picker.ShowCheckBox =
                    control.GetBool("ShowCheckBox") ?? false;
                picker.ShowUpDown = control.GetBool("ShowUpDown") ?? false;
                break;
            case VbListView listView:
                listView.View = (View)Math.Clamp(
                    control.GetInt("View") ?? 0, 0, 4);
                listView.GridLines = control.GetBool("GridLines") ?? false;
                listView.CheckBoxes =
                    control.GetBool("CheckBoxes") ?? false;
                listView.FullRowSelect =
                    control.GetBool("FullRowSelect") ?? false;
                break;
            case VbTreeView treeView:
                treeView.CheckBoxes =
                    control.GetBool("CheckBoxes") ?? false;
                treeView.ShowLines = control.GetBool("ShowLines") ?? true;
                treeView.ShowPlusMinus =
                    control.GetBool("ShowPlusMinus") ?? true;
                treeView.ShowRootLines =
                    control.GetBool("ShowRootLines") ?? true;
                break;
            case VbTabControl tabControl:
                tabControl.Alignment = (TabAlignment)Math.Clamp(
                    control.GetInt("Alignment") ?? 0, 0, 3);
                tabControl.Appearance = (TabAppearance)Math.Clamp(
                    control.GetInt("Appearance") ?? 0, 0, 2);
                break;
            case VbSplitContainer splitContainer:
                splitContainer.Orientation =
                    (control.GetInt("Orientation") ?? 0) == 1
                        ? Orientation.Horizontal
                        : Orientation.Vertical;
                if (control.GetInt("SplitterDistance") is { } distance)
                    splitContainer.SplitterDistance = distance;
                break;
            case VbToolStrip toolStrip:
                toolStrip.Dock = (DockStyle)Math.Clamp(
                    control.GetInt("Dock") ?? 0, 0, 5);
                break;
            case VbStatusStrip statusStrip:
                statusStrip.Dock = (DockStyle)Math.Clamp(
                    control.GetInt("Dock") ?? 0, 0, 5);
                break;
            case VbMonthCalendar calendar:
                calendar.ShowToday = control.GetBool("ShowToday") ?? true;
                calendar.ShowWeekNumbers =
                    control.GetBool("ShowWeekNumbers") ?? false;
                break;
            case VbOcxPlaceholder ocx:
                ocx.Caption = caption ?? control.Name;
                break;
            case VbAxHost axHost:
                ApplyOcxDesignProperties(control, axHost);
                break;
            case Panel placeholder: // Timer / tray / missing custom
                placeholder.BorderStyle = BorderStyle.FixedSingle;
                placeholder.BackColor = Theme.AccentSoft;
                var placeholderLabel = new Label
                {
                    Text = PlaceholderText(control),
                    Font = Theme.UiSmall,
                    ForeColor = Theme.Accent,
                    Dock = DockStyle.Fill,
                    TextAlign = ContentAlignment.MiddleCenter,
                };
                placeholderLabel.MouseDown += (_, e) =>
                    OnControlMouseDown(control, e, placeholder);
                placeholderLabel.MouseMove += OnMouseMove;
                placeholderLabel.MouseUp += OnMouseUp;
                placeholderLabel.DoubleClick += (_, _) => RequestDefaultHandler(control);
                placeholder.Controls.Add(placeholderLabel);
                break;
        }
        if (visual.GetType() != typeof(Panel) ||
            !CustomControlType.IsCustom(control.TypeName))
        {
            if (control.GetInt("BackColor") is { } back)
                visual.BackColor = VbConvert.FromOle(back);
            if (control.GetInt("ForeColor") is { } fore)
                visual.ForeColor = VbConvert.FromOle(fore);
        }
        // Custom .NET control rendered for real: apply every
        // stored property by reflection (design-time only; the
        // model stays the source of truth). Failures are ignored
        // per property — a misbehaving setter must not break the
        // designer. A real Panel-derived custom control is not the
        // placeholder (exact Panel type), so it still applies.
        if (CustomControlType.IsCustom(control.TypeName) &&
            visual.GetType() != typeof(Panel) &&
            _session.CustomInfoFor(control) is { } info)
            ApplyCustomDesignProperties(control, visual, info);
    }

    /// <summary>Apply stored .frm properties to the real custom
    /// control instance: scalars, enums (actual values), OLE /
    /// alpha / named colors, fonts (any property name), DateTime /
    /// Point / Guid / … and complex types through their
    /// TypeConverter, collections (assign, or Clear+Add for
    /// read-only Content collections like Items), Nothing.</summary>
    private void ApplyCustomDesignProperties(FrmControl control,
        Control visual, CustomControlInfo info)
    {
        foreach (var property in control.Properties)
        {
            try
            {
                var name = property.Name;
                // Geometry is twips in the file, pixels on canvas:
                // bounds are applied by the caller. Dock/Anchors
                // come from the session rows below.
                if (name is "Left" or "Top" or "Width" or "Height" or
                    "VB7Dock" or "VB7Anchors" or "Dock" or "Anchor" or
                    "Index" or "ToolTipText")
                    continue;
                var storageName = name.Equals("VB7Index",
                    StringComparison.OrdinalIgnoreCase)
                    ? "Index" : name;
                var descriptor = info.FindProperty(storageName)
                    ?? (storageName.Equals("Caption",
                            StringComparison.OrdinalIgnoreCase)
                        ? info.FindProperty("Text") : null);
                var memberName = descriptor?.Name ?? storageName;
                var member = visual.GetType().GetProperties()
                    .FirstOrDefault(m => m.Name.Equals(memberName,
                        StringComparison.OrdinalIgnoreCase) &&
                        m.GetIndexParameters().Length == 0);
                if (member is null) continue;

                if (property.IsBlock)
                {
                    // Font block under any property name.
                    if (member.CanWrite &&
                        typeof(Font).IsAssignableFrom(member.PropertyType) &&
                        FontFromBlock(property) is { } font)
                        member.SetValue(visual, font);
                    continue;
                }

                if (descriptor is not null &&
                    CustomValueCodec.IsCollectionProperty(descriptor,
                        out var elementType) &&
                    CustomValueCodec.DecodeCollectionItems(
                        property.Value) is { } items)
                {
                    ApplyCollection(visual, member, descriptor,
                        elementType, items);
                    continue;
                }

                if (!member.CanWrite) continue;
                var value = ConvertStoredValue(descriptor, property,
                    member.PropertyType);
                if (value is not null ||
                    CustomValueCodec.IsNothing(property.Value))
                    member.SetValue(visual, value);
            }
            catch { /* design-time only, per property */ }
        }
        // Dock/Anchors rows are the same properties the real
        // control exposes; apply the session's effective values.
        try
        {
            visual.Dock = DesignerSession.DockOf(control) switch
            {
                VbDock.Top => DockStyle.Top,
                VbDock.Bottom => DockStyle.Bottom,
                VbDock.Left => DockStyle.Left,
                VbDock.Right => DockStyle.Right,
                VbDock.Fill => DockStyle.Fill,
                _ => DockStyle.None,
            };
            var anchors = DesignerSession.AnchorsOf(control);
            visual.Anchor =
                (anchors.HasFlag(VbAnchors.Top)
                    ? AnchorStyles.Top : AnchorStyles.None) |
                (anchors.HasFlag(VbAnchors.Bottom)
                    ? AnchorStyles.Bottom : AnchorStyles.None) |
                (anchors.HasFlag(VbAnchors.Left)
                    ? AnchorStyles.Left : AnchorStyles.None) |
                (anchors.HasFlag(VbAnchors.Right)
                    ? AnchorStyles.Right : AnchorStyles.None);
        }
        catch { /* design-time only */ }
    }

    private static Font? FontFromBlock(FrmProperty block)
    {
        if (!block.IsBlock) return null;
        var name = block.GetSubString("Name") ?? "Segoe UI";
        var size = (float)(block.GetSubNumber("Size") ?? 9);
        var style = FontStyle.Regular;
        if ((block.GetSubNumber("Weight") ?? 400) >= 700 ||
            (block.GetSubNumber("Bold") ?? 0) != 0)
            style |= FontStyle.Bold;
        if ((block.GetSubNumber("Italic") ?? 0) != 0)
            style |= FontStyle.Italic;
        if ((block.GetSubNumber("Underline") ?? 0) != 0)
            style |= FontStyle.Underline;
        if ((block.GetSubNumber("Strikethrough") ?? 0) != 0)
            style |= FontStyle.Strikeout;
        try { return new Font(name, size, style); }
        catch { return null; }
    }

    private static void ApplyCollection(Control visual,
        System.Reflection.PropertyInfo member,
        CustomPropertyInfo descriptor, string elementType,
        IReadOnlyList<string> items)
    {
        var targetType = member.PropertyType;
        object? ConvertItem(string item)
        {
            var element = Nullable.GetUnderlyingType(
                ResolveRuntimeType(elementType) ?? typeof(object))
                ?? ResolveRuntimeType(elementType) ?? typeof(string);
            if (element == typeof(string) ||
                element == typeof(object))
                return item;
            var converter = System.ComponentModel.TypeDescriptor
                .GetConverter(element);
            return converter.CanConvertFrom(typeof(string))
                ? converter.ConvertFromInvariantString(item)
                : Convert.ChangeType(item, element,
                    System.Globalization.CultureInfo.InvariantCulture);
        }

        if (member.CanWrite &&
            descriptor.SerializationVisibility != "Content")
        {
            // Assign a fresh array/list of the property's type.
            var element = targetType.IsArray
                ? targetType.GetElementType()!
                : ResolveRuntimeType(elementType) ?? typeof(string);
            var array = Array.CreateInstance(element, items.Count);
            for (var i = 0; i < items.Count; i++)
                array.SetValue(ConvertItem(items[i]), i);
            if (targetType.IsArray ||
                targetType.IsAssignableFrom(array.GetType()))
            {
                member.SetValue(visual, array);
                return;
            }
            var listType = targetType.IsInterface ||
                           targetType.IsAbstract
                ? typeof(List<>).MakeGenericType(element)
                : targetType;
            var list = Activator.CreateInstance(listType);
            var add = listType.GetMethod("Add");
            if (list is null || add is null) return;
            foreach (var item in items)
                add.Invoke(list, new[] { ConvertItem(item) });
            member.SetValue(visual, list);
            return;
        }

        // Read-only / Content collection (Items, Nodes, …):
        // Clear + Add on the live collection, like VS.
        var collection = member.GetValue(visual);
        if (collection is null) return;
        var collectionType = collection.GetType();
        collectionType.GetMethod("Clear", Type.EmptyTypes)
            ?.Invoke(collection, null);
        var addMethod = collectionType.GetMethods()
            .FirstOrDefault(m => m.Name == "Add" &&
                                 m.GetParameters().Length == 1);
        if (addMethod is null) return;
        foreach (var item in items)
        {
            var parameterType = addMethod.GetParameters()[0]
                .ParameterType;
            object? converted = parameterType == typeof(string) ||
                                parameterType == typeof(object)
                ? item
                : ConvertItem(item);
            addMethod.Invoke(collection, new[] { converted });
        }
    }

    private static Type? ResolveRuntimeType(string catalogTypeName)
    {
        var name = CustomValueCodec.UnwrapNullable(catalogTypeName)
            .Replace('+', '.');
        if (name.EndsWith("[]", StringComparison.Ordinal))
            return ResolveRuntimeType(name[..^2])?.MakeArrayType();
        var bracket = name.IndexOf('[');
        if (bracket > 0 && name.EndsWith(']'))
        {
            var head = name[..bracket];
            var args = name[(bracket + 1)..^1].Split(',')
                .Select(a => ResolveRuntimeType(a.Trim()))
                .ToArray();
            if (args.Any(a => a is null)) return null;
            var definition = Type.GetType(
                head + "`" + args.Length) ??
                AppDomain.CurrentDomain.GetAssemblies()
                    .Select(a => a.GetType(head + "`" + args.Length))
                    .FirstOrDefault(t => t is not null);
            return definition?.MakeGenericType(
                args.Cast<Type>().ToArray());
        }
        return Type.GetType(name) ??
               AppDomain.CurrentDomain.GetAssemblies()
                   .Select(a => a.GetType(name))
                   .FirstOrDefault(t => t is not null);
    }

    private static object? ConvertStoredValue(
        CustomPropertyInfo? descriptor, FrmProperty property,
        Type targetType)
    {
        if (CustomValueCodec.IsNothing(property.Value)) return null;
        var underlying = Nullable.GetUnderlyingType(targetType) ??
                         targetType;
        switch (property.Value)
        {
            case FrmValue.Number number:
                if (underlying.IsEnum)
                    return Enum.ToObject(underlying,
                        Convert.ChangeType(number.SourceText,
                            Enum.GetUnderlyingType(underlying),
                            System.Globalization.CultureInfo
                                .InvariantCulture));
                if (underlying == typeof(bool))
                    return number.Value != 0;
                if (underlying == typeof(Color))
                    return VbConvert.FromOle((int)number.Value);
                if (underlying == typeof(string))
                    return number.SourceText;
                return Convert.ChangeType(number.SourceText, underlying,
                    System.Globalization.CultureInfo.InvariantCulture);
            case FrmValue.String text:
            {
                if (underlying == typeof(string) ||
                    underlying == typeof(object))
                    return text.Value;
                if (underlying == typeof(Color))
                {
                    if (text.Value.StartsWith('#') &&
                        text.Value.Length == 9 &&
                        uint.TryParse(text.Value[1..],
                            System.Globalization.NumberStyles.HexNumber,
                            null, out var argb))
                        return Color.FromArgb(unchecked((int)argb));
                    return Color.FromName(text.Value);
                }
                if (underlying.IsEnum)
                    return Enum.Parse(underlying, text.Value,
                        ignoreCase: true);
                if (typeof(Image).IsAssignableFrom(underlying))
                    return Image.FromFile(text.Value);
                if (underlying == typeof(Icon))
                    return new Icon(text.Value);
                if (underlying == typeof(Cursor))
                    return new Cursor(text.Value);
                // Universal path: the property's own TypeConverter
                // (custom converter attribute honored through
                // TypeDescriptor), else the type's converter.
                var converter = System.ComponentModel.TypeDescriptor
                    .GetConverter(underlying);
                if (converter.CanConvertFrom(typeof(string)))
                    return converter.ConvertFromInvariantString(
                        text.Value);
                return Convert.ChangeType(text.Value, underlying,
                    System.Globalization.CultureInfo.InvariantCulture);
            }
            case FrmValue.Raw raw:
                return underlying.IsEnum
                    ? Enum.Parse(underlying, raw.Text, ignoreCase: true)
                    : Convert.ChangeType(raw.Text, underlying,
                        System.Globalization.CultureInfo
                            .InvariantCulture);
            default:
                return null;
        }
    }

    private static Font? FontFrom(FrmControl control)
    {
        var font = control.GetProperty("Font");
        if (font is not { IsBlock: true }) return null;
        var name = font.GetSubString("Name") ?? "Segoe UI";
        var size = (float)(font.GetSubNumber("Size") ?? 9);
        var style = FontStyle.Regular;
        if ((font.GetSubNumber("Weight") ?? 400) >= 700) style |= FontStyle.Bold;
        if ((font.GetSubNumber("Italic") ?? 0) != 0) style |= FontStyle.Italic;
        try { return new Font(name, size, style); }
        catch { return null; }
    }

    private void SyncVisualPositions()
    {
        foreach (var (control, visual) in _visuals)
        {
            if (control.ShortType is "TabPage" or "SplitterPanel")
                continue; // parent layout owns these bounds
            if (visual is ToolStrip or StatusStrip &&
                visual.Dock != DockStyle.None)
                continue;
            var bounds = _session.GetBounds(control);
            visual.Bounds = IsTray(control)
                ? new Rectangle(TwipsToPx(bounds.Left),
                    18 + TwipsToPx(bounds.Top), 92, 52)
                : new Rectangle(
                    TwipsToPx(bounds.Left), TwipsToPx(bounds.Top),
                    Math.Max(6, TwipsToPx(bounds.Width)),
                    Math.Max(6, TwipsToPx(bounds.Height)));
        }
        var root = _session.Document.Root;
        var formBounds = _session.GetBounds(root);
        var menuH = root.Children.Any(c => c.IsMenu) ? 24 : 0;
        _client.Size = new Size(
            Math.Max(80, TwipsToPx(formBounds.Width)),
            Math.Max(60, TwipsToPx(formBounds.Height)));
        _surface.Size = new Size(_client.Width + 2,
            30 + menuH + _client.Height +
            (_tray.Visible ? _tray.Height : 0) + 1);
        _header.Width = _client.Width + 2;
    }

    // ---- selection adornments (overlay layer) ---------------------------
    //
    // Frames/grips/guides are designer Panels parented ONLY to the
    // overlay layer (the form surface, or the canvas itself for the
    // form's own frame) — never into a designed control or its
    // parent container. TabControl/SplitContainer/strips throw
    // ArgumentException on a foreign child Panel (2026-12-13
    // Windows test: clicking a placed TabControl stopped the IDE).
    // Policy + geometry: CanvasOverlay (Designer.Core, tested).

    /// <summary>Visual bounds in surface pixel coordinates (the
    /// overlay layer's space), wherever the visual is nested —
    /// form client, Frame, TabPage, splitter panel, tray.</summary>
    private PxRect SurfaceRect(Control visual)
    {
        var origin = _surface.PointToClient(
            visual.PointToScreen(Point.Empty));
        return new PxRect(origin.X, origin.Y,
            visual.Width, visual.Height);
    }

    /// <summary>True when the visual is actually shown (a control
    /// on a non-selected TabPage is not; it gets no frame).</summary>
    private static bool IsShown(Control visual)
    {
        for (Control? c = visual; c is not null; c = c.Parent)
            if (!c.Visible) return false;
        return true;
    }

    /// <summary>Controls that should currently have a frame.</summary>
    private HashSet<FrmControl> ExpectedAdornmentControls() =>
        _session.Selection
            .Where(c => !c.IsMenu &&
                        !CanvasOverlay.IsLayoutOwned(c.ShortType) &&
                        (c.IsForm ||
                         (_visuals.TryGetValue(c, out var v) &&
                          IsShown(v))))
            .ToHashSet();

    /// <summary>Overlay host + rect for a control's frame/grips.
    /// Non-form: the surface. Form: the canvas, ringing the
    /// surface (the frame would clip inside the surface).</summary>
    private (Control Host, PxRect Rect) AdornmentPlacement(
        FrmControl control) =>
        control.IsForm
            ? (this, new PxRect(_surface.Left, _surface.Top,
                _surface.Width, _surface.Height))
            : (_surface, SurfaceRect(_visuals[control]));

    private void DrawAdornments()
    {
        foreach (var adornment in _adornments)
        {
            adornment.Parent?.Controls.Remove(adornment);
            adornment.Dispose();
        }
        _adornments.Clear();
        _frames.Clear();
        _grips.Clear();

        foreach (var control in ExpectedAdornmentControls())
        {
            var (host, rect) = AdornmentPlacement(control);
            // Accent frame: four thin edge panels, front-most in
            // the overlay, so they never cover the control.
            var edges = new List<Panel>();
            foreach (var edge in CanvasOverlay.FrameEdges(rect))
            {
                var panel = new Panel
                {
                    Bounds = new Rectangle(edge.Left, edge.Top,
                        edge.Width, edge.Height),
                    BackColor = Theme.Accent,
                    Tag = "adornment",
                };
                panel.MouseDown += (s, e) =>
                    OnAdornmentMouseDown((Control)s!, e);
                panel.MouseMove += OnMouseMove;
                panel.MouseUp += OnMouseUp;
                host.Controls.Add(panel);
                panel.BringToFront();
                edges.Add(panel);
                _adornments.Add(panel);
            }
            _frames[control] = edges;

            // Resize handles on the primary selection only.
            // Visible square is 9px at 100% DPI (CanvasOverlay);
            // the grabbable zone is much larger — an 18px square
            // around each handle plus an 8px band along every
            // edge — hit-tested in ResizeHitAt, so the resize
            // cursor does not exist only on a fleeting 8px island
            // (2026-12-13 Windows test).
            if (control != _session.PrimarySelection) continue;
            // Docked controls resize by their free edge only
            // (Fill: no handles at all) — DockLayout rules.
            var allowedHandles = control.IsForm
                ? null
                : DockLayout.AllowedResizeHandles(
                    DesignerSession.DockOf(control));
            foreach (var (handle, gripRect) in
                     CanvasOverlay.GripRects(rect, DpiScale)
                         .Where(g => allowedHandles is null ||
                                     allowedHandles.Contains(g.Handle)))
            {
                var grip = new Panel
                {
                    Bounds = new Rectangle(gripRect.Left, gripRect.Top,
                        gripRect.Width, gripRect.Height),
                    BackColor = Theme.Surface,
                    Cursor = HandleCursor(handle),
                    Tag = handle,
                };
                var captured = handle;
                grip.Paint += (_, e) =>
                {
                    var active = captured == _hoverHandle ||
                        (_gesture.IsResizing && captured == _gesture.ResizeHandle);
                    using var fill = new SolidBrush(
                        active ? Theme.Accent : Theme.Surface);
                    e.Graphics.FillRectangle(fill,
                        0, 0, grip.Width, grip.Height);
                    using var pen = new Pen(Theme.Accent);
                    e.Graphics.DrawRectangle(pen, 0, 0,
                        grip.Width - 1, grip.Height - 1);
                };
                grip.MouseDown += (s, e) =>
                    OnHandleMouseDown(control, captured, (Control)s!, e);
                grip.MouseMove += OnMouseMove;
                grip.MouseUp += OnMouseUp;
                host.Controls.Add(grip);
                grip.BringToFront();
                _adornments.Add(grip);
                _grips.Add((control, handle, grip));
            }
        }
    }

    /// <summary>True when the drawn selection frames no longer
    /// match the session selection (e.g. the mouse-down that
    /// started this drag also changed the selection).</summary>
    private bool AdornmentsStale() =>
        !ExpectedAdornmentControls().SetEquals(_frames.Keys);

    /// <summary>Follow the model during a drag without recreating
    /// the adornments (recreating would drop mouse capture).</summary>
    private void RepositionAdornments()
    {
        foreach (var (control, edges) in _frames)
        {
            var (_, rect) = AdornmentPlacement(control);
            var placed = CanvasOverlay.FrameEdges(rect);
            for (var i = 0; i < edges.Count && i < placed.Count; i++)
                edges[i].Bounds = new Rectangle(placed[i].Left,
                    placed[i].Top, placed[i].Width, placed[i].Height);
        }
        foreach (var (control, handle, grip) in _grips)
        {
            var (_, rect) = AdornmentPlacement(control);
            var placed = CanvasOverlay.GripRects(rect, DpiScale)
                .First(g => g.Handle == handle).Rect;
            grip.Bounds = new Rectangle(placed.Left, placed.Top,
                placed.Width, placed.Height);
        }
    }

    private static Cursor HandleCursor(string? handle) =>
        CanvasOverlay.CursorForHandle(handle) switch
        {
            ResizeCursorKind.SizeNWSE => Cursors.SizeNWSE,
            ResizeCursorKind.SizeNESW => Cursors.SizeNESW,
            ResizeCursorKind.SizeNS => Cursors.SizeNS,
            ResizeCursorKind.SizeWE => Cursors.SizeWE,
            _ => Cursors.Default,
        };

    private static bool IsResizeCursor(Cursor? cursor) =>
        cursor is not null &&
        (cursor.Handle == Cursors.SizeNWSE.Handle ||
         cursor.Handle == Cursors.SizeNESW.Handle ||
         cursor.Handle == Cursors.SizeNS.Handle ||
         cursor.Handle == Cursors.SizeWE.Handle);

    // ---- snap guides -------------------------------------------------------

    /// <summary>Show alignment guides when the moving selection's
    /// edges/centers line up with a sibling's (modern designer cue;
    /// grid snap itself is in the session). Guides live in the
    /// overlay layer (the surface), like frames/grips — never
    /// parented into the designed container.</summary>
    private void DrawGuides()
    {
        foreach (var guide in _guides)
        {
            guide.Parent?.Controls.Remove(guide);
            guide.Dispose();
        }
        _guides.Clear();
        var primary = _session.PrimarySelection;
        if ((!_gesture.IsMoving && !_gesture.IsResizing) || primary is null ||
            primary.IsForm ||
            primary.Parent is null ||
            !_visuals.TryGetValue(primary, out var primaryVisual))
            return;
        var moving = SurfaceRect(primaryVisual);
        foreach (var sibling in primary.Parent.Children)
        {
            if (sibling == primary || sibling.IsMenu ||
                _session.IsSelected(sibling) ||
                !_visuals.TryGetValue(sibling, out var siblingVisual) ||
                !IsShown(siblingVisual))
                continue;
            var (xs, ys) = CanvasOverlay.GuidePositions(
                moving, SurfaceRect(siblingVisual));
            foreach (var x in xs) AddGuide(vertical: true, x);
            foreach (var y in ys) AddGuide(vertical: false, y);
        }
    }

    private void AddGuide(bool vertical, int positionPx)
    {
        var guide = new Panel
        {
            BackColor = Theme.Accent,
            // Never eats mouse: guides are recreated on every drag
            // move, and a guide panel under the cursor must not
            // steal hover/tracking from the gesture.
            Enabled = false,
            Bounds = vertical
                ? new Rectangle(positionPx, 0, 1, _surface.Height)
                : new Rectangle(0, positionPx, _surface.Width, 1),
        };
        _surface.Controls.Add(guide);
        guide.BringToFront();
        _guides.Add(guide);
    }

    // ---- mouse gestures ------------------------------------------------------
    //
    // Resize grabbing (2026-12-13 Windows test: "the resize-cursor
    // point passes too fleetingly"): the primary selection can be
    // grabbed by an 18px zone around each handle or an 8px band
    // along any edge (CanvasOverlay.HitTestResize, DPI-scaled,
    // zoom-independent), with the resize cursor shown over that
    // whole area and locked for the drag. Esc cancels a drag or
    // resize and restores the exact start bounds; a live size chip
    // shows W×H while resizing. The form resizes the same way by
    // its surface border.

    private Point ToClientPoint(Control sender, MouseEventArgs e) =>
        _client.PointToClient(sender.PointToScreen(e.Location));

    /// <summary>Resize handle grabbed at this mouse position, or
    /// null. Only the primary selection resizes. Sender rules keep
    /// ordinary clicks intact: a click deep inside another control
    /// (or a child nested in the primary) selects/moves as before;
    /// the band outside the primary's rect acts like the handles
    /// themselves — topmost — even over a sibling.</summary>
    private string? ResizeHitAt(Control sender, MouseEventArgs e,
        out FrmControl? primary)
    {
        primary = _session.PrimarySelection;
        if (primary is null || primary.IsMenu ||
            _session.IsLocked(primary) ||
            CanvasOverlay.IsLayoutOwned(primary.ShortType) ||
            IsTray(primary))
            return null;
        if (!primary.IsForm &&
            (!_visuals.TryGetValue(primary, out var visual) ||
             !IsShown(visual)))
            return null;
        var (host, rect) = AdornmentPlacement(primary);
        var point = host.PointToClient(
            sender.PointToScreen(e.Location));
        var handle = CanvasOverlay.HitTestResize(
            rect, point.X, point.Y, DpiScale);
        if (handle is null) return null;
        // Docked: only the free edge grabs (Fill grabs nothing),
        // so the resize cursor never promises a locked edge.
        if (!primary.IsForm &&
            !DockLayout.AllowedResizeHandles(
                DesignerSession.DockOf(primary)).Contains(handle))
            return null;
        var senderIsAdornment = sender.Tag is string;
        var senderIsPrimary = ReferenceEquals(sender.Tag, primary);
        var outsideRect = point.X < rect.Left || point.X > rect.Right ||
                          point.Y < rect.Top || point.Y > rect.Bottom;
        if (primary.IsForm)
            // Form border only from designer surfaces (header,
            // client, tray, adornments) — a control sitting at the
            // form's edge still gets its own click.
            return sender.Tag is null || senderIsAdornment
                ? handle : null;
        return senderIsAdornment || senderIsPrimary ||
               sender.Tag is null || outsideRect
            ? handle : null;
    }

    private void SnapshotGestureBounds()
    {
        _gestureStartBounds.Clear();
        foreach (var control in _session.Selection)
            if (!control.IsMenu)
                _gestureStartBounds[control] =
                    _session.GetBounds(control);
    }

    private void StartResize(FrmControl control, string handle,
        Control sender, MouseEventArgs e)
    {
        var startPx = ToClientPoint(sender, e);
        if (!_gesture.BeginResize(handle, startPx.X, startPx.Y,
                _session.GetBounds(control)))
            return; // a gesture is already running
        _hoverHandle = handle;
        _gestureSender = sender;
        SnapshotGestureBounds();
        _session.BeginTransaction();
        sender.Capture = true;
        sender.Cursor = HandleCursor(handle); // locked for the drag
        Focus();
        UpdateSizeIndicator();
        InvalidateGrips();
    }

    private void InvalidateGrips()
    {
        foreach (var (_, _, grip) in _grips) grip.Invalidate();
    }

    /// <summary>Live W×H chip near the selection's SE corner while
    /// resizing (overlay layer, like the frames/grips).</summary>
    private void UpdateSizeIndicator()
    {
        var primary = _session.PrimarySelection;
        if (!_gesture.IsResizing || primary is null)
        {
            HideSizeIndicator();
            return;
        }
        var (host, rect) = AdornmentPlacement(primary);
        _sizeIndicator ??= new Label
        {
            AutoSize = true,
            BackColor = Theme.Text,
            ForeColor = Color.White,
            Font = Theme.UiSmall,
            Padding = new Padding(6, 3, 6, 3),
            Enabled = false, // never eats mouse during the drag
        };
        if (_sizeIndicator.Parent != host)
        {
            _sizeIndicator.Parent?.Controls.Remove(_sizeIndicator);
            host.Controls.Add(_sizeIndicator);
        }
        var bounds = _session.GetBounds(primary);
        _sizeIndicator.Text = CanvasGeometry.SizeIndicatorText(
            bounds.Width, bounds.Height);
        var x = Math.Clamp(rect.Right + 10, 0,
            Math.Max(0, host.ClientSize.Width - _sizeIndicator.Width));
        var y = Math.Clamp(rect.Bottom + 10, 0,
            Math.Max(0, host.ClientSize.Height - _sizeIndicator.Height));
        _sizeIndicator.Location = new Point(x, y);
        _sizeIndicator.BringToFront();
        _sizeIndicator.Visible = true;
    }

    private void HideSizeIndicator()
    {
        if (_sizeIndicator is null) return;
        _sizeIndicator.Parent?.Controls.Remove(_sizeIndicator);
        _sizeIndicator.Dispose();
        _sizeIndicator = null;
    }

    private void OnAdornmentMouseDown(Control sender, MouseEventArgs e)
    {
        if (e.Button == MouseButtons.Right)
        {
            if (_session.PrimarySelection is { } selected)
                ShowDesignerContextMenu(selected,
                    _visuals.GetValueOrDefault(selected));
            return;
        }
        if (e.Button != MouseButtons.Left) return;
        if (ResizeHitAt(sender, e, out var primary) is { } handle &&
            primary is not null)
            StartResize(primary, handle, sender, e);
    }

    private void OnControlMouseDown(FrmControl control, MouseEventArgs e,
        Control sender)
    {
        if (e.Button == MouseButtons.Right)
        {
            // Right-click: designer popup menu (selection inside).
            // Foreign child windows reach the same menu through
            // the message filter.
            ShowDesignerContextMenu(control, sender);
            return;
        }
        if (e.Button != MouseButtons.Left) return;
        var additive = (ModifierKeys & Keys.Control) != 0;
        if (additive)
        {
            _session.ToggleSelect(control);
            return;
        }
        // Grabbing the primary selection's edge/handle band resizes
        // it, even when the band overlaps this (sibling) control.
        if (ResizeHitAt(sender, e, out var primary) is { } handle &&
            primary is not null)
        {
            StartResize(primary, handle, sender, e);
            return;
        }
        // Gesture state FIRST, selection second. Selecting raises
        // Changed; with the move gesture already begun,
        // OnSessionChanged
        // takes the mid-gesture path instead of Rebuild()-ing the
        // canvas and destroying the visual under the mouse (which
        // also orphaned sender.Capture, lost the MouseUp, and left
        // the control following the mouse afterwards).
        if (control.IsMenu)
        {
            // Menus have no position to drag; selecting is enough
            // (and must not drag the rest of the selection).
            _session.Select(control);
            return;
        }
        if (_session.IsLocked(control) ||
            !DockLayout.CanDragMove(DesignerSession.DockOf(control)))
        {
            // Locked/docked controls are not drag-moved: clicking
            // selects only (unlock / re-dock via menu/inspector).
            // The free-edge resize band was handled above.
            _session.Select(control);
            Focus();
            return;
        }
        var startPx = ToClientPoint(sender, e);
        if (!_gesture.BeginMove(startPx.X, startPx.Y,
                _session.GetBounds(control)))
            return; // a gesture is already running
        _gestureSender = sender;
        _session.BeginTransaction();
        sender.Capture = true;
        Focus();
        if (!_session.IsSelected(control))
            _session.Select(control);
        // Drag math is relative to the PRIMARY selection (the one
        // MoveSelection snaps), which is not necessarily the
        // clicked control in a multi-selection.
        _gesture.AnchorStartBounds(_session.GetBounds(
            _session.PrimarySelection ?? control));
        SnapshotGestureBounds();
    }

    private void OnSurfaceMouseDown(Control sender, MouseEventArgs e,
        FrmControl root, bool rubberBand)
    {
        if (e.Button == MouseButtons.Right)
        {
            ShowDesignerContextMenu(root, null);
            return;
        }
        if (e.Button != MouseButtons.Left) return;
        // The selection's edge band (form border included) resizes
        // from the header/client/tray too, not just from handles.
        if (ResizeHitAt(sender, e, out var primary) is { } handle &&
            primary is not null)
        {
            StartResize(primary, handle, sender, e);
            return;
        }
        if (!rubberBand)
        {
            _session.Select(root);
            Focus();
            return;
        }
        // Rubber-band multi-select starts on the client area.
        // Same ordering rule as control drag: gesture flag before
        // Select, so the canvas is not rebuilt under the mouse.
        if (!_gesture.BeginRubberBand(e.Location.X, e.Location.Y))
            return; // a gesture is already running
        _gestureSender = sender;
        _session.Select(root);
        _rubberPanel = new Panel
        {
            BackColor = Theme.AccentSoft,
            BorderStyle = BorderStyle.FixedSingle,
            Bounds = new Rectangle(e.Location, Size.Empty),
        };
        _client.Controls.Add(_rubberPanel);
        _rubberPanel.BringToFront();
        _client.Capture = true;
        Focus();
    }

    private void OnHandleMouseDown(FrmControl control, string handle,
        Control sender, MouseEventArgs e)
    {
        if (e.Button == MouseButtons.Right)
        {
            ShowDesignerContextMenu(control,
                _visuals.GetValueOrDefault(control));
            return;
        }
        if (e.Button != MouseButtons.Left) return;
        StartResize(control, handle, sender, e);
    }

    /// <summary>Hover feedback: resize cursor over the whole
    /// handle zone / edge band, grip highlight, and clearing the
    /// resize cursor when leaving the band (without clobbering
    /// cursors other controls set deliberately, e.g. menu Hand).</summary>
    private void UpdateHover(Control sender, MouseEventArgs e)
    {
        var handle = ResizeHitAt(sender, e, out _);
        if (handle != _hoverHandle)
        {
            _hoverHandle = handle;
            InvalidateGrips();
        }
        if (handle is not null)
            sender.Cursor = HandleCursor(handle);
        else if (sender.Tag is FrmControl control &&
                 !control.IsForm && !control.IsMenu &&
                 !CanvasOverlay.IsLayoutOwned(control.ShortType) &&
                 !_session.IsLocked(control) &&
                 DockLayout.CanDragMove(
                     DesignerSession.DockOf(control)))
            // Movable control interior, selected or not: drag
            // anywhere inside to move it (unselected: the same
            // gesture selects first) — same affordance and move
            // cross for standard, custom, and OCX controls,
            // whatever their window shape. The message filter
            // owns WM_SETCURSOR over the control area, so an
            // OCX cannot replace this with its own cursor.
            sender.Cursor = Cursors.SizeAll;
        else if (IsResizeCursor(sender.Cursor) ||
                 sender.Cursor.Handle == Cursors.SizeAll.Handle)
            sender.Cursor = Cursors.Default;
    }

    private void OnMouseMove(object? sender, MouseEventArgs e)
    {
        if (sender is not Control control) return;
        if (!_gesture.IsActive)
        {
            UpdateHover(control, e);
            return;
        }
        // Gesture tracking normally arrives through the message
        // filter (screen position, any target window); a move
        // delivered to a handler anyway takes the same path.
        HandleGestureMove(ToClientPoint(control, e), e.Button);
    }

    /// <summary>One gesture move, in form-client pixels — the
    /// single tracking path for standard, custom, and OCX-hosted
    /// controls. The message filter feeds it from the screen
    /// mouse position while a gesture runs, so tracking does not
    /// depend on which window (visual, foreign OCX child,
    /// adornment) the move was aimed at or on mouse capture.</summary>
    private void HandleGestureMove(Point clientPoint,
        MouseButtons buttons)
    {
        if (!_gesture.IsActive) return;
        // A move with no button pressed means the MouseUp was lost
        // (capture dropped): end the gesture instead of letting
        // the control follow the mouse around the form.
        if (buttons != MouseButtons.Left)
        {
            FinishGesture();
            return;
        }
        if (_gesture.IsRubberBand && _rubberPanel is not null)
        {
            _rubberPanel.Bounds = Rectangle.FromLTRB(
                Math.Min(_gesture.StartPx.X, clientPoint.X),
                Math.Min(_gesture.StartPx.Y, clientPoint.Y),
                Math.Max(_gesture.StartPx.X, clientPoint.X),
                Math.Max(_gesture.StartPx.Y, clientPoint.Y));
            return;
        }
        if (!_gesture.IsMoving && !_gesture.IsResizing) return;
        var (deltaLeft, deltaTop) = CanvasGeometry.DragDeltaTwips(
            _gesture.StartPx.X, _gesture.StartPx.Y,
            clientPoint.X, clientPoint.Y, _zoom);
        var primary = _session.PrimarySelection;
        if (primary is null) return;

        if (_gesture.IsMoving)
        {
            Cursor.Current = Cursors.SizeAll;
            // Move relative to the drag start (not incrementally), so
            // grid snap does not accumulate rounding drift. Zero
            // mouse movement is a zero delta: a plain click to
            // select never moves the control.
            if (deltaLeft == 0 && deltaTop == 0) return;
            var target = CanvasGeometry.MovedBounds(
                _gesture.StartBounds, deltaLeft, deltaTop);
            var current = _session.GetBounds(primary);
            _session.MoveSelection(
                target.Left - current.Left,
                target.Top - current.Top);
        }
        else if (_gesture.IsResizing)
        {
            // Cursor stays locked to the handle for the whole drag,
            // wherever the mouse wanders.
            Cursor.Current = HandleCursor(_gesture.ResizeHandle);
            var min = Math.Max(1, _session.GridTwips);
            var b = CanvasGeometry.ResizedBoundsClamped(
                _gesture.StartBounds, _gesture.ResizeHandle, deltaLeft, deltaTop,
                min, min);
            if (primary.IsForm)
                _session.SetBounds(primary, 0, 0, b.Width, b.Height);
            else
                _session.SetBounds(primary, b.Left, b.Top,
                    b.Width, b.Height);
            UpdateSizeIndicator();
        }
    }

    private void OnMouseUp(object? sender, MouseEventArgs e)
    {
        FinishGesture();
    }

    /// <summary>Esc during a drag/resize/rubber-band cancels it:
    /// original bounds restored exactly, no undo step left.</summary>
    protected override bool ProcessCmdKey(ref Message msg,
        Keys keyData)
    {
        if (keyData == Keys.Escape &&
            _gesture.IsActive)
        {
            CancelGesture();
            return true;
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    private void CancelGesture()
    {
        if (_gesture.IsRubberBand)
        {
            _gesture.Cancel();
            if (_rubberPanel is not null)
            {
                _client.Controls.Remove(_rubberPanel);
                _rubberPanel.Dispose();
                _rubberPanel = null;
            }
            if (_gestureSender is { } rubberSender)
                rubberSender.Capture = false;
            _gestureSender = null;
            return;
        }
        if (!_gesture.IsMoving && !_gesture.IsResizing) return;
        _gesture.Cancel();
        // Restore inside the transaction (no extra undo entries),
        // then drop the transaction's snapshot.
        _restoringGesture = true;
        try
        {
            foreach (var (control, bounds) in _gestureStartBounds)
                _session.SetBounds(control,
                    control.IsForm ? 0 : bounds.Left,
                    control.IsForm ? 0 : bounds.Top,
                    bounds.Width, bounds.Height, snap: false);
            _session.CancelTransaction();
        }
        finally { _restoringGesture = false; }
        _gestureStartBounds.Clear();
        HideSizeIndicator();
        ResetGestureCursor();
        Rebuild();
    }

    private void ResetGestureCursor()
    {
        if (_gestureSender is { } sender)
        {
            // Explicit release: an intercepted mouse-up is
            // swallowed, so don't rely on the system dropping
            // capture for us.
            sender.Capture = false;
            if (IsResizeCursor(sender.Cursor) ||
                sender.Cursor.Handle == Cursors.SizeAll.Handle)
                sender.Cursor = Cursors.Default;
        }
        _gestureSender = null;
        _hoverHandle = null;
    }

    /// <summary>End any in-progress gesture (MouseUp, or a
    /// button-less MouseMove after a lost MouseUp). Always clears
    /// the gesture flags so no drag can get stuck on.</summary>
    private void FinishGesture()
    {
        if (_gesture.IsRubberBand)
        {
            _gesture.Finish();
            if (_rubberPanel is not null)
            {
                var band = _rubberPanel.Bounds;
                _client.Controls.Remove(_rubberPanel);
                _rubberPanel.Dispose();
                _rubberPanel = null;
                if (band.Width > 4 && band.Height > 4)
                {
                    var hits = _session.Document.Root.Children
                        .Where(c => !c.IsMenu &&
                            _visuals.TryGetValue(c, out var v) &&
                            band.IntersectsWith(v.Bounds))
                        .ToList();
                    if (hits.Count > 0)
                    {
                        _session.Select(hits[0]);
                        foreach (var hit in hits.Skip(1))
                            _session.Select(hit, additive: true);
                    }
                }
            }
            if (_gestureSender is { } rubberSender)
                rubberSender.Capture = false;
            _gestureSender = null;
            return;
        }
        if (_gesture.IsMoving || _gesture.IsResizing)
        {
            _gesture.Finish();
            _gestureStartBounds.Clear();
            HideSizeIndicator();
            ResetGestureCursor();
            _session.EndTransaction();
            Rebuild();
        }
    }

    private void RequestDefaultHandler(FrmControl control)
    {
        var defaultEvent = _session.EventDescriptorsFor(control)
            .FirstOrDefault(e => e.IsDefault)
            ?? _session.EventDescriptorsFor(control).FirstOrDefault();
        if (defaultEvent is not null)
            HandlerRequested?.Invoke(control, defaultEvent.Name);
    }

    // ---- palette drop ---------------------------------------------------------

    private void OnPaletteDrop(object? sender, DragEventArgs e)
    {
        if (e.Data?.GetData(typeof(PaletteItem)) is not PaletteItem item)
            return;
        var clientPoint = _client.PointToClient(new Point(e.X, e.Y));
        // Drop into the innermost container under the cursor, else
        // the form. Position is centered on the cursor in the
        // parent's twip coordinates (CanvasGeometry, tested).
        var parent = _session.Document.Root;
        var origin = Point.Empty;
        var bestArea = long.MaxValue;
        foreach (var candidate in _session.Document.AllControls()
                     .Where(ControlCatalog.IsContainer))
        {
            if (!_visuals.TryGetValue(candidate, out var visual)) continue;
            var candidateOrigin = _client.PointToClient(
                visual.PointToScreen(Point.Empty));
            var rect = new Rectangle(candidateOrigin, visual.Size);
            var area = (long)rect.Width * rect.Height;
            if (rect.Contains(clientPoint) && area < bestArea)
            {
                bestArea = area;
                parent = candidate;
                origin = candidateOrigin;
            }
        }
        // Dropped on a TabControl's header strip (outside every
        // TabPage rect): the parent is its selected page, never
        // the TabControl itself — it accepts TabPages only.
        if (parent.IsForm)
        {
            foreach (var tabs in _session.Document.AllControls()
                         .Where(c => c.ShortType == "TabControl"))
            {
                if (!_visuals.TryGetValue(tabs, out var tabsVisual) ||
                    tabsVisual is not TabControl tabControl)
                    continue;
                var tabsOrigin = _client.PointToClient(
                    tabsVisual.PointToScreen(Point.Empty));
                if (!new Rectangle(tabsOrigin, tabsVisual.Size)
                        .Contains(clientPoint))
                    continue;
                if (tabControl.SelectedTab?.Tag is FrmControl page &&
                    _visuals.TryGetValue(page, out var pageVisual))
                {
                    parent = page;
                    origin = _client.PointToClient(
                        pageVisual.PointToScreen(Point.Empty));
                }
                break;
            }
        }
        if (item.ShortType == "Menu" ||
            item.ShortType is "TabPage" or "ToolStripButton" or
                "ToolStripStatusLabel" ||
            ControlCatalog.IsNonVisual(
                new FrmControl(item.TypeName, item.NameBase)))
            _session.AddControl(item);
        else
        {
            var (left, top) = CanvasGeometry.DropPositionTwips(
                clientPoint.X, clientPoint.Y, origin.X, origin.Y,
                item.DefaultWidth, item.DefaultHeight, _zoom);
            _session.AddControl(item, parent, left, top);
        }
    }
}
