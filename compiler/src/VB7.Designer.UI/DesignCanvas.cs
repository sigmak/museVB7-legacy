using VB7.Compiler;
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
// ---------------------------------------------------------------------

public sealed class DesignCanvas : Panel
{
    private DesignerSession _session;
    private double _zoom = 1.0;
    private Panel _surface = new();
    private Panel _header = new();
    private Panel _menuBar = new();
    private Panel _client = new();
    private readonly Dictionary<FrmControl, Control> _visuals = new();
    private readonly List<Control> _adornments = new();
    private readonly Dictionary<FrmControl, Panel> _frames = new();
    private readonly List<(FrmControl Control, string Handle, Panel Grip)>
        _grips = new();
    private readonly List<Panel> _guides = new();

    // Drag state.
    private bool _dragging;
    private bool _resizing;
    private bool _rubberBand;
    private Point _dragStartPx;          // in client coordinates
    private TwipRect _dragStartBounds;    // primary control, twips
    private string _resizeHandle = "";    // "nw","n","ne","e","se","s","sw","w"
    private Panel? _rubberPanel;

    /// <summary>Double-click on a control: create/open its default
    /// event handler (MainForm shows the code).</summary>
    public event Action<FrmControl, string>? HandlerRequested;

    public DesignCanvas(DesignerSession session)
    {
        _session = session;
        AutoScroll = true;
        BackColor = Theme.Background;
        AllowDrop = true;
        _session.Changed += OnSessionChanged;
        DragEnter += (_, e) =>
            e.Effect = e.Data?.GetDataPresent(typeof(PaletteItem)) == true
                ? DragDropEffects.Copy : DragDropEffects.None;
        DragDrop += OnPaletteDrop;
        Rebuild();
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
        (int)Math.Round(twips / 15.0 * _zoom);
    private int PxToTwips(int px) =>
        (int)Math.Round(px * 15.0 / _zoom);

    private void OnSessionChanged()
    {
        if (_dragging || _resizing)
        {
            // Mid-gesture: don't destroy the control under the mouse;
            // just follow the model and redraw adornments/guides.
            SyncVisualPositions();
            RepositionAdornments();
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

        _surface = new Panel
        {
            Location = new Point(28, 28),
            Size = new Size(clientW + 2, 30 + menuH + clientH + 1),
            BackColor = Theme.Surface,
            BorderStyle = BorderStyle.FixedSingle,
        };
        _header = new Panel
        {
            Location = new Point(0, 0),
            Size = new Size(clientW + 2, 30),
            BackColor = Theme.Accent,
        };
        var title = new Label
        {
            Text = root.GetString("Caption") ?? root.Name,
            ForeColor = Color.White,
            Font = Theme.UiBold,
            AutoSize = false,
            Location = new Point(10, 6),
            Size = new Size(Math.Max(40, clientW - 90), 18),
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
        _header.Controls.Add(title);
        _header.Controls.Add(windowButtons);
        _header.MouseDown += (_, e) => OnSurfaceMouseDown(e, root, rubberBand: false);
        title.MouseDown += (_, e) => OnSurfaceMouseDown(e, root, rubberBand: false);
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
        };
        _client.Paint += PaintDotGrid;
        _client.MouseDown += (_, e) => OnSurfaceMouseDown(e, root, rubberBand: true);
        _client.MouseMove += OnMouseMove;
        _client.MouseUp += OnMouseUp;
        _client.DoubleClick += (_, _) =>
        {
            if (_session.PrimarySelection == root)
                RequestDefaultHandler(root);
        };
        _surface.Controls.Add(_client);

        AddVisuals(root, _client);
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
            var visual = CreateVisual(child);
            _visuals[child] = visual;
            parentVisual.Controls.Add(visual);
            if (ControlCatalog.IsContainer(child))
                AddVisuals(child, visual);
        }
    }

    private Control CreateVisual(FrmControl control)
    {
        Control visual = control.ShortType switch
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
            _ => new Panel(), // Timer placeholder + anything unknown
        };
        visual.Tag = control;
        visual.Font = FontFrom(control) ?? Theme.Ui;
        ApplyDesignProperties(control, visual);
        var bounds = _session.GetBounds(control);
        visual.Bounds = new Rectangle(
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
            case Panel placeholder: // Timer
                placeholder.BorderStyle = BorderStyle.FixedSingle;
                placeholder.BackColor = Theme.AccentSoft;
                var placeholderLabel = new Label
                {
                    Text = control.Name,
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
        if (visual is not Panel)
        {
            if (control.GetInt("BackColor") is { } back)
                visual.BackColor = VbConvert.FromOle(back);
            if (control.GetInt("ForeColor") is { } fore)
                visual.ForeColor = VbConvert.FromOle(fore);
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
            var bounds = _session.GetBounds(control);
            visual.Bounds = new Rectangle(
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
            30 + menuH + _client.Height + 1);
        _header.Width = _client.Width + 2;
    }

    // ---- selection adornments --------------------------------------------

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

        foreach (var control in _session.Selection)
        {
            if (control.IsMenu) continue;
            var host = control.IsForm ? _surface
                : _visuals.TryGetValue(control, out var v) ? v.Parent
                : null;
            if (host is null) continue;
            var rect = control.IsForm
                ? new Rectangle(0, 0, _surface.Width, _surface.Height)
                : _visuals[control].Bounds;
            // Accent frame just outside the control.
            var frame = new Panel
            {
                Bounds = Rectangle.Inflate(rect, 2, 2),
                BackColor = Theme.Accent,
                Tag = "adornment",
            };
            host.Controls.Add(frame);
            frame.SendToBack();
            if (!control.IsForm && _visuals.TryGetValue(control, out var visual))
                visual.BringToFront();
            _adornments.Add(frame);
            _frames[control] = frame;

            // Resize handles on the primary selection only.
            if (control != _session.PrimarySelection) continue;
            foreach (var (handle, point) in HandlePoints(rect))
            {
                var grip = new Panel
                {
                    Bounds = new Rectangle(point.X - 4, point.Y - 4, 8, 8),
                    BackColor = Theme.Surface,
                    BorderStyle = BorderStyle.FixedSingle,
                    Cursor = HandleCursor(handle),
                    Tag = handle,
                };
                grip.Paint += (_, e) =>
                {
                    using var pen = new Pen(Theme.Accent);
                    e.Graphics.DrawRectangle(pen, 0, 0, 7, 7);
                };
                var captured = handle;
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

    /// <summary>Follow the model during a drag without recreating
    /// the adornments (recreating would drop mouse capture).</summary>
    private void RepositionAdornments()
    {
        foreach (var (control, frame) in _frames)
        {
            var rect = control.IsForm
                ? new Rectangle(0, 0, _surface.Width, _surface.Height)
                : _visuals.TryGetValue(control, out var v) ? v.Bounds
                : frame.Bounds;
            frame.Bounds = Rectangle.Inflate(rect, 2, 2);
        }
        foreach (var (control, handle, grip) in _grips)
        {
            var rect = control.IsForm
                ? new Rectangle(0, 0, _surface.Width, _surface.Height)
                : _visuals.TryGetValue(control, out var v) ? v.Bounds
                : grip.Bounds;
            var point = HandlePoints(rect)
                .First(h => h.Item1 == handle).Item2;
            grip.Location = new Point(point.X - 4, point.Y - 4);
        }
    }

    private static IEnumerable<(string, Point)> HandlePoints(Rectangle r)
    {
        yield return ("nw", new Point(r.Left, r.Top));
        yield return ("n", new Point(r.Left + r.Width / 2, r.Top));
        yield return ("ne", new Point(r.Right, r.Top));
        yield return ("e", new Point(r.Right, r.Top + r.Height / 2));
        yield return ("se", new Point(r.Right, r.Bottom));
        yield return ("s", new Point(r.Left + r.Width / 2, r.Bottom));
        yield return ("sw", new Point(r.Left, r.Bottom));
        yield return ("w", new Point(r.Left, r.Top + r.Height / 2));
    }

    private static Cursor HandleCursor(string handle) => handle switch
    {
        "nw" or "se" => Cursors.SizeNWSE,
        "ne" or "sw" => Cursors.SizeNESW,
        "n" or "s" => Cursors.SizeNS,
        _ => Cursors.SizeWE,
    };

    // ---- snap guides -------------------------------------------------------

    /// <summary>Show alignment guides when the moving selection's
    /// edges/centers line up with a sibling's (modern designer cue;
    /// grid snap itself is in the session).</summary>
    private void DrawGuides()
    {
        foreach (var guide in _guides)
        {
            guide.Parent?.Controls.Remove(guide);
            guide.Dispose();
        }
        _guides.Clear();
        var primary = _session.PrimarySelection;
        if (!_dragging || primary is null || primary.IsForm ||
            primary.Parent is null)
            return;
        var moving = _session.GetBounds(primary);
        var host = _visuals.TryGetValue(primary, out var v) ? v.Parent : null;
        if (host is null) return;
        var offsetX = primary.Parent.IsForm ? 0 : 0;
        _ = offsetX;
        foreach (var sibling in primary.Parent.Children)
        {
            if (sibling == primary || sibling.IsMenu ||
                _session.IsSelected(sibling))
                continue;
            var other = _session.GetBounds(sibling);
            foreach (var x in new[] { other.Left, other.Left + other.Width / 2, other.Right })
                if (x == moving.Left || x == moving.Left + moving.Width / 2 ||
                    x == moving.Right)
                    AddGuide(host, vertical: true, TwipsToPx(x));
            foreach (var y in new[] { other.Top, other.Top + other.Height / 2, other.Bottom })
                if (y == moving.Top || y == moving.Top + moving.Height / 2 ||
                    y == moving.Bottom)
                    AddGuide(host, vertical: false, TwipsToPx(y));
        }
    }

    private void AddGuide(Control host, bool vertical, int positionPx)
    {
        var guide = new Panel
        {
            BackColor = Theme.Accent,
            Bounds = vertical
                ? new Rectangle(positionPx, 0, 1, host.Height)
                : new Rectangle(0, positionPx, host.Width, 1),
        };
        host.Controls.Add(guide);
        guide.BringToFront();
        _guides.Add(guide);
    }

    // ---- mouse gestures ------------------------------------------------------

    private Point ToClientPoint(Control sender, MouseEventArgs e) =>
        _client.PointToClient(sender.PointToScreen(e.Location));

    private void OnControlMouseDown(FrmControl control, MouseEventArgs e,
        Control sender)
    {
        if (e.Button != MouseButtons.Left) return;
        var additive = (ModifierKeys & Keys.Control) != 0;
        if (additive)
        {
            _session.ToggleSelect(control);
            return;
        }
        if (!_session.IsSelected(control))
            _session.Select(control);
        _dragging = true;
        _dragStartPx = ToClientPoint(sender, e);
        _dragStartBounds = _session.GetBounds(control);
        _session.BeginTransaction();
        sender.Capture = true;
    }

    private void OnSurfaceMouseDown(MouseEventArgs e, FrmControl root,
        bool rubberBand)
    {
        if (e.Button != MouseButtons.Left) return;
        _session.Select(root);
        if (!rubberBand) return;
        // Rubber-band multi-select starts on the client area.
        _rubberBand = true;
        _dragStartPx = e.Location;
        _rubberPanel = new Panel
        {
            BackColor = Theme.AccentSoft,
            BorderStyle = BorderStyle.FixedSingle,
            Bounds = new Rectangle(e.Location, Size.Empty),
        };
        _client.Controls.Add(_rubberPanel);
        _rubberPanel.BringToFront();
        _client.Capture = true;
    }

    private void OnHandleMouseDown(FrmControl control, string handle,
        Control sender, MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left) return;
        _resizing = true;
        _resizeHandle = handle;
        _dragStartPx = ToClientPoint(sender, e);
        _dragStartBounds = _session.GetBounds(control);
        _session.BeginTransaction();
        sender.Capture = true;
    }

    private void OnMouseMove(object? sender, MouseEventArgs e)
    {
        if (_rubberBand && _rubberPanel is not null)
        {
            var rect = Rectangle.FromLTRB(
                Math.Min(_dragStartPx.X, e.Location.X),
                Math.Min(_dragStartPx.Y, e.Location.Y),
                Math.Max(_dragStartPx.X, e.Location.X),
                Math.Max(_dragStartPx.Y, e.Location.Y));
            _rubberPanel.Bounds = rect;
            return;
        }
        if (!_dragging && !_resizing) return;
        if (sender is not Control control) return;
        var now = ToClientPoint(control, e);
        var deltaLeft = PxToTwips(now.X - _dragStartPx.X);
        var deltaTop = PxToTwips(now.Y - _dragStartPx.Y);
        var primary = _session.PrimarySelection;
        if (primary is null) return;

        if (_dragging)
        {
            // Move relative to the drag start (not incrementally), so
            // grid snap does not accumulate rounding drift.
            var current = _session.GetBounds(primary);
            _session.MoveSelection(
                _dragStartBounds.Left + deltaLeft - current.Left,
                _dragStartBounds.Top + deltaTop - current.Top);
        }
        else if (_resizing)
        {
            var b = _dragStartBounds;
            var (left, top, width, height) =
                (b.Left, b.Top, b.Width, b.Height);
            if (_resizeHandle.Contains('e')) width = b.Width + deltaLeft;
            if (_resizeHandle.Contains('s')) height = b.Height + deltaTop;
            if (_resizeHandle.Contains('w'))
            {
                left = b.Left + deltaLeft;
                width = b.Width - deltaLeft;
            }
            if (_resizeHandle.Contains('n'))
            {
                top = b.Top + deltaTop;
                height = b.Height - deltaTop;
            }
            if (primary.IsForm)
                _session.SetBounds(primary, 0, 0, width, height);
            else
                _session.SetBounds(primary, left, top, width, height);
        }
    }

    private void OnMouseUp(object? sender, MouseEventArgs e)
    {
        if (_rubberBand)
        {
            _rubberBand = false;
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
            return;
        }
        if (_dragging || _resizing)
        {
            _dragging = _resizing = false;
            _session.EndTransaction();
            Rebuild();
        }
    }

    private void RequestDefaultHandler(FrmControl control)
    {
        var defaultEvent = ControlCatalog.EventsFor(control.ShortType)
            .FirstOrDefault(e => e.IsDefault)
            ?? ControlCatalog.EventsFor(control.ShortType).FirstOrDefault();
        if (defaultEvent is not null)
            HandlerRequested?.Invoke(control, defaultEvent.Name);
    }

    // ---- palette drop ---------------------------------------------------------

    private void OnPaletteDrop(object? sender, DragEventArgs e)
    {
        if (e.Data?.GetData(typeof(PaletteItem)) is not PaletteItem item)
            return;
        var clientPoint = _client.PointToClient(new Point(e.X, e.Y));
        // Drop into the container under the cursor, else the form.
        var parent = _session.Document.Root;
        var left = PxToTwips(clientPoint.X);
        var top = PxToTwips(clientPoint.Y);
        foreach (var candidate in _session.Document.AllControls()
                     .Where(ControlCatalog.IsContainer))
        {
            if (!_visuals.TryGetValue(candidate, out var visual)) continue;
            var origin = _client.PointToClient(
                visual.PointToScreen(Point.Empty));
            var rect = new Rectangle(origin, visual.Size);
            if (rect.Contains(clientPoint))
            {
                parent = candidate;
                left = PxToTwips(clientPoint.X - origin.X);
                top = PxToTwips(clientPoint.Y - origin.Y);
            }
        }
        if (item.ShortType == "Menu")
            _session.AddControl(item);
        else
            _session.AddControl(item, parent,
                left - item.DefaultWidth / 2, top - item.DefaultHeight / 2);
    }
}
