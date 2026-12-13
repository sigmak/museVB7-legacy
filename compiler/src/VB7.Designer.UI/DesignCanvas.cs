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
        CanvasGeometry.TwipsToPx(twips, _zoom);

    private void OnSessionChanged()
    {
        if (_dragging || _resizing || _rubberBand)
        {
            // Mid-gesture: don't destroy the control under the mouse
            // (Rebuild would drop mouse capture and the MouseUp,
            // leaving _dragging stuck on so the control then follows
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
            .Where(ControlCatalog.IsNonVisual).ToList();
        var trayH = trayControls.Count > 0 ? 84 : 0;

        _surface = new Panel
        {
            Location = new Point(28, 28),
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
            _surface.Controls.Add(_tray);
        }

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
            if (ControlCatalog.IsNonVisual(child))
            {
                var trayVisual = CreateVisual(child);
                _visuals[child] = trayVisual;
                _tray.Controls.Add(trayVisual);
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
        visual.Tag = control;
        visual.Font = FontFrom(control) ?? Theme.Ui;
        ApplyDesignProperties(control, visual);
        var bounds = _session.GetBounds(control);
        visual.Bounds = ControlCatalog.IsNonVisual(control)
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
            case Panel placeholder: // Timer / tray component
                placeholder.BorderStyle = BorderStyle.FixedSingle;
                placeholder.BackColor = Theme.AccentSoft;
                var placeholderLabel = new Label
                {
                    Text = ControlCatalog.IsNonVisual(control)
                        ? control.Name + "\n" + control.ShortType
                        : control.Name,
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
            if (control.ShortType is "TabPage" or "SplitterPanel")
                continue; // parent layout owns these bounds
            if (visual is ToolStrip or StatusStrip &&
                visual.Dock != DockStyle.None)
                continue;
            var bounds = _session.GetBounds(control);
            visual.Bounds = ControlCatalog.IsNonVisual(control)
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
                host.Controls.Add(panel);
                panel.BringToFront();
                edges.Add(panel);
                _adornments.Add(panel);
            }
            _frames[control] = edges;

            // Resize handles on the primary selection only.
            if (control != _session.PrimarySelection) continue;
            foreach (var (handle, x, y) in CanvasOverlay.GripPoints(rect))
            {
                var grip = new Panel
                {
                    Bounds = new Rectangle(x - 4, y - 4, 8, 8),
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
            var point = CanvasOverlay.GripPoints(rect)
                .First(g => g.Handle == handle);
            grip.Location = new Point(point.X - 4, point.Y - 4);
        }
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
        if (!_dragging || primary is null || primary.IsForm ||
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
            Bounds = vertical
                ? new Rectangle(positionPx, 0, 1, _surface.Height)
                : new Rectangle(0, positionPx, _surface.Width, 1),
        };
        _surface.Controls.Add(guide);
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
        // Gesture state FIRST, selection second. Selecting raises
        // Changed; with _dragging already set, OnSessionChanged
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
        _dragging = true;
        _dragStartPx = ToClientPoint(sender, e);
        _session.BeginTransaction();
        sender.Capture = true;
        if (!_session.IsSelected(control))
            _session.Select(control);
        // Drag math is relative to the PRIMARY selection (the one
        // MoveSelection snaps), which is not necessarily the
        // clicked control in a multi-selection.
        _dragStartBounds = _session.GetBounds(
            _session.PrimarySelection ?? control);
    }

    private void OnSurfaceMouseDown(MouseEventArgs e, FrmControl root,
        bool rubberBand)
    {
        if (e.Button != MouseButtons.Left) return;
        if (!rubberBand)
        {
            _session.Select(root);
            return;
        }
        // Rubber-band multi-select starts on the client area.
        // Same ordering rule as control drag: gesture flag before
        // Select, so the canvas is not rebuilt under the mouse.
        _rubberBand = true;
        _dragStartPx = e.Location;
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
        // A move with no button pressed means the MouseUp was lost
        // (capture dropped): end the gesture instead of letting
        // the control follow the mouse around the form.
        if ((_dragging || _resizing || _rubberBand) &&
            e.Button != MouseButtons.Left)
        {
            FinishGesture();
            return;
        }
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
        var (deltaLeft, deltaTop) = CanvasGeometry.DragDeltaTwips(
            _dragStartPx.X, _dragStartPx.Y, now.X, now.Y, _zoom);
        var primary = _session.PrimarySelection;
        if (primary is null) return;

        if (_dragging)
        {
            // Move relative to the drag start (not incrementally), so
            // grid snap does not accumulate rounding drift. Zero
            // mouse movement is a zero delta: a plain click to
            // select never moves the control.
            if (deltaLeft == 0 && deltaTop == 0) return;
            var target = CanvasGeometry.MovedBounds(
                _dragStartBounds, deltaLeft, deltaTop);
            var current = _session.GetBounds(primary);
            _session.MoveSelection(
                target.Left - current.Left,
                target.Top - current.Top);
        }
        else if (_resizing)
        {
            var b = CanvasGeometry.ResizedBounds(
                _dragStartBounds, _resizeHandle, deltaLeft, deltaTop);
            if (primary.IsForm)
                _session.SetBounds(primary, 0, 0, b.Width, b.Height);
            else
                _session.SetBounds(primary, b.Left, b.Top,
                    b.Width, b.Height);
        }
    }

    private void OnMouseUp(object? sender, MouseEventArgs e)
    {
        FinishGesture();
    }

    /// <summary>End any in-progress gesture (MouseUp, or a
    /// button-less MouseMove after a lost MouseUp). Always clears
    /// the gesture flags so no drag can get stuck on.</summary>
    private void FinishGesture()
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
