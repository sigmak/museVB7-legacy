namespace VB7.Designer;

// ---------------------------------------------------------------------
// Delphi-style grouped component palette (phase 3B; extracted from
// VB7.Designer MainForm.BuildPalette in phase 4 so the standalone
// designer and the integrated IDE share it).
//
// Every row shows the control's own icon before its text, like
// VB/Delphi/C# form designers (2026-12-13): built-in vector glyphs,
// the original ToolboxBitmap/OCX icon for reference-loaded
// controls, or a generated initials tile — never text-only, never
// blank (ToolboxIcons / ToolboxIconRenderer). Icons render at the
// exact DPI pixel size and re-render on DPI change.
//
// A search box filters rows by name/type/group (icons kept);
// group headers stay, empty groups hide while filtering.
//
// Click raises AddRequested (host adds at the default cascading
// position); dragging starts DoDragDrop(PaletteItem), which
// DesignCanvas accepts and drops at the cursor position.
// ---------------------------------------------------------------------

public sealed class ComponentPalette : Panel
{
    /// <summary>A palette button was clicked: add this control to the
    /// active form (host decides which session that is).</summary>
    public event Action<PaletteItem>? AddRequested;

    private static readonly Color SelectedBack =
        Color.FromArgb(0xBF, 0xDB, 0xFE);

    private readonly TextBox _search = new()
    {
        PlaceholderText = "Search toolbox…",
        Font = Theme.Ui,
        Dock = DockStyle.Top,
        BorderStyle = BorderStyle.FixedSingle,
    };

    private readonly ItemsPanel _items = new()
    {
        Dock = DockStyle.Fill,
        AutoScroll = true,
        BackColor = Theme.Surface,
    };

    private IReadOnlyList<PaletteItem> _customItems =
        Array.Empty<PaletteItem>();
    private readonly ToolTip _toolTip = new();
    private readonly List<Button> _buttons = new();
    private int _customHeaderY;
    private string? _selectedTypeName;
    private int _builtForDpi;

    // Double-buffered scroll surface: with many custom items the
    // rows repaint without flicker (icons are cached bitmaps).
    private sealed class ItemsPanel : Panel
    {
        public ItemsPanel() => DoubleBuffered = true;
    }

    public ComponentPalette()
    {
        Width = 214;
        BackColor = Theme.Surface;
        Font = Theme.Ui;
        Padding = new Padding(0, 0, 0, 0);
        _search.TextChanged += (_, _) => Build();
        _items.Resize += (_, _) => FitButtonWidths();
        Controls.Add(_items);
        Controls.Add(_search);
        Build();
    }

    /// <summary>Replace the Custom group contents (chosen .NET
    /// controls + OCX entries from the project's references).</summary>
    public void SetCustomItems(IReadOnlyList<PaletteItem> items)
    {
        _customItems = items;
        Build();
    }

    /// <summary>Scroll so the Custom group header is at the top
    /// (called after Add Reference applies, so newly added
    /// controls are visibly there).</summary>
    public void ScrollToCustomGroup() =>
        _items.AutoScrollPosition =
            new Point(0, Math.Max(0, _customHeaderY - 4));

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        if (_builtForDpi != DeviceDpi) Build();
    }

    protected override void OnDpiChangedAfterParent(EventArgs e)
    {
        base.OnDpiChangedAfterParent(e);
        Build();
    }

    private int IconPixelSize =>
        ToolboxIcons.PixelSize(DeviceDpi / 96.0);

    private void FitButtonWidths()
    {
        var width = Math.Max(120, _items.ClientSize.Width - 16);
        foreach (var button in _buttons) button.Width = width;
    }

    private void Build()
    {
        _builtForDpi = DeviceDpi;
        // Dispose the rebuilt buttons instead of leaking a set on
        // every RefreshAll. Button images are shared cache bitmaps
        // (ToolboxIconRenderer) and are not disposed with buttons.
        foreach (var control in _items.Controls.Cast<Control>()
                     .ToList())
            control.Dispose();
        _items.Controls.Clear();
        _buttons.Clear();

        var query = _search.Text;
        var filtering = !string.IsNullOrWhiteSpace(query);
        var ordered = ControlCatalog.FilterPaletteItems(
            ControlCatalog.OrderedPaletteItems(_customItems), query);
        var groups = ordered
            .GroupBy(p => p.Group)
            .Select(g => (Key: g.Key, Items: g.ToList()))
            .ToList();
        // Custom group right after Standard (see
        // ControlCatalog.PaletteGroupOrder); its header shows even
        // while empty, with a hint, so where referenced controls
        // land is discoverable. While filtering, empty groups hide.
        if (!filtering && _customItems.Count == 0)
            groups.Insert(Math.Min(1, groups.Count),
                (ControlCatalog.CustomGroup, new List<PaletteItem>()));

        var y = 8;
        foreach (var group in groups)
        {
            if (group.Key == ControlCatalog.CustomGroup)
                _customHeaderY = y;
            var header = new Label
            {
                Text = group.Key.ToUpperInvariant(),
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                ForeColor = Theme.Muted,
                Location = new Point(10, y),
                AutoSize = true,
            };
            _items.Controls.Add(header);
            y += 22;
            if (group.Key == ControlCatalog.CustomGroup &&
                _customItems.Count == 0 && !filtering)
            {
                var empty = new Label
                {
                    Text = "  (Project ▸ Add Reference…)",
                    Font = Theme.UiSmall,
                    ForeColor = Theme.Muted,
                    Location = new Point(10, y),
                    AutoSize = true,
                };
                _items.Controls.Add(empty);
                y += 24;
            }
            foreach (var item in group.Items)
            {
                var button = new Button
                {
                    Text = item.DisplayName,
                    Image = ToolboxIconRenderer.Render(item,
                        IconPixelSize),
                    ImageAlign = ContentAlignment.MiddleLeft,
                    TextAlign = ContentAlignment.MiddleLeft,
                    TextImageRelation =
                        TextImageRelation.ImageBeforeText,
                    Padding = new Padding(6, 0, 0, 0),
                    FlatStyle = FlatStyle.Flat,
                    Font = Theme.Ui,
                    ForeColor = Theme.Text,
                    BackColor = item.TypeName == _selectedTypeName
                        ? SelectedBack
                        : Theme.Surface,
                    Location = new Point(8, y),
                    Size = new Size(190, 28),
                    Tag = item,
                    Cursor = Cursors.Hand,
                };
                if (item.Description is { Length: > 0 } description)
                    _toolTip.SetToolTip(button, description);
                button.FlatAppearance.BorderSize = 0;
                button.FlatAppearance.MouseOverBackColor =
                    Theme.AccentSoft;
                button.FlatAppearance.MouseDownBackColor =
                    SelectedBack;
                var dragStart = Point.Empty;
                var dragged = false;
                button.MouseDown += (_, e) =>
                {
                    dragStart = e.Location;
                    dragged = false;
                };
                button.MouseMove += (_, e) =>
                {
                    if (e.Button != MouseButtons.Left || dragged)
                        return;
                    if (Math.Abs(e.X - dragStart.X) +
                        Math.Abs(e.Y - dragStart.Y) < 6) return;
                    dragged = true;
                    button.DoDragDrop(item, DragDropEffects.Copy);
                };
                button.Click += (_, _) =>
                {
                    if (dragged) { dragged = false; return; }
                    _selectedTypeName = item.TypeName;
                    RefreshSelection();
                    AddRequested?.Invoke(item);
                };
                _items.Controls.Add(button);
                _buttons.Add(button);
                y += 30;
            }
            y += 10;
        }
        if (filtering && ordered.Count == 0)
        {
            var none = new Label
            {
                Text = "No controls match the search.",
                Font = Theme.UiSmall,
                ForeColor = Theme.Muted,
                Location = new Point(10, y),
                AutoSize = true,
            };
            _items.Controls.Add(none);
            y += 24;
        }
        var hint = new Label
        {
            Text = "Click to add, or drag\nonto the form.",
            Font = Theme.UiSmall,
            ForeColor = Theme.Muted,
            Location = new Point(10, y),
            AutoSize = true,
        };
        _items.Controls.Add(hint);
        FitButtonWidths();
    }

    private void RefreshSelection()
    {
        foreach (var button in _buttons)
            button.BackColor =
                button.Tag is PaletteItem item &&
                item.TypeName == _selectedTypeName
                    ? SelectedBack
                    : Theme.Surface;
    }
}
