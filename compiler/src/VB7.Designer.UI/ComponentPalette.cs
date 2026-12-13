namespace VB7.Designer;

// ---------------------------------------------------------------------
// Delphi-style grouped component palette (phase 3B; extracted from
// VB7.Designer MainForm.BuildPalette in phase 4 so the standalone
// designer and the integrated IDE share it).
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

    private IReadOnlyList<PaletteItem> _customItems =
        Array.Empty<PaletteItem>();

    public ComponentPalette()
    {
        Width = 214;
        BackColor = Theme.Surface;
        AutoScroll = true;
        Padding = new Padding(8);
        Font = Theme.Ui;
        Build();
    }

    /// <summary>Replace the Custom group contents (chosen .NET
    /// controls + OCX entries from the project's references).</summary>
    public void SetCustomItems(IReadOnlyList<PaletteItem> items)
    {
        _customItems = items;
        Controls.Clear();
        Build();
    }

    private void Build()
    {
        var y = 8;
        foreach (var group in ControlCatalog.Palette
                     .Concat(_customItems).GroupBy(p => p.Group))
        {
            var header = new Label
            {
                Text = group.Key.ToUpperInvariant(),
                Font = new Font("Segoe UI", 8f, FontStyle.Bold),
                ForeColor = Theme.Muted,
                Location = new Point(10, y),
                AutoSize = true,
            };
            Controls.Add(header);
            y += 22;
            foreach (var item in group)
            {
                var button = new Button
                {
                    Text = "  " + item.DisplayName,
                    TextAlign = ContentAlignment.MiddleLeft,
                    FlatStyle = FlatStyle.Flat,
                    Font = Theme.Ui,
                    ForeColor = Theme.Text,
                    BackColor = Theme.Surface,
                    Location = new Point(8, y),
                    Size = new Size(190, 28),
                    Tag = item,
                    Cursor = Cursors.Hand,
                };
                button.FlatAppearance.BorderSize = 0;
                button.FlatAppearance.MouseOverBackColor = Theme.AccentSoft;
                var dragStart = Point.Empty;
                var dragged = false;
                button.MouseDown += (_, e) =>
                {
                    dragStart = e.Location;
                    dragged = false;
                };
                button.MouseMove += (_, e) =>
                {
                    if (e.Button != MouseButtons.Left || dragged) return;
                    if (Math.Abs(e.X - dragStart.X) +
                        Math.Abs(e.Y - dragStart.Y) < 6) return;
                    dragged = true;
                    button.DoDragDrop(item, DragDropEffects.Copy);
                };
                button.Click += (_, _) =>
                {
                    if (dragged) { dragged = false; return; }
                    AddRequested?.Invoke(item);
                };
                Controls.Add(button);
                y += 30;
            }
            y += 10;
        }
        var hint = new Label
        {
            Text = "Click to add, or drag\nonto the form.",
            Font = Theme.UiSmall,
            ForeColor = Theme.Muted,
            Location = new Point(10, y),
            AutoSize = true,
        };
        Controls.Add(hint);
    }
}
