using System.ComponentModel;
using System.Drawing.Design;
using VB7.Compiler;

namespace VB7.Designer;

// ---------------------------------------------------------------------
// Object Inspector (phase 3B; modernized 2026-12-13 after Windows
// feedback that it did not look like a modern dev tool). Delphi/VS
// layout:
//   header: component name (bold) + type, component selector combo
//   search box (filters properties and events)
//   Properties / Events tabs (flat)
//   properties grouped in collapsible categories (Layout /
//   Appearance / Behavior / Data / Misc), two-column name/value,
//   modified values bold, editors per kind: combo for boolean/enum,
//   numeric spin for integers/numbers, color swatch + picker dialog
//   (double-click), font picker dialog (double-click Font row)
//   events: double-click creates/opens the handler
// Keyboard: grid navigation, Enter commits, Esc cancels, F4 opens a
// combo editor, Ctrl+F jumps to search.
//
// Editing goes through DesignerSession.SetPropertyFromText / SetFont;
// the inspector subscribes to the session's Changed event itself.
// SetSession(null) clears the inspector (IDE: no design tab active).
// ---------------------------------------------------------------------

public sealed class ObjectInspector : Panel
{
    private DesignerSession? _session;
    private readonly Label _headerName = new();
    private readonly Label _headerType = new();
    private readonly ComboBox _objectSelector = new();
    private readonly TextBox _propertySearch = new();
    private readonly TabControl _tabs = new();
    private readonly DataGridView _propertyGrid = new();
    private readonly DataGridView _eventGrid = new();
    private readonly HashSet<string> _collapsedCategories = new();
    // Anchors row expanded into its four side sub-rows (+/-).
    private bool _anchorsExpanded;
    private string _objectListKey = "";
    private bool _refreshing;

    private static readonly string[] CategoryOrder =
        { "Layout", "Appearance", "Behavior", "Data", "Misc" };

    /// <summary>Event row double-clicked: create/open this handler.</summary>
    public event Action<FrmControl, string>? HandlerRequested;

    public ObjectInspector()
    {
        Width = 320;
        BackColor = Theme.Surface;
        Padding = new Padding(8);
        Font = Theme.Ui;
        Build();
    }

    /// <summary>True while a property cell is being edited, so hosts
    /// can leave keyboard shortcuts (Delete, arrows…) to the grid.</summary>
    public bool IsEditing => _propertyGrid.IsCurrentCellInEditMode;

    /// <summary>Context-menu "Properties": show the Properties
    /// tab and focus the grid for the current selection.</summary>
    public void FocusProperties()
    {
        _tabs.SelectedIndex = 0;
        _propertyGrid.Focus();
    }

    /// <summary>The bound session, or null while no Design tab is
    /// active (grids empty, nothing editable).</summary>
    public DesignerSession? Session => _session;

    public void SetSession(DesignerSession? session)
    {
        // Hosts call this on every layout/state refresh; rebinding
        // the same session would rebuild the grids and could
        // interrupt a cell edit in progress.
        if (_session == session) return;
        if (_session is not null) _session.Changed -= RefreshInspector;
        _session = session;
        if (_session is not null) _session.Changed += RefreshInspector;
        _objectListKey = "";
        RefreshInspector();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && _session is not null)
            _session.Changed -= RefreshInspector;
        base.Dispose(disposing);
    }

    private void Build()
    {
        // Header: selected component name + type (Delphi style),
        // then the selector combo with every component on the form.
        var header = new Panel
        {
            Dock = DockStyle.Top,
            Height = 44,
            BackColor = Theme.Surface,
        };
        _headerName.Font = new Font("Segoe UI", 11f, FontStyle.Bold);
        _headerName.ForeColor = Theme.Text;
        _headerName.Location = new Point(0, 0);
        _headerName.AutoSize = true;
        _headerName.Text = "Object Inspector";
        _headerType.Font = Theme.UiSmall;
        _headerType.ForeColor = Theme.Muted;
        _headerType.Location = new Point(1, 24);
        _headerType.AutoSize = true;
        header.Controls.Add(_headerName);
        header.Controls.Add(_headerType);

        _objectSelector.DropDownStyle = ComboBoxStyle.DropDownList;
        _objectSelector.Font = Theme.Ui;
        _objectSelector.Dock = DockStyle.Top;
        _objectSelector.SelectedIndexChanged += (_, _) =>
        {
            if (_refreshing || _session is null) return;
            if (_objectSelector.SelectedItem is ControlChoice choice)
                _session.Select(choice.Control);
        };

        var searchPanel = new Panel
        {
            Dock = DockStyle.Top,
            Height = 30,
            Padding = new Padding(0, 4, 0, 2),
            BackColor = Theme.Surface,
        };
        _propertySearch.PlaceholderText = "Search properties and events…";
        _propertySearch.Font = Theme.Ui;
        _propertySearch.Dock = DockStyle.Fill;
        _propertySearch.TextChanged += (_, _) =>
        {
            RefreshPropertyGrid();
            RefreshEventGrid();
        };
        searchPanel.Controls.Add(_propertySearch);

        _tabs.Dock = DockStyle.Fill;
        _tabs.Font = Theme.Ui;
        _tabs.Appearance = TabAppearance.FlatButtons;
        _tabs.ItemSize = new Size(96, 24);
        _tabs.SizeMode = TabSizeMode.Fixed;
        var propertiesTab = new TabPage("Properties")
        {
            BackColor = Theme.Surface,
            Padding = new Padding(0),
        };
        var eventsTab = new TabPage("Events")
        {
            BackColor = Theme.Surface,
            Padding = new Padding(0),
        };

        StyleGrid(_propertyGrid);
        StyleGrid(_eventGrid);
        _propertyGrid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "Name", HeaderText = "Property", Width = 128,
            ReadOnly = true,
        });
        _propertyGrid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "Value", HeaderText = "Value",
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
        });
        // Clicking a value cell starts editing immediately (the
        // DataGridView default needs F2/typing first, which reads
        // as "the property window cannot be used").
        _propertyGrid.EditMode = DataGridViewEditMode.EditOnEnter;
        _propertyGrid.CellEndEdit += OnPropertyEdited;
        _propertyGrid.CellDoubleClick += OnPropertyDoubleClick;
        _propertyGrid.CellClick += OnPropertyCellClick;
        _propertyGrid.CellPainting += OnPropertyCellPainting;
        _propertyGrid.KeyDown += OnGridKeyDown;
        propertiesTab.Controls.Add(_propertyGrid);

        _eventGrid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "Event", HeaderText = "Event", Width = 140,
            ReadOnly = true,
        });
        _eventGrid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "Handler", HeaderText = "Handler",
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
            ReadOnly = true,
        });
        _eventGrid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "Exists", HeaderText = "", Width = 28, ReadOnly = true,
        });
        _eventGrid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex < 0 || _session is null) return;
            if (_eventGrid.Rows[e.RowIndex].Tag is EventRow row &&
                _session.PrimarySelection is { } control)
                HandlerRequested?.Invoke(control, row.Descriptor.Name);
        };
        _eventGrid.KeyDown += OnGridKeyDown;
        eventsTab.Controls.Add(_eventGrid);
        _tabs.TabPages.Add(propertiesTab);
        _tabs.TabPages.Add(eventsTab);

        Controls.Add(_tabs);
        Controls.Add(searchPanel);
        Controls.Add(_objectSelector);
        Controls.Add(header);
    }

    private static void StyleGrid(DataGridView grid)
    {
        grid.Dock = DockStyle.Fill;
        grid.Font = Theme.Ui;
        grid.BackgroundColor = Theme.Surface;
        grid.BorderStyle = BorderStyle.None;
        grid.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
        grid.GridColor = Theme.Border;
        grid.RowHeadersVisible = false;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.AllowUserToResizeRows = false;
        grid.SelectionMode = DataGridViewSelectionMode.CellSelect;
        grid.ColumnHeadersDefaultCellStyle.BackColor = Theme.Background;
        grid.ColumnHeadersDefaultCellStyle.ForeColor = Theme.Muted;
        grid.ColumnHeadersDefaultCellStyle.Font =
            new Font("Segoe UI", 8.5f, FontStyle.Bold);
        grid.ColumnHeadersBorderStyle =
            DataGridViewHeaderBorderStyle.Single;
        grid.EnableHeadersVisualStyles = false;
        grid.DefaultCellStyle.SelectionBackColor = Theme.AccentSoft;
        grid.DefaultCellStyle.SelectionForeColor = Theme.Text;
        grid.RowTemplate.Height = 23;
    }

    private sealed record ControlChoice(FrmControl Control)
    {
        public override string ToString() =>
            $"{Control.Name}  ({Control.ShortType})";
    }

    private void OnGridKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Control && e.KeyCode == Keys.F)
        {
            _propertySearch.Focus();
            _propertySearch.SelectAll();
            e.Handled = true;
        }
    }

    /// <summary>Re-read the session into header + selector + grids.
    /// Called automatically on session Changed; hosts may call it.</summary>
    public void RefreshInspector()
    {
        RefreshObjectSelector();
        RefreshHeader();
        if (!_propertyGrid.IsCurrentCellInEditMode)
            RefreshPropertyGrid();
        RefreshEventGrid();
    }

    private void RefreshHeader()
    {
        var control = _session?.PrimarySelection;
        _headerName.Text = control?.Name ?? "Object Inspector";
        _headerType.Text = control is null
            ? "No component selected"
            : control.TypeName;
    }

    private void RefreshObjectSelector()
    {
        _refreshing = true;
        try
        {
            if (_session is null)
            {
                _objectSelector.Items.Clear();
                _objectListKey = "";
                return;
            }
            var controls = new[] { _session.Document.Root }
                .Concat(_session.Document.AllControls()).ToList();
            var key = string.Join("|", controls.Select(c => c.Name));
            if (key != _objectListKey)
            {
                _objectListKey = key;
                _objectSelector.Items.Clear();
                foreach (var control in controls)
                    _objectSelector.Items.Add(new ControlChoice(control));
            }
            var primary = _session.PrimarySelection;
            for (var i = 0; i < _objectSelector.Items.Count; i++)
                if (_objectSelector.Items[i] is ControlChoice choice &&
                    choice.Control == primary)
                    _objectSelector.SelectedIndex = i;
        }
        finally
        {
            _refreshing = false;
        }
    }

    private void RefreshPropertyGrid()
    {
        _propertyGrid.Rows.Clear();
        if (_session?.PrimarySelection is not { } control) return;
        var filter = _propertySearch.Text.Trim();
        bool Matches(string name) => filter.Length == 0 ||
            name.Contains(filter, StringComparison.OrdinalIgnoreCase);

        var rows = _session.GetPropertyRows(control)
            .Where(r => Matches(r.Descriptor.Name) ||
                        Matches(r.Descriptor.EffectiveCategory) ||
                        (r.Descriptor.Description is { } d &&
                         Matches(d)) ||
                        (r.Descriptor.TypeName is { } t &&
                         Matches(t))).ToList();
        // Category groups: the classic five first, then every
        // other Category attribute value the control declares
        // (custom categories are shown, never dropped).
        var categories = CategoryOrder
            .Concat(rows.Select(r => r.Descriptor.EffectiveCategory)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Where(c => !CategoryOrder.Contains(c,
                    StringComparer.OrdinalIgnoreCase))
                .OrderBy(c => c, StringComparer.OrdinalIgnoreCase))
            .ToList();

        // Name first, ungrouped (Delphi puts it in the header area;
        // keeping the row makes rename discoverable).
        if (Matches("Name"))
        {
            var row = _propertyGrid.Rows[_propertyGrid.Rows.Add(
                "Name", control.Name)];
            row.Tag = "Name";
            row.Cells[0].Style.Font = Theme.UiBold;
            row.Cells[1].Style.Font = Theme.UiBold;
        }

        foreach (var category in categories)
        {
            var inCategory = rows
                .Where(r => r.Descriptor.EffectiveCategory == category)
                .ToList();
            if (inCategory.Count == 0) continue;
            // While searching, collapsed categories still show hits.
            var collapsed = filter.Length == 0 &&
                            _collapsedCategories.Contains(category);
            var headerRow = _propertyGrid.Rows[
                _propertyGrid.Rows.Add(
                    (collapsed ? "▸ " : "▾ ") + category, "")];
            headerRow.Tag = "category:" + category;
            headerRow.ReadOnly = true;
            foreach (DataGridViewCell cell in headerRow.Cells)
            {
                cell.Style.BackColor = Theme.Background;
                cell.Style.ForeColor = Theme.Muted;
                cell.Style.Font =
                    new Font("Segoe UI", 8.5f, FontStyle.Bold);
                cell.Style.SelectionBackColor = Theme.Background;
            }
            if (collapsed) continue;
            foreach (var property in inCategory)
            {
                var index = _propertyGrid.Rows.Add();
                var row = _propertyGrid.Rows[index];
                row.Tag = property.Descriptor.Name;
                var isAnchors =
                    property.Descriptor.Kind == PropertyKind.Anchors;
                // Anchors is an expandable row: +/- in the name
                // cell toggles the four side sub-rows (Delphi/VS).
                var anchorsOpen = isAnchors &&
                    (_anchorsExpanded || filter.Length > 0);
                row.Cells[0].Value = isAnchors
                    ? "    " + (anchorsOpen ? "- " : "+ ") +
                      property.Descriptor.Name
                    : "    " + property.Descriptor.Name;
                if (!property.IsSet || !property.Enabled)
                    row.Cells[0].Style.ForeColor = Theme.Muted;
                row.Cells[1] = ValueCell(property);
                if (property.Descriptor.Description is { } description)
                    row.Cells[1].ToolTipText = description;
                if (!property.Enabled)
                {
                    // Greyed (Anchors while Dock is set, read-only /
                    // indexed / Shared custom members): visible but
                    // not editable, with the reason as tooltip.
                    row.Cells[1].ReadOnly = true;
                    row.Cells[1].Style.ForeColor = Theme.Muted;
                    if (isAnchors)
                        row.Cells[1].ToolTipText =
                            "Dock overrides Anchors. Set Dock to " +
                            "None to use anchors.";
                }
                if (property.Descriptor.Kind is
                    PropertyKind.Complex or PropertyKind.Collection)
                {
                    row.Cells[1].Style.WrapMode =
                        DataGridViewTriState.True;
                    var lines = property.Text.Split('\n').Length;
                    if (lines > 1)
                        row.Height = Math.Min(23 * lines, 92);
                    row.Cells[1].ToolTipText =
                        (row.Cells[1].ToolTipText is { Length: > 0 } tip
                            ? tip + "\n" : "") +
                        "Double-click to edit" +
                        (property.Descriptor.EditorTypeName is not null
                            ? " with the control's own editor."
                            : ".");
                }
                else if (isAnchors)
                {
                    row.Cells[1].ToolTipText =
                        "Click +/- to expand Top/Bottom/Left/Right, " +
                        "or type e.g. [Top, Right].";
                }
                if (property.Descriptor.Kind == PropertyKind.Icon)
                {
                    if (property.Text.Length == 0)
                    {
                        row.Cells[1].Value = "(program icon)";
                        row.Cells[1].Style.ForeColor = Theme.Muted;
                    }
                    row.Cells[1].ToolTipText =
                        "Double-click to choose an .ico file " +
                        "(copied next to the .frm); clear the " +
                        "text to use the program icon.";
                }
                // Modified (explicitly set) values are bold, VS-style.
                if (property.IsSet)
                    row.Cells[1].Style.Font = Theme.UiBold;

                if (!anchorsOpen) continue;
                // Expanded Anchors: one checkbox sub-row per side.
                // Clicking a sub-row toggles that side through the
                // session (the checkbox cell itself is read-only,
                // so there is exactly one toggle path).
                var anchors = DesignerSession.AnchorsOf(control);
                foreach (var (side, label) in new[]
                {
                    (VbAnchors.Top, "Top"),
                    (VbAnchors.Bottom, "Bottom"),
                    (VbAnchors.Left, "Left"),
                    (VbAnchors.Right, "Right"),
                })
                {
                    var subIndex = _propertyGrid.Rows.Add();
                    var sub = _propertyGrid.Rows[subIndex];
                    sub.Tag = "Anchors." + label;
                    sub.Cells[0].Value = "        " + label;
                    sub.Cells[1] = new DataGridViewCheckBoxCell
                    {
                        Value = anchors.HasFlag(side),
                        ReadOnly = true,
                    };
                    if (!property.Enabled)
                    {
                        sub.Cells[0].Style.ForeColor = Theme.Muted;
                        sub.Cells[1].Style.ForeColor = Theme.Muted;
                        sub.Cells[1].ToolTipText =
                            "Dock overrides Anchors. Set Dock to " +
                            "None to use anchors.";
                    }
                }
            }
        }
    }

    private static DataGridViewCell ValueCell(PropertyRow property)
    {
        var descriptor = property.Descriptor;
        switch (descriptor.Kind)
        {
            case PropertyKind.Boolean:
            case PropertyKind.Enum:
            {
                var cell = new DataGridViewComboBoxCell
                {
                    FlatStyle = FlatStyle.Flat,
                };
                cell.Items.Add("");
                if (descriptor.Kind == PropertyKind.Boolean)
                {
                    cell.Items.Add("True");
                    cell.Items.Add("False");
                }
                else if (descriptor.Choices is not null)
                {
                    for (var i = 0; i < descriptor.Choices.Length; i++)
                        cell.Items.Add(descriptor.ChoiceItemText(i));
                }
                if (!cell.Items.Contains(property.Text))
                    cell.Items.Add(property.Text);
                cell.Value = property.Text;
                return cell;
            }
            case PropertyKind.Integer:
            case PropertyKind.Number:
                return new DataGridViewNumericUpDownCell
                {
                    Value = property.Text,
                    DecimalPlaces =
                        descriptor.Kind == PropertyKind.Number ? 4 : 0,
                };
            default:
                return new DataGridViewTextBoxCell { Value = property.Text };
        }
    }

    private void OnPropertyCellClick(object? sender,
        DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0) return;
        if (_propertyGrid.Rows[e.RowIndex].Tag is not string tag)
            return;
        if (tag.StartsWith("category:", StringComparison.Ordinal))
        {
            var category = tag["category:".Length..];
            if (!_collapsedCategories.Remove(category))
                _collapsedCategories.Add(category);
            RefreshPropertyGrid();
            return;
        }
        // Anchors +/- (name cell) expands/collapses the side
        // sub-rows; clicking a side sub-row toggles that side.
        if (tag == "Anchors" && e.ColumnIndex == 0)
        {
            _anchorsExpanded = !_anchorsExpanded;
            RefreshPropertyGrid();
            return;
        }
        if (tag.StartsWith("Anchors.", StringComparison.Ordinal) &&
            _session?.PrimarySelection is { } control &&
            DesignerSession.DockOf(control) == VbDock.None)
        {
            var side = tag["Anchors.".Length..] switch
            {
                "Top" => VbAnchors.Top,
                "Bottom" => VbAnchors.Bottom,
                "Left" => VbAnchors.Left,
                _ => VbAnchors.Right,
            };
            _session.SetAnchorSide(control, side,
                !DesignerSession.AnchorsOf(control).HasFlag(side));
        }
    }

    /// <summary>Color swatch in front of color values.</summary>
    private void OnPropertyCellPainting(object? sender,
        DataGridViewCellPaintingEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex != 1 ||
            _session?.PrimarySelection is not { } control ||
            _propertyGrid.Rows[e.RowIndex].Tag is not string name)
            return;
        var descriptor = _session.PropertyDescriptorsFor(control)
            .FirstOrDefault(d => d.Name.Equals(name,
                StringComparison.OrdinalIgnoreCase));
        if (descriptor?.Kind != PropertyKind.Color ||
            control.GetInt(name) is not { } ole)
            return;
        e.PaintBackground(e.CellBounds, true);
        if (e.Graphics is null || e.CellStyle is null) return;
        var swatch = new Rectangle(e.CellBounds.X + 4,
            e.CellBounds.Y + 4, 14, e.CellBounds.Height - 9);
        using (var brush = new SolidBrush(
                   VB7.WinForms.VbConvert.FromOle(ole)))
            e.Graphics.FillRectangle(brush, swatch);
        using (var pen = new Pen(Theme.Border))
            e.Graphics.DrawRectangle(pen, swatch);
        var textRect = new Rectangle(swatch.Right + 5, e.CellBounds.Y,
            e.CellBounds.Width - swatch.Width - 12, e.CellBounds.Height);
        TextRenderer.DrawText(e.Graphics,
            e.Value?.ToString() ?? "", e.CellStyle.Font, textRect,
            e.CellStyle.ForeColor,
            TextFormatFlags.VerticalCenter | TextFormatFlags.Left);
        e.Handled = true;
    }

    private void OnPropertyEdited(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex != 1 || _session is null) return;
        var control = _session.PrimarySelection;
        if (control is null) return;
        var row = _propertyGrid.Rows[e.RowIndex];
        if (row.Tag is not string name ||
            name.StartsWith("category:", StringComparison.Ordinal) ||
            name.StartsWith("Anchors.", StringComparison.Ordinal))
            return; // category headers / anchor side sub-rows
        var text = row.Cells[1].Value?.ToString() ?? "";
        if (text == "(program icon)") text = "";
        try
        {
            _session.SetPropertyFromText(control, name, text);
        }
        catch (Exception ex) when (ex is FormatException or ArgumentException)
        {
            MessageBox.Show(FindForm(), ex.Message, "VB7 Designer",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            RefreshPropertyGrid();
        }
    }

    private void OnPropertyDoubleClick(object? sender,
        DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || _session is null) return;
        var control = _session.PrimarySelection;
        if (control is null) return;
        var row = _propertyGrid.Rows[e.RowIndex];
        if (row.Tag is not string name) return;
        var descriptor = _session.PropertyDescriptorsFor(control)
            .FirstOrDefault(d => d.Name.Equals(name,
                StringComparison.OrdinalIgnoreCase));
        if (descriptor?.Kind == PropertyKind.Color)
        {
            using var dialog = new ColorDialog { FullOpen = true };
            if (control.GetInt(name) is { } ole)
                dialog.Color = VB7.WinForms.VbConvert.FromOle(ole);
            if (dialog.ShowDialog(FindForm()) == DialogResult.OK)
            {
                var color = dialog.Color;
                _session.SetPropertyFromText(control, name,
                    $"#{color.R:X2}{color.G:X2}{color.B:X2}");
            }
        }
        else if (descriptor?.Kind == PropertyKind.Icon)
        {
            using var dialog = new OpenFileDialog
            {
                Title = $"Icon for {control.Name}",
                Filter = "Icon files (*.ico)|*.ico|All files (*.*)|*.*",
                CheckFileExists = true,
            };
            if (dialog.ShowDialog(FindForm()) != DialogResult.OK) return;
            try
            {
                _session.ImportFormIcon(control, dialog.FileName);
            }
            catch (IOException ex)
            {
                // Same-name file with different content: ask, retry.
                if (MessageBox.Show(FindForm(),
                        ex.Message + "\n\nOverwrite it?",
                        "VB7 Designer", MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question) != DialogResult.Yes)
                    return;
                try
                {
                    _session.ImportFormIcon(
                        control, dialog.FileName, overwrite: true);
                }
                catch (Exception retryEx)
                {
                    MessageBox.Show(FindForm(), retryEx.Message,
                        "VB7 Designer", MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(FindForm(), ex.Message,
                    "VB7 Designer", MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
        }
        else if (descriptor?.Kind == PropertyKind.Font)
        {
            using var dialog = new FontDialog { ShowEffects = true };
            var font = control.GetProperty(
                descriptor.EffectiveStorageName);
            if (font is { IsBlock: true })
            {
                var style = FontStyle.Regular;
                if ((font.GetSubNumber("Bold") ?? 0) != 0)
                    style |= FontStyle.Bold;
                if ((font.GetSubNumber("Italic") ?? 0) != 0)
                    style |= FontStyle.Italic;
                if ((font.GetSubNumber("Underline") ?? 0) != 0)
                    style |= FontStyle.Underline;
                if ((font.GetSubNumber("Strikethrough") ?? 0) != 0)
                    style |= FontStyle.Strikeout;
                try
                {
                    dialog.Font = new Font(
                        font.GetSubString("Name") ?? "Segoe UI",
                        (float)(font.GetSubNumber("Size") ?? 9), style);
                }
                catch { /* keep dialog default */ }
            }
            if (dialog.ShowDialog(FindForm()) == DialogResult.OK)
            {
                var chosen = dialog.Font;
                _session.SetFont(control,
                    descriptor.EffectiveStorageName, chosen.Name,
                    chosen.Size, chosen.Bold, chosen.Italic,
                    chosen.Underline, chosen.Strikeout);
            }
        }
        else if (descriptor is { ReadOnly: false } &&
                 descriptor.Kind is PropertyKind.Complex or
                     PropertyKind.Collection)
        {
            EditComplexProperty(control, descriptor);
        }
    }

    /// <summary>Double-click editor for complex/collection custom
    /// properties: the control's own UITypeEditor when it declares
    /// one (Editor attribute), an image/icon file picker for those
    /// types, else a multiline text editor over the invariant
    /// string / item list. The result goes back through
    /// SetPropertyFromText, so storage stays the codec form.</summary>
    private void EditComplexProperty(FrmControl control,
        PropertyDescriptor descriptor)
    {
        if (_session is null) return;
        var row = _session.GetPropertyRows(control)
            .FirstOrDefault(r => r.Descriptor.Name.Equals(
                descriptor.Name, StringComparison.OrdinalIgnoreCase));
        var current = row is { IsSet: true } ? row.Text : "";

        // Image/Icon/Cursor properties store a file path.
        var typeName = descriptor.TypeName is { } t
            ? CustomValueCodec.UnwrapNullable(t) : "";
        if (typeName is "System.Drawing.Image" or
            "System.Drawing.Bitmap" or "System.Drawing.Icon" or
            "System.Windows.Forms.Cursor")
        {
            using var dialog = new OpenFileDialog
            {
                Title = $"{descriptor.Name} for {control.Name}",
                Filter = typeName.EndsWith("Icon")
                    ? "Icon files (*.ico)|*.ico|All files (*.*)|*.*"
                    : "Image files (*.png;*.jpg;*.bmp;*.gif)|" +
                      "*.png;*.jpg;*.jpeg;*.bmp;*.gif|All files (*.*)|*.*",
                CheckFileExists = true,
            };
            if (dialog.ShowDialog(FindForm()) == DialogResult.OK)
                ApplyEditedText(control, descriptor, dialog.FileName);
            return;
        }

        if (descriptor.EditorTypeName is not null &&
            TryUiTypeEditor(control, descriptor, current)
                is { } edited)
        {
            ApplyEditedText(control, descriptor, edited);
            return;
        }

        using var form = new Form
        {
            Text = $"{control.Name}.{descriptor.Name}" +
                   (descriptor.TypeName is { } tn
                       ? "  (" + CustomValueCodec.CSharpTypeName(tn) + ")"
                       : ""),
            Width = 460,
            Height = 360,
            StartPosition = FormStartPosition.CenterParent,
            Font = Theme.Ui,
            BackColor = Theme.Surface,
        };
        var hint = new Label
        {
            Dock = DockStyle.Top,
            Height = 34,
            Text = descriptor.Kind == PropertyKind.Collection
                ? "One item per line. [] = empty collection, " +
                  "(none) = Nothing, empty = reset to default."
                : "Invariant-culture value (TypeConverter string). " +
                  "(none) = Nothing, empty = reset to default.",
            ForeColor = Theme.Muted,
            Padding = new Padding(8, 6, 8, 0),
        };
        var editor = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ScrollBars = ScrollBars.Both,
            Text = current.Replace("\n", "\r\n"),
            Font = new Font("Consolas", 9.5f),
        };
        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 42,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(8),
        };
        var ok = new Button { Text = "OK", DialogResult = DialogResult.OK };
        var cancel = new Button
        {
            Text = "Cancel", DialogResult = DialogResult.Cancel,
        };
        buttons.Controls.Add(ok);
        buttons.Controls.Add(cancel);
        form.Controls.Add(editor);
        form.Controls.Add(buttons);
        form.Controls.Add(hint);
        form.AcceptButton = ok;
        form.CancelButton = cancel;
        if (form.ShowDialog(FindForm()) == DialogResult.OK)
            ApplyEditedText(control, descriptor,
                editor.Text.Replace("\r\n", "\n"));
    }

    private void ApplyEditedText(FrmControl control,
        PropertyDescriptor descriptor, string text)
    {
        if (_session is null) return;
        try
        {
            _session.SetPropertyFromText(control, descriptor.Name, text);
        }
        catch (Exception ex) when (ex is FormatException or
                                   ArgumentException)
        {
            MessageBox.Show(FindForm(), ex.Message, "VB7 Designer",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            RefreshPropertyGrid();
        }
    }

    // Custom assemblies loaded for UITypeEditor instantiation, one
    // collectible context per directory (same policy as the canvas).
    private static readonly Dictionary<string,
        System.Runtime.Loader.AssemblyLoadContext> EditorContexts =
        new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Run the property's declared UITypeEditor (Windows
    /// runtime path; compile-checked headless). Returns the edited
    /// invariant text, or null when the editor cannot be created /
    /// the user cancelled — the caller falls back to text editing.
    /// The editor receives a fresh instance of the control type as
    /// its context instance (the canvas owns the live visual).</summary>
    private string? TryUiTypeEditor(FrmControl control,
        PropertyDescriptor descriptor, string current)
    {
        try
        {
            var info = _session?.CustomInfoFor(control);
            if (info?.AssemblyPath is not { } path ||
                !File.Exists(path) ||
                descriptor.EditorTypeName is not { } editorName)
                return null;
            var directory = Path.GetDirectoryName(
                Path.GetFullPath(path))!;
            if (!EditorContexts.TryGetValue(directory, out var context))
            {
                context = new EditorLoadContext(directory);
                EditorContexts[directory] = context;
            }
            System.Reflection.Assembly assembly;
            using (var stream = File.OpenRead(path))
                assembly = context.LoadFromStream(stream);
            var editorType = FindEditorType(context, assembly,
                editorName, directory);
            if (editorType is null ||
                Activator.CreateInstance(editorType) is not UITypeEditor
                    editor)
                return null;
            var controlType = assembly.GetType(info.FullTypeName);
            var instance = controlType is null
                ? null : Activator.CreateInstance(controlType);
            var propertyDescriptor = instance is null
                ? null
                : TypeDescriptor.GetProperties(instance)
                    .Find(descriptor.Name, ignoreCase: true);
            var propertyType = propertyDescriptor?.PropertyType ??
                               typeof(string);
            var converter = propertyDescriptor?.Converter ??
                            TypeDescriptor.GetConverter(propertyType);
            object? value = current.Length == 0 ||
                            CustomValueCodec.IsNothingText(current)
                ? null
                : converter.CanConvertFrom(typeof(string))
                    ? converter.ConvertFromInvariantString(current)
                    : current;
            var services = new EditorServices(FindForm());
            var editorContext = new EditorContext(instance,
                propertyDescriptor, services);
            var result = editor.EditValue(editorContext, services, value);
            if (result is null) return "(none)";
            if (descriptor.Kind == PropertyKind.Collection &&
                result is System.Collections.IEnumerable items &&
                result is not string)
                return string.Join("\n", items.Cast<object?>()
                    .Select(item => item?.ToString() ?? ""));
            if (result is Color color)
                return color.IsNamedColor
                    ? color.Name
                    : $"#{color.A:X2}{color.R:X2}{color.G:X2}{color.B:X2}";
            return converter.CanConvertTo(typeof(string))
                ? converter.ConvertToInvariantString(result)
                : result.ToString();
        }
        catch
        {
            return null; // fall back to the text editor
        }
    }

    private static Type? FindEditorType(
        System.Runtime.Loader.AssemblyLoadContext context,
        System.Reflection.Assembly assembly, string editorName,
        string directory)
    {
        var name = editorName.Replace('+', '.');
        var type = assembly.GetType(name) ??
                   Type.GetType(name + ", System.Windows.Forms") ??
                   Type.GetType(name + ", System.Drawing.Design") ??
                   Type.GetType(name + ", System.Design");
        if (type is not null) return type;
        // Design-time editor assemblies sit next to the control
        // assembly (Foo.Design.dll and friends): probe siblings.
        foreach (var dll in Directory.GetFiles(directory, "*.dll"))
        {
            try
            {
                System.Reflection.Assembly sibling;
                using (var stream = File.OpenRead(dll))
                    sibling = context.LoadFromStream(stream);
                if (sibling.GetType(name) is { } found) return found;
            }
            catch { /* not a loadable design assembly */ }
        }
        return null;
    }

    private sealed class EditorLoadContext
        : System.Runtime.Loader.AssemblyLoadContext
    {
        private readonly string _directory;
        public EditorLoadContext(string directory)
            : base("VB7Editor:" + directory, isCollectible: true) =>
            _directory = directory;

        protected override System.Reflection.Assembly? Load(
            System.Reflection.AssemblyName name)
        {
            var candidate = Path.Combine(_directory, name.Name + ".dll");
            if (!File.Exists(candidate)) return null;
            using var stream = File.OpenRead(candidate);
            return LoadFromStream(stream);
        }
    }

    private sealed class EditorServices :
        IServiceProvider, System.Windows.Forms.Design.IWindowsFormsEditorService
    {
        private readonly Form? _owner;
        private Form? _dropDown;

        public EditorServices(Form? owner) => _owner = owner;

        public object? GetService(Type serviceType) =>
            serviceType == typeof(System.Windows.Forms.Design.IWindowsFormsEditorService)
                ? this : null;

        public DialogResult ShowDialog(Form dialog) =>
            dialog.ShowDialog(_owner);

        public void DropDownControl(Control control)
        {
            _dropDown = new Form
            {
                FormBorderStyle = FormBorderStyle.None,
                StartPosition = FormStartPosition.Manual,
                ShowInTaskbar = false,
                Size = control.Size,
            };
            control.Dock = DockStyle.Fill;
            _dropDown.Controls.Add(control);
            _dropDown.Deactivate += (_, _) => CloseDropDown();
            _dropDown.Show(_owner);
        }

        public void CloseDropDown()
        {
            _dropDown?.Close();
            _dropDown = null;
        }
    }

    private sealed class EditorContext : ITypeDescriptorContext
    {
        private readonly IServiceProvider _services;

        public EditorContext(object? instance,
            System.ComponentModel.PropertyDescriptor? property,
            IServiceProvider services)
        {
            Instance = instance;
            PropertyDescriptor = property;
            _services = services;
        }

        public IContainer? Container => null;
        public object? Instance { get; }
        public System.ComponentModel.PropertyDescriptor?
            PropertyDescriptor { get; }
        public object? GetService(Type serviceType) =>
            _services.GetService(serviceType);
        public bool OnComponentChanging() => true;
        public void OnComponentChanged() { }
    }

    private void RefreshEventGrid()
    {
        _eventGrid.Rows.Clear();
        if (_session?.PrimarySelection is not { } control) return;
        var filter = _propertySearch.Text.Trim();
        foreach (var row in _session.GetEventRows(control))
        {
            if (filter.Length > 0 &&
                !row.Descriptor.Name.Contains(filter,
                    StringComparison.OrdinalIgnoreCase) &&
                !row.Descriptor.Parameters.Contains(filter,
                    StringComparison.OrdinalIgnoreCase) &&
                !(row.Descriptor.Description?.Contains(filter,
                    StringComparison.OrdinalIgnoreCase) ?? false))
                continue;
            var index = _eventGrid.Rows.Add(
                row.Descriptor.Name + (row.Descriptor.IsDefault ? " ★" : ""),
                row.HandlerName,
                row.Exists ? "●" : "");
            _eventGrid.Rows[index].Tag = row;
            _eventGrid.Rows[index].Cells[0].ToolTipText =
                row.Descriptor.Name + "(" +
                row.Descriptor.Parameters + ")" +
                (row.Descriptor.Description is { } description
                    ? "\n" + description : "") +
                (row.Descriptor.Browsable
                    ? "" : "\n(Browsable = False in the original; " +
                           "shown because VB7 does not hide members.)");
            if (row.Exists)
            {
                _eventGrid.Rows[index].Cells[1].Style.Font = Theme.UiBold;
                _eventGrid.Rows[index].Cells[2].Style.ForeColor =
                    Theme.Accent;
            }
            else
            {
                _eventGrid.Rows[index].Cells[1].Style.ForeColor =
                    Theme.Muted;
            }
        }
    }
}

/// <summary>Numeric spin editor cell for Integer/Number properties
/// (VS-style up/down in the value column). Value stays text so the
/// session's VB6 number parsing remains the single validator.</summary>
internal sealed class DataGridViewNumericUpDownCell : DataGridViewTextBoxCell
{
    public int DecimalPlaces { get; set; }

    public override Type EditType => typeof(NumericUpDownEditingControl);
    public override Type ValueType => typeof(string);
    public override object DefaultNewRowValue => "";

    public override void InitializeEditingControl(int rowIndex,
        object? initialFormattedValue,
        DataGridViewCellStyle dataGridViewCellStyle)
    {
        base.InitializeEditingControl(rowIndex, initialFormattedValue,
            dataGridViewCellStyle);
        if (DataGridView?.EditingControl is NumericUpDownEditingControl editor)
        {
            editor.DecimalPlaces = DecimalPlaces;
            editor.Increment = DecimalPlaces > 0 ? 0.1m : 1m;
            editor.Minimum = -100000000m;
            editor.Maximum = 100000000m;
            editor.Text = initialFormattedValue?.ToString() ?? "";
            if (decimal.TryParse(editor.Text,
                    System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out var value))
                editor.Value = Math.Clamp(value, editor.Minimum,
                    editor.Maximum);
        }
    }

    protected override object? GetValue(int rowIndex) =>
        base.GetValue(rowIndex)?.ToString() ?? "";
}

internal sealed class NumericUpDownEditingControl :
    NumericUpDown, IDataGridViewEditingControl
{
    private bool _valueChanged;

    public DataGridView? EditingControlDataGridView { get; set; }
    public int EditingControlRowIndex { get; set; }
    public bool EditingControlValueChanged
    {
        get => _valueChanged;
        set => _valueChanged = value;
    }
    public Cursor EditingPanelCursor => Cursors.IBeam;
    // WinForms reference assemblies annotate this setter
    // inconsistently; the implementation is null-safe either way.
#pragma warning disable CS8769
    object IDataGridViewEditingControl.EditingControlFormattedValue
    {
        get => GetEditingControlFormattedValue(
            DataGridViewDataErrorContexts.Formatting);
        set => Text = value?.ToString() ?? "";
    }
#pragma warning restore CS8769
    public bool RepositionEditingControlOnValueChange => false;

    public object GetEditingControlFormattedValue(
        DataGridViewDataErrorContexts context) =>
        Value.ToString(System.Globalization.CultureInfo.InvariantCulture);

    public void PrepareEditingControlForEdit(bool selectAll)
    {
        if (selectAll) Select(0, Text.Length);
    }

    public bool EditingControlWantsInputKey(Keys keyData,
        bool dataGridViewWantsInputKey) =>
        keyData is Keys.Up or Keys.Down or Keys.Left or Keys.Right ||
        !dataGridViewWantsInputKey;

    public void ApplyCellStyleToEditingControl(
        DataGridViewCellStyle dataGridViewCellStyle)
    {
        Font = dataGridViewCellStyle.Font;
        ForeColor = dataGridViewCellStyle.ForeColor;
        BackColor = dataGridViewCellStyle.BackColor;
    }

    protected override void OnValueChanged(EventArgs e)
    {
        base.OnValueChanged(e);
        _valueChanged = true;
        EditingControlDataGridView?.NotifyCurrentCellDirty(true);
    }

    protected override void OnTextChanged(EventArgs e)
    {
        base.OnTextChanged(e);
        _valueChanged = true;
        EditingControlDataGridView?.NotifyCurrentCellDirty(true);
    }
}
