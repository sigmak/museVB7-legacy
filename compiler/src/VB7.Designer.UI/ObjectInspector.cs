using VB7.Compiler;

namespace VB7.Designer;

// ---------------------------------------------------------------------
// Object Inspector (phase 3B; extracted from VB7.Designer MainForm in
// phase 4 so the standalone designer and the integrated IDE share
// it): object selector combo, property search, Properties / Events
// tabs. Editing goes through DesignerSession.SetPropertyFromText;
// double-clicking an event raises HandlerRequested (host ensures the
// stub and shows the code). Double-clicking a color property opens
// the color dialog.
//
// The inspector subscribes to the session's Changed event itself;
// SetSession unsubscribes the old session. SetSession(null) clears
// the inspector (IDE: no design tab active).
// ---------------------------------------------------------------------

public sealed class ObjectInspector : Panel
{
    private DesignerSession? _session;
    private readonly ComboBox _objectSelector = new();
    private readonly TextBox _propertySearch = new();
    private readonly DataGridView _propertyGrid = new();
    private readonly DataGridView _eventGrid = new();
    private string _objectListKey = "";
    private bool _refreshing;

    /// <summary>Event row double-clicked: create/open this handler.</summary>
    public event Action<FrmControl, string>? HandlerRequested;

    public ObjectInspector()
    {
        Width = 300;
        BackColor = Theme.Surface;
        Padding = new Padding(8);
        Font = Theme.Ui;
        Build();
    }

    /// <summary>True while a property cell is being edited, so hosts
    /// can leave keyboard shortcuts (Delete, arrows…) to the grid.</summary>
    public bool IsEditing => _propertyGrid.IsCurrentCellInEditMode;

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
        var title = new Label
        {
            Text = "Object Inspector",
            Font = Theme.UiBold,
            ForeColor = Theme.Text,
            Dock = DockStyle.Top,
            Height = 22,
        };
        _objectSelector.DropDownStyle = ComboBoxStyle.DropDownList;
        _objectSelector.Font = Theme.Ui;
        _objectSelector.Dock = DockStyle.Top;
        _objectSelector.SelectedIndexChanged += (_, _) =>
        {
            if (_refreshing || _session is null) return;
            if (_objectSelector.SelectedItem is ControlChoice choice)
                _session.Select(choice.Control);
        };
        _propertySearch.PlaceholderText = "Search properties…";
        _propertySearch.Font = Theme.Ui;
        _propertySearch.Dock = DockStyle.Top;
        _propertySearch.TextChanged += (_, _) => RefreshPropertyGrid();

        var tabs = new TabControl
        {
            Dock = DockStyle.Fill,
            Font = Theme.Ui,
        };
        var propertiesTab = new TabPage("Properties");
        var eventsTab = new TabPage("Events");
        StyleGrid(_propertyGrid);
        StyleGrid(_eventGrid);
        _propertyGrid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "Name", HeaderText = "Property", Width = 118,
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
        propertiesTab.Controls.Add(_propertyGrid);

        _eventGrid.Columns.Add(new DataGridViewTextBoxColumn
        {
            Name = "Event", HeaderText = "Event", Width = 104,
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
        eventsTab.Controls.Add(_eventGrid);
        tabs.TabPages.Add(propertiesTab);
        tabs.TabPages.Add(eventsTab);

        Controls.Add(tabs);
        Controls.Add(_propertySearch);
        Controls.Add(_objectSelector);
        Controls.Add(title);
    }

    private static void StyleGrid(DataGridView grid)
    {
        grid.Dock = DockStyle.Fill;
        grid.Font = Theme.Ui;
        grid.BackgroundColor = Theme.Surface;
        grid.BorderStyle = BorderStyle.None;
        grid.RowHeadersVisible = false;
        grid.AllowUserToAddRows = false;
        grid.AllowUserToDeleteRows = false;
        grid.AllowUserToResizeRows = false;
        grid.SelectionMode = DataGridViewSelectionMode.CellSelect;
        grid.ColumnHeadersDefaultCellStyle.BackColor = Theme.Background;
        grid.ColumnHeadersDefaultCellStyle.Font = Theme.UiBold;
        grid.EnableHeadersVisualStyles = false;
        grid.RowTemplate.Height = 22;
    }

    private sealed record ControlChoice(FrmControl Control)
    {
        public override string ToString() =>
            $"{Control.Name}  ({Control.ShortType})";
    }

    /// <summary>Re-read the session into selector + grids. Called
    /// automatically on session Changed; hosts may call it too.</summary>
    public void RefreshInspector()
    {
        RefreshObjectSelector();
        if (!_propertyGrid.IsCurrentCellInEditMode)
            RefreshPropertyGrid();
        RefreshEventGrid();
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

        if (Matches("Name"))
        {
            var row = _propertyGrid.Rows[_propertyGrid.Rows.Add(
                "Name", control.Name)];
            row.Tag = "Name";
            row.Cells[0].Style.Font = Theme.UiBold;
        }
        foreach (var property in _session.GetPropertyRows(control))
        {
            if (!Matches(property.Descriptor.Name)) continue;
            var index = _propertyGrid.Rows.Add();
            var row = _propertyGrid.Rows[index];
            row.Tag = property.Descriptor.Name;
            row.Cells[0].Value = property.Descriptor.Name;
            if (!property.IsSet)
                row.Cells[0].Style.ForeColor = Theme.Muted;
            row.Cells[1] = ValueCell(property);
        }
    }

    private static DataGridViewCell ValueCell(PropertyRow property)
    {
        var descriptor = property.Descriptor;
        if (descriptor.Kind is PropertyKind.Boolean or PropertyKind.Enum)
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
                    cell.Items.Add(descriptor.ChoiceText(i));
            }
            if (!cell.Items.Contains(property.Text))
                cell.Items.Add(property.Text);
            cell.Value = property.Text;
            return cell;
        }
        return new DataGridViewTextBoxCell { Value = property.Text };
    }

    private void OnPropertyEdited(object? sender, DataGridViewCellEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex != 1 || _session is null) return;
        var control = _session.PrimarySelection;
        if (control is null) return;
        var row = _propertyGrid.Rows[e.RowIndex];
        if (row.Tag is not string name) return;
        var text = row.Cells[1].Value?.ToString() ?? "";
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
        var descriptor = ControlCatalog.FindProperty(control.ShortType, name);
        if (descriptor?.Kind != PropertyKind.Color) return;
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

    private void RefreshEventGrid()
    {
        _eventGrid.Rows.Clear();
        if (_session?.PrimarySelection is not { } control) return;
        foreach (var row in _session.GetEventRows(control))
        {
            var index = _eventGrid.Rows.Add(
                row.Descriptor.Name + (row.Descriptor.IsDefault ? " ★" : ""),
                row.HandlerName,
                row.Exists ? "●" : "");
            _eventGrid.Rows[index].Tag = row;
            if (row.Exists)
                _eventGrid.Rows[index].Cells[2].Style.ForeColor = Theme.Accent;
        }
    }
}
