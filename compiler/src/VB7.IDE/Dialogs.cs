using System.Text.RegularExpressions;
using VB7.Compiler;
using VB7.Designer;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// IDE dialogs (roadmap phase 4): New Project, Project Properties,
// Find/Replace, Go to Line, plus small input/remove prompts. All in
// the shared flat Theme; no VB6-replica chrome.
// ---------------------------------------------------------------------

internal static class DialogHelpers
{
    public static Form BaseForm(string title, int width, int height) =>
        new()
        {
            Text = title,
            Font = Theme.Ui,
            BackColor = Theme.Surface,
            Size = new Size(width, height),
            MinimumSize = new Size(width, height),
            StartPosition = FormStartPosition.CenterParent,
            AutoScaleMode = AutoScaleMode.Dpi,
        };

    public static Button MakeButton(string text, bool primary = false)
    {
        var button = new Button
        {
            Text = text,
            Width = 96,
            Height = 30,
            FlatStyle = FlatStyle.Flat,
            Font = primary ? Theme.UiBold : Theme.Ui,
            ForeColor = primary ? Color.White : Theme.Text,
            BackColor = primary ? Theme.Accent : Theme.Background,
            Cursor = Cursors.Hand,
        };
        button.FlatAppearance.BorderColor = Theme.Border;
        return button;
    }

    public static Label MakeLabel(string text) => new()
    {
        Text = text,
        Font = Theme.Ui,
        ForeColor = Theme.Text,
        AutoSize = true,
    };

    public static Panel ButtonBar(params Button[] buttons)
    {
        var bar = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 48,
            BackColor = Theme.Background,
            Padding = new Padding(10),
        };
        var flow = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.RightToLeft,
        };
        foreach (var button in buttons) flow.Controls.Add(button);
        bar.Controls.Add(flow);
        return bar;
    }
}

/// <summary>Single-line text prompt (add/rename item).</summary>
internal static class InputDialog
{
    public static string? Show(IWin32Window owner, string title,
        string prompt, string initial)
    {
        using var dialog = DialogHelpers.BaseForm(title, 380, 170);
        var label = DialogHelpers.MakeLabel(prompt);
        label.Location = new Point(16, 14);
        var textBox = new TextBox
        {
            Text = initial,
            Font = Theme.Ui,
            Location = new Point(16, 40),
            Width = 332,
        };
        textBox.SelectAll();
        var ok = DialogHelpers.MakeButton("OK", primary: true);
        ok.DialogResult = DialogResult.OK;
        var cancel = DialogHelpers.MakeButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;
        dialog.Controls.Add(DialogHelpers.ButtonBar(ok, cancel));
        dialog.Controls.Add(textBox);
        dialog.Controls.Add(label);
        dialog.AcceptButton = ok;
        dialog.CancelButton = cancel;
        dialog.Shown += (_, _) => textBox.Focus();
        return dialog.ShowDialog(owner) == DialogResult.OK
            ? textBox.Text.Trim() : null;
    }
}

/// <summary>Remove-item confirmation with a delete-file choice.</summary>
internal static class RemoveItemDialog
{
    public static (bool Confirmed, bool DeleteFile) Show(
        IWin32Window owner, string itemName, string fileName)
    {
        using var dialog = DialogHelpers.BaseForm("Remove Item", 420, 200);
        var label = DialogHelpers.MakeLabel(
            $"Remove '{itemName}' from the project?");
        label.Location = new Point(16, 16);
        var deleteCheck = new CheckBox
        {
            Text = $"Also delete the file ({fileName}) from disk",
            Font = Theme.Ui,
            ForeColor = Theme.Text,
            Location = new Point(16, 52),
            AutoSize = true,
        };
        var ok = DialogHelpers.MakeButton("Remove", primary: true);
        ok.DialogResult = DialogResult.OK;
        var cancel = DialogHelpers.MakeButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;
        dialog.Controls.Add(DialogHelpers.ButtonBar(ok, cancel));
        dialog.Controls.Add(deleteCheck);
        dialog.Controls.Add(label);
        dialog.AcceptButton = ok;
        dialog.CancelButton = cancel;
        var confirmed = dialog.ShowDialog(owner) == DialogResult.OK;
        return (confirmed, confirmed && deleteCheck.Checked);
    }
}

/// <summary>
/// New Project: template list (Standard EXE for now), project name,
/// location. The project is created in Location\ProjectName (the
/// core's CreateNew takes the project folder itself), shown as a
/// live preview so there is no surprise about where files land.
/// "Open Existing…" picks a .vbp instead; Cancel leaves Choice as
/// StartEmpty (the IDE opens empty, it does not exit). Creating
/// over an existing project of the same name asks first and only
/// then sets Overwrite — never a silent clobber.
/// </summary>
internal sealed class NewProjectDialog : Form
{
    private readonly ListBox _templates = new();
    private readonly TextBox _name = new();
    private readonly TextBox _location = new();
    private readonly Label _preview = new();
    private readonly Label _error = new();

    public NewProjectDialog()
    {
        Text = "New Project — VB7";
        Font = Theme.Ui;
        BackColor = Theme.Surface;
        Size = new Size(560, 420);
        MinimumSize = new Size(560, 420);
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleMode = AutoScaleMode.Dpi;

        var title = new Label
        {
            Text = "Create a new project",
            Font = new Font("Segoe UI", 14f, FontStyle.Bold),
            ForeColor = Theme.Text,
            Location = new Point(20, 16),
            AutoSize = true,
        };
        var templateLabel = DialogHelpers.MakeLabel("Template");
        templateLabel.Location = new Point(20, 56);
        _templates.Location = new Point(20, 80);
        _templates.Size = new Size(240, 120);
        _templates.Font = Theme.Ui;
        _templates.BorderStyle = BorderStyle.FixedSingle;
        _templates.Items.Add("Standard EXE");
        _templates.SelectedIndex = 0;
        var templateHint = new Label
        {
            Text = "A Windows Forms application:\none form (Form1) with a label\nand a button, ready to run (F5).",
            Font = Theme.UiSmall,
            ForeColor = Theme.Muted,
            Location = new Point(280, 84),
            AutoSize = true,
        };

        var nameLabel = DialogHelpers.MakeLabel("Project name");
        nameLabel.Location = new Point(20, 216);
        _name.Text = "Project1";
        _name.Font = Theme.Ui;
        _name.Location = new Point(20, 240);
        _name.Width = 240;
        _name.TextChanged += (_, _) => UpdatePreview();

        var locationLabel = DialogHelpers.MakeLabel("Location");
        locationLabel.Location = new Point(280, 216);
        _location.Text = DefaultLocation();
        _location.Font = Theme.Ui;
        _location.Location = new Point(280, 240);
        _location.Width = 180;
        _location.TextChanged += (_, _) => UpdatePreview();
        var browse = DialogHelpers.MakeButton("Browse…");
        browse.Width = 72;
        browse.Location = new Point(468, 238);
        browse.Click += (_, _) =>
        {
            using var picker = new FolderBrowserDialog
            {
                Description = "Choose where the project folder is created",
                SelectedPath = Directory.Exists(_location.Text)
                    ? _location.Text : DefaultLocation(),
            };
            if (picker.ShowDialog(this) == DialogResult.OK)
                _location.Text = picker.SelectedPath;
        };

        _preview.Font = Theme.UiSmall;
        _preview.ForeColor = Theme.Muted;
        _preview.Location = new Point(20, 276);
        _preview.AutoSize = true;
        _error.Font = Theme.UiSmall;
        _error.ForeColor = Color.FromArgb(0xB9, 0x1C, 0x1C);
        _error.Location = new Point(20, 318);
        _error.AutoSize = true;

        var create = DialogHelpers.MakeButton("Create", primary: true);
        create.Click += (_, _) =>
        {
            var problem = ValidateInput();
            if (problem is not null)
            {
                _error.Text = problem;
                return;
            }
            var conflicts = ProjectTemplate.FindConflicts(
                ProjectDirectory, ProjectName);
            if (conflicts.Count > 0)
            {
                var answer = MessageBox.Show(this,
                    "A project already exists there:\n" +
                    string.Join("\n", conflicts.Select(
                        c => "- " + Path.GetFileName(c))) +
                    "\n\nOverwrite it? The existing project file " +
                    "and Form1.frm will be replaced.",
                    "New Project — VB7",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                if (answer != DialogResult.Yes) return; // stay open
                Overwrite = true;
            }
            Choice = StartupAction.CreateNew;
            DialogResult = DialogResult.OK;
            Close();
        };
        var openExisting = DialogHelpers.MakeButton("Open Existing…");
        openExisting.Width = 128;
        openExisting.Click += (_, _) =>
        {
            using var picker = new OpenFileDialog
            {
                Filter = "VB6 project (*.vbp)|*.vbp|All files (*.*)|*.*",
                Title = "Open project",
            };
            if (picker.ShowDialog(this) != DialogResult.OK) return;
            SelectedProjectPath = picker.FileName;
            Choice = StartupAction.OpenExisting;
            DialogResult = DialogResult.OK;
            Close();
        };
        var cancel = DialogHelpers.MakeButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;

        Controls.Add(DialogHelpers.ButtonBar(
            create, openExisting, cancel));
        Controls.AddRange(new Control[]
        {
            title, templateLabel, _templates, templateHint,
            nameLabel, _name, locationLabel, _location, browse,
            _preview, _error,
        });
        AcceptButton = create;
        CancelButton = cancel;
        UpdatePreview();
        Shown += (_, _) =>
        {
            _name.Focus();
            _name.SelectAll();
        };
    }

    /// <summary>What the user chose; StartEmpty when cancelled.</summary>
    public StartupAction Choice { get; private set; } =
        StartupAction.StartEmpty;

    /// <summary>The .vbp picked via Open Existing (Choice =
    /// OpenExisting), else null.</summary>
    public string? SelectedProjectPath { get; private set; }

    /// <summary>True when the user confirmed overwriting an
    /// existing project of the same name.</summary>
    public bool Overwrite { get; private set; }

    public string ProjectName => _name.Text.Trim();
    public string ProjectLocation => _location.Text.Trim();

    /// <summary>Folder the project files are created in.</summary>
    public string ProjectDirectory =>
        Path.Combine(ProjectLocation, ProjectName);

    private static string DefaultLocation()
    {
        var documents = Environment.GetFolderPath(
            Environment.SpecialFolder.MyDocuments);
        if (string.IsNullOrEmpty(documents))
            documents = Environment.GetFolderPath(
                Environment.SpecialFolder.UserProfile);
        return Path.Combine(documents, "VB7Projects");
    }

    private string? ValidateInput()
    {
        if (!Regex.IsMatch(ProjectName, @"^[A-Za-z_][A-Za-z0-9_]*$"))
            return $"'{ProjectName}' is not a valid VB6 project name.";
        if (ProjectLocation.Length == 0)
            return "Choose a location for the project.";
        return null;
    }

    private void UpdatePreview()
    {
        _error.Text = "";
        if (ProjectName.Length == 0)
        {
            _preview.Text = "";
            return;
        }
        _preview.Text =
            $"Creates {Path.Combine(ProjectDirectory, ProjectName + ".vbp")}";
        if (ProjectTemplate.FindConflicts(
                ProjectDirectory, ProjectName).Count > 0)
            _preview.Text +=
                "\nA project already exists there — Create will " +
                "ask before overwriting.";
    }
}

/// <summary>Project Properties: name, exe name, startup object,
/// deployment, and version information (VB6 Make tab: file/product
/// version, description, company, copyright, … plus auto-increment
/// on each successful build).</summary>
internal sealed class ProjectPropertiesDialog : Form
{
    private readonly TextBox _name = new();
    private readonly TextBox _exeName = new();
    private readonly ComboBox _startup = new();
    private readonly ComboBox _deployment = new();
    private readonly CheckBox _keepGenerated = new();
    private readonly TextBox _fileVersion = new();
    private readonly TextBox _productVersion = new();
    private readonly TextBox _description = new();
    private readonly TextBox _company = new();
    private readonly TextBox _productName = new();
    private readonly TextBox _copyright = new();
    private readonly TextBox _trademark = new();
    private readonly TextBox _comments = new();
    private readonly CheckBox _autoIncrement = new();
    private readonly PictureBox _iconPreview = new();
    private readonly Label _iconPath = new();
    private readonly ProjectSession _session;
    // Chosen icon source file (copied into the project folder on
    // OK), or null; _iconCleared distinguishes "clear" from
    // "unchanged".
    private string? _iconSourcePath;
    private bool _iconCleared;
    private const string FirstFormChoice = "(First form)";
    private const string SubMainChoice = "Sub Main";

    public ProjectPropertiesDialog(ProjectSession session)
    {
        _session = session;
        Text = "Project Properties";
        Font = Theme.Ui;
        BackColor = Theme.Surface;
        // Modern category-tab layout (2026-12-13 user test: one
        // long fixed-width scroll column clipped at DPI scaling).
        // Resizable; every field stretches with the window; each
        // tab scrolls independently.
        Size = new Size(720, 640);
        MinimumSize = new Size(560, 480);
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = true;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;

        static TableLayoutPanel FieldGrid()
        {
            var grid = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                Padding = new Padding(20, 14, 20, 14),
                BackColor = Theme.Surface,
            };
            grid.ColumnStyles.Add(
                new ColumnStyle(SizeType.Absolute, 220));
            grid.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 100f));
            return grid;
        }
        static TabPage Page(string title, TableLayoutPanel grid)
        {
            var page = new TabPage(title)
            {
                BackColor = Theme.Surface,
                AutoScroll = true,
            };
            page.Controls.Add(grid);
            return page;
        }
        static void AddRow(TableLayoutPanel grid, string label,
            Control field)
        {
            var row = grid.RowCount++;
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            var caption = DialogHelpers.MakeLabel(label);
            caption.AutoSize = false;
            caption.Dock = DockStyle.Fill;
            caption.TextAlign = ContentAlignment.MiddleLeft;
            field.Dock = DockStyle.Fill;
            field.Font = Theme.Ui;
            field.Margin = new Padding(0, 4, 0, 4);
            grid.Controls.Add(caption, 0, row);
            grid.Controls.Add(field, 1, row);
        }
        static void AddCheckRow(TableLayoutPanel grid, CheckBox check)
        {
            var row = grid.RowCount++;
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            check.Font = Theme.Ui;
            check.ForeColor = Theme.Text;
            check.Dock = DockStyle.Fill;
            check.TextAlign = ContentAlignment.MiddleLeft;
            grid.SetColumnSpan(check, 2);
            grid.Controls.Add(check, 0, row);
        }
        static void AddHintRow(TableLayoutPanel grid, string text)
        {
            var row = grid.RowCount++;
            grid.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            var hint = DialogHelpers.MakeLabel(text);
            hint.AutoSize = false;
            hint.Dock = DockStyle.Fill;
            hint.ForeColor = Theme.Muted;
            hint.Font = Theme.UiSmall;
            grid.SetColumnSpan(hint, 2);
            grid.Controls.Add(hint, 0, row);
        }

        // ---- General ------------------------------------------------
        var general = FieldGrid();
        _name.Text = session.Project.Name;
        AddRow(general, "Project name", _name);
        _exeName.Text = session.Project.ExeName ?? "";
        AddRow(general, "Executable name", _exeName);
        AddHintRow(general,
            "Executable name blank = project name.");

        // Program icon: .ico picker + preview. Unset = startup
        // form icon, else the VB7 default (preview shows default).
        var iconRow = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 4,
            RowCount = 1,
            Margin = new Padding(0),
        };
        iconRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Absolute, 40));
        iconRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 100f));
        iconRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Absolute, 110));
        iconRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Absolute, 90));
        _iconPreview.Size = new Size(32, 32);
        _iconPreview.SizeMode = PictureBoxSizeMode.StretchImage;
        _iconPreview.BorderStyle = BorderStyle.FixedSingle;
        _iconPreview.BackColor = Theme.Background;
        _iconPreview.Anchor = AnchorStyles.Left;
        _iconPath.Font = Theme.Ui;
        _iconPath.ForeColor = Theme.Text;
        _iconPath.AutoSize = false;
        _iconPath.Dock = DockStyle.Fill;
        _iconPath.TextAlign = ContentAlignment.MiddleLeft;
        _iconPath.AutoEllipsis = true;
        var browseIcon = DialogHelpers.MakeButton("Browse…");
        browseIcon.Dock = DockStyle.Fill;
        browseIcon.Click += (_, _) => BrowseIcon();
        var clearIcon = DialogHelpers.MakeButton("Clear");
        clearIcon.Dock = DockStyle.Fill;
        clearIcon.Click += (_, _) =>
        {
            _iconSourcePath = null;
            _iconCleared = true;
            RefreshIconPreview();
        };
        iconRow.Controls.Add(_iconPreview, 0, 0);
        iconRow.Controls.Add(_iconPath, 1, 0);
        iconRow.Controls.Add(browseIcon, 2, 0);
        iconRow.Controls.Add(clearIcon, 3, 0);
        AddRow(general, "Program icon (.ico)", iconRow);
        AddHintRow(general,
            "Blank = startup form icon, else the VB7 default.");
        RefreshIconPreview();

        _startup.DropDownStyle = ComboBoxStyle.DropDownList;
        _startup.Items.Add(FirstFormChoice);
        _startup.Items.Add(SubMainChoice);
        foreach (var doc in session.Documents.Where(
                     d => d.Item.Kind == ProjectItemKind.Form))
            _startup.Items.Add(doc.Item.Name);
        _startup.SelectedItem = session.Project.Startup ?? FirstFormChoice;
        if (_startup.SelectedIndex < 0) _startup.SelectedIndex = 0;
        AddRow(general, "Startup object", _startup);

        // ---- Build ----------------------------------------------------
        var build = FieldGrid();
        _deployment.DropDownStyle = ComboBoxStyle.DropDownList;
        foreach (var mode in DeploymentModes.All)
            _deployment.Items.Add(mode.Label());
        _deployment.SelectedIndex =
            DeploymentModes.All.ToList().IndexOf(session.Project.Deployment);
        AddRow(build, "Deployment (Make output)", _deployment);
        AddHintRow(build,
            "framework (default) is smallest and needs the .NET 10 " +
            "Desktop Runtime; single-file / self-contained forms " +
            "are for handing the program to another PC. A 32-bit " +
            "OCX project builds win-x86 in every form.");
        _keepGenerated.Text =
            "Keep generated C# in the output folder " +
            "(default: obj\\ next to the project)";
        _keepGenerated.Checked = session.Project.KeepGenerated;
        AddCheckRow(build, _keepGenerated);

        // ---- Version Information (VB6 Make tab) ----------------------
        var versionGrid = FieldGrid();
        var version = session.Project.Version;
        _fileVersion.Text = version.FileVersionText;
        AddRow(versionGrid, "File version", _fileVersion);
        AddHintRow(versionGrid,
            "Major.Minor.Revision, e.g. 1.0.0.");
        _productVersion.Text = version.ProductVersion ?? "";
        AddRow(versionGrid, "Product version", _productVersion);
        AddHintRow(versionGrid, "Blank = file version.");
        _description.Text = version.FileDescription ?? "";
        AddRow(versionGrid, "File description", _description);
        _company.Text = version.Company ?? "";
        AddRow(versionGrid, "Company name", _company);
        _productName.Text = version.ProductName ?? "";
        AddRow(versionGrid, "Product name", _productName);
        _copyright.Text = version.Copyright ?? "";
        AddRow(versionGrid, "Legal copyright", _copyright);
        _trademark.Text = version.Trademark ?? "";
        AddRow(versionGrid, "Legal trademarks", _trademark);
        _comments.Text = version.Comments ?? "";
        AddRow(versionGrid, "Comments", _comments);
        _autoIncrement.Text =
            "Auto-increment revision on each successful build " +
            "(1.0.0 → 1.0.1 → …)";
        _autoIncrement.Checked = session.Project.AutoIncrementVersion;
        AddCheckRow(versionGrid, _autoIncrement);
        AddHintRow(versionGrid,
            "Shown in the exe Windows file properties. Stored in " +
            "the .vbp Version* keys (VB6-compatible).");

        var tabs = new TabControl { Dock = DockStyle.Fill, Font = Theme.Ui };
        tabs.TabPages.AddRange(new[]
        {
            Page("General", general),
            Page("Build", build),
            Page("Version Information", versionGrid),
        });
        var ok = DialogHelpers.MakeButton("OK", primary: true);
        ok.DialogResult = DialogResult.OK;
        var cancel = DialogHelpers.MakeButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;
        Controls.Add(tabs);
        Controls.Add(DialogHelpers.ButtonBar(ok, cancel));
        AcceptButton = ok;
        CancelButton = cancel;
    }

    private void BrowseIcon()
    {
        using var dialog = new OpenFileDialog
        {
            Title = "Program icon",
            Filter = "Icon files (*.ico)|*.ico|All files (*.*)|*.*",
            CheckFileExists = true,
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            // Validate now so OK never accepts a non-icon.
            IcoFile.Load(dialog.FileName, "Chosen icon");
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "Project Properties",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        _iconSourcePath = dialog.FileName;
        _iconCleared = false;
        RefreshIconPreview();
    }

    private void RefreshIconPreview()
    {
        var path = _iconSourcePath ??
            (_iconCleared ? null : _session.ProjectIconPath);
        _iconPath.Text = _iconSourcePath is not null
            ? Path.GetFileName(_iconSourcePath)
            : _iconCleared || _session.Project.Icon is null
                ? "(default)"
                : _session.Project.Icon +
                  (path is not null && File.Exists(path)
                      ? "" : " (not found)");
        try
        {
            var bytes = path is not null && File.Exists(path)
                ? File.ReadAllBytes(path)
                : DefaultIcon.Bytes;
            using var stream = new MemoryStream(bytes);
            using var icon = new Icon(stream, 32, 32);
            _iconPreview.Image?.Dispose();
            _iconPreview.Image = icon.ToBitmap();
        }
        catch
        {
            _iconPreview.Image?.Dispose();
            _iconPreview.Image = null; // placeholder: empty box
        }
    }

    /// <summary>Chosen icon source file to import on OK, or null.</summary>
    public string? IconSourcePath => _iconSourcePath;

    /// <summary>True when the user cleared the project icon.</summary>
    public bool IconCleared => _iconCleared;

    public string ProjectName => _name.Text.Trim();
    public string? ExeName =>
        _exeName.Text.Trim().Length == 0 ? null : _exeName.Text.Trim();
    public string? Startup =>
        _startup.SelectedItem as string == FirstFormChoice
            ? null
            : _startup.SelectedItem as string;
    public DeploymentMode Deployment =>
        DeploymentModes.All[Math.Max(0, _deployment.SelectedIndex)];
    public bool KeepGenerated => _keepGenerated.Checked;
    public bool AutoIncrementVersion => _autoIncrement.Checked;

    /// <summary>Version fields as a VersionInfo, or null when the
    /// file-version text is not Major.Minor.Revision.</summary>
    public VersionInfo? Version
    {
        get
        {
            var parsed = VersionInfo.ParseVersionText(_fileVersion.Text);
            if (parsed is null) return null;
            static string? NullIfBlank(TextBox box) =>
                box.Text.Trim().Length == 0 ? null : box.Text.Trim();
            return new VersionInfo(
                parsed.Value.Major, parsed.Value.Minor,
                parsed.Value.Revision,
                Comments: NullIfBlank(_comments),
                Company: NullIfBlank(_company),
                FileDescription: NullIfBlank(_description),
                Copyright: NullIfBlank(_copyright),
                Trademark: NullIfBlank(_trademark),
                ProductName: NullIfBlank(_productName),
                ProductVersion: NullIfBlank(_productVersion));
        }
    }
}

/// <summary>
/// Modeless Find/Replace: operates on the active document's editor
/// (switching a form to its Code tab first). Logic lives in
/// VB7.IDE.Core.FindReplace via CodeEditor.
/// </summary>
internal sealed class FindReplaceDialog : Form
{
    private readonly Func<DocumentView?> _activeView;
    private readonly Action<string> _status;
    private readonly TextBox _search = new();
    private readonly TextBox _replacement = new();
    private readonly CheckBox _matchCase = new();
    private readonly CheckBox _wholeWord = new();
    private readonly Label _message = new();

    public FindReplaceDialog(Func<DocumentView?> activeView,
        Action<string> status)
    {
        _activeView = activeView;
        _status = status;
        Text = "Find and Replace";
        Font = Theme.Ui;
        BackColor = Theme.Surface;
        Size = new Size(440, 280);
        MinimumSize = new Size(440, 280);
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        ShowInTaskbar = false;
        KeyPreview = true;
        KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Escape) Hide();
        };

        var findLabel = DialogHelpers.MakeLabel("Find");
        findLabel.Location = new Point(16, 14);
        _search.Font = Theme.Ui;
        _search.Location = new Point(16, 38);
        _search.Width = 392;
        var replaceLabel = DialogHelpers.MakeLabel("Replace with");
        replaceLabel.Location = new Point(16, 70);
        _replacement.Font = Theme.Ui;
        _replacement.Location = new Point(16, 94);
        _replacement.Width = 392;

        _matchCase.Text = "Match case";
        _matchCase.Font = Theme.Ui;
        _matchCase.Location = new Point(16, 128);
        _matchCase.AutoSize = true;
        _wholeWord.Text = "Whole word";
        _wholeWord.Font = Theme.Ui;
        _wholeWord.Location = new Point(140, 128);
        _wholeWord.AutoSize = true;

        _message.Font = Theme.UiSmall;
        _message.ForeColor = Theme.Muted;
        _message.Location = new Point(16, 156);
        _message.AutoSize = true;

        var findNext = DialogHelpers.MakeButton("Find Next", primary: true);
        findNext.Click += (_, _) => DoFindNext();
        var replace = DialogHelpers.MakeButton("Replace");
        replace.Click += (_, _) => DoReplace();
        var replaceAll = DialogHelpers.MakeButton("Replace All");
        replaceAll.Click += (_, _) => DoReplaceAll();
        var close = DialogHelpers.MakeButton("Close");
        close.Click += (_, _) => Hide();

        _search.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                DoFindNext();
            }
        };
        _replacement.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                DoReplace();
            }
        };

        Controls.Add(DialogHelpers.ButtonBar(
            findNext, replace, replaceAll, close));
        Controls.AddRange(new Control[]
        {
            findLabel, _search, replaceLabel, _replacement,
            _matchCase, _wholeWord, _message,
        });
    }

    public void ShowFor(bool replace, IWin32Window owner)
    {
        if (!Visible) Show(owner);
        else BringToFront();
        var box = replace ? _replacement : _search;
        box.Focus();
        box.SelectAll();
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        // Modeless helper: closing hides it for reuse, unless the
        // whole IDE is going away.
        if (e.CloseReason == CloseReason.UserClosing)
        {
            e.Cancel = true;
            Hide();
        }
        base.OnFormClosing(e);
    }

    private DocumentView? ActiveCodeView()
    {
        var view = _activeView();
        if (view is null)
        {
            _message.Text = "No document is open.";
            return null;
        }
        view.ShowCode();
        return view;
    }

    private void DoFindNext()
    {
        if (ActiveCodeView() is not { } view) return;
        var found = view.Editor.FindNext(
            _search.Text, _matchCase.Checked, _wholeWord.Checked);
        _message.Text = found ? "" : $"Not found: {_search.Text}";
        if (!found) _status($"Not found: {_search.Text}");
    }

    private void DoReplace()
    {
        if (ActiveCodeView() is not { } view) return;
        var replaced = view.Editor.ReplaceCurrent(
            _search.Text, _replacement.Text,
            _matchCase.Checked, _wholeWord.Checked);
        _message.Text = replaced ? "Replaced." : "";
    }

    private void DoReplaceAll()
    {
        if (ActiveCodeView() is not { } view) return;
        var count = view.Editor.ReplaceAll(
            _search.Text, _replacement.Text,
            _matchCase.Checked, _wholeWord.Checked);
        _message.Text = count == 0
            ? $"Not found: {_search.Text}"
            : $"Replaced {count} occurrence(s).";
        _status(_message.Text);
    }
}

/// <summary>
/// Commit prompt (source control v1): shows the changed files and
/// asks for a message. Committing stages the whole project folder;
/// bin/obj are excluded by .gitignore.
/// </summary>
internal static class CommitDialog
{
    public static string? Show(IWin32Window owner,
        IReadOnlyList<string> changedFiles)
    {
        using var dialog = DialogHelpers.BaseForm("Commit", 520, 380);
        var label = DialogHelpers.MakeLabel(
            changedFiles.Count == 0
                ? "No changes to commit."
                : $"{changedFiles.Count} changed file(s) will be " +
                  "staged and committed:");
        label.Location = new Point(16, 14);
        var list = new ListBox
        {
            Font = Theme.UiSmall,
            Location = new Point(16, 40),
            Size = new Size(472, 150),
            BorderStyle = BorderStyle.FixedSingle,
        };
        foreach (var file in changedFiles) list.Items.Add(file);
        var messageLabel = DialogHelpers.MakeLabel("Commit message");
        messageLabel.Location = new Point(16, 202);
        var message = new TextBox
        {
            Font = Theme.Ui,
            Location = new Point(16, 226),
            Size = new Size(472, 56),
            Multiline = true,
            ScrollBars = ScrollBars.Vertical,
        };
        var error = new Label
        {
            Font = Theme.UiSmall,
            ForeColor = Color.FromArgb(0xB9, 0x1C, 0x1C),
            Location = new Point(16, 288),
            AutoSize = true,
        };
        var commit = DialogHelpers.MakeButton("Commit", primary: true);
        commit.Enabled = changedFiles.Count > 0;
        commit.Click += (_, _) =>
        {
            if (message.Text.Trim().Length == 0)
            {
                error.Text = "Enter a commit message.";
                message.Focus();
                return;
            }
            dialog.DialogResult = DialogResult.OK;
            dialog.Close();
        };
        var cancel = DialogHelpers.MakeButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;
        dialog.Controls.Add(DialogHelpers.ButtonBar(commit, cancel));
        dialog.Controls.AddRange(new Control[]
            { label, list, messageLabel, message, error });
        dialog.AcceptButton = commit;
        dialog.CancelButton = cancel;
        dialog.Shown += (_, _) => message.Focus();
        return dialog.ShowDialog(owner) == DialogResult.OK
            ? message.Text.Trim() : null;
    }
}

/// <summary>Go to Line prompt.</summary>
internal static class GoToLineDialog
{
    public static int? Show(IWin32Window owner, int current, int max)
    {
        using var dialog = DialogHelpers.BaseForm("Go to Line", 320, 170);
        var label = DialogHelpers.MakeLabel(
            $"Line number (1–{max}, current {current}):");
        label.Location = new Point(16, 14);
        var number = new NumericUpDown
        {
            Minimum = 1,
            Maximum = Math.Max(1, max),
            Value = Math.Clamp(current, 1, Math.Max(1, max)),
            Font = Theme.Ui,
            Location = new Point(16, 40),
            Width = 120,
        };
        var ok = DialogHelpers.MakeButton("Go", primary: true);
        ok.DialogResult = DialogResult.OK;
        var cancel = DialogHelpers.MakeButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;
        dialog.Controls.Add(DialogHelpers.ButtonBar(ok, cancel));
        dialog.Controls.Add(number);
        dialog.Controls.Add(label);
        dialog.AcceptButton = ok;
        dialog.CancelButton = cancel;
        dialog.Shown += (_, _) =>
        {
            number.Focus();
            number.Select(0, number.Text.Length);
        };
        return dialog.ShowDialog(owner) == DialogResult.OK
            ? (int)number.Value : null;
    }
}

/// <summary>
/// Add Reference dialog (external DLL/OCX, 2026-12-13; stabilized
/// same day), VB6/Delphi style with three tabs:
///   .NET      browse a .dll, see its assembly name/version/types,
///             check WinForms controls for the toolbox Custom group.
///   COM / OCX registered components from the Windows registry
///             (HKCR CLSID/TypeLib, 32-bit WOW6432Node + 64-bit
///             views, searchable, VB6 Components-dialog style) with
///             checkboxes, plus browse-an-.ocx/.dll/.tlb. OCX
///             controls get a toolbox entry and are hosted for
///             real (AxHost + generated wrapper from the type
///             library); a placeholder with the reason is shown
///             only when the OCX is missing/unregistered or its
///             bitness does not match this IDE process.
///   Current   the staged references with remove.
///
/// All state lives in ReferenceDialogState (IDE.Core), staged:
/// tabs render from it and edits write into it, so switching tabs
/// or rebuilding a list (search/filter) never loses checks, and
/// reopening shows the project's current setup pre-filled. OK
/// applies atomically; Cancel leaves the project untouched.
///
/// Registered-list stability (2026-12-13): the registry is read
/// once per dialog into a cached catalog (RegisteredComLoader,
/// generation-guarded); tab switches only re-render the incoming
/// tab, search keystrokes are debounced, and a refresh whose
/// rows/checks are unchanged does not touch the list at all.
/// A refresh that does change rows runs under BeginUpdate/
/// EndUpdate and preserves scroll position and selection, so
/// items no longer flicker, jump, or appear/disappear.
/// </summary>
internal sealed class AddReferenceDialog : Form
{
    private readonly ProjectSession _project;
    private readonly ReferenceDialogState _state;
    private readonly Label _netInfo;
    private readonly CheckedListBox _netControls;
    private readonly TextBox _ocxName;
    private readonly Label _ocxPathLabel;
    private readonly TextBox _comSearch;
    private readonly CheckedListBox _comList;
    private readonly CheckBox _comControlsOnly;
    private readonly Label _comStatus;
    private readonly ListBox _current;
    private readonly RegisteredComLoader _comLoader = new();
    private readonly ProgressBar _comProgress;
    private readonly TabPage _comTab;
    private readonly ToolTip _toolTip = new()
        { InitialDelay = 400, ReshowDelay = 100 };
    private readonly System.Windows.Forms.Timer _comSearchTimer =
        new() { Interval = 150 };
    private IReadOnlyList<RegisteredComComponent> _comShown =
        Array.Empty<RegisteredComComponent>();
    // What the COM list currently shows (row key + checked), so
    // an unchanged refresh can skip touching the control.
    private List<string> _comRendered = new();
    // Checked row keys derived from ReferenceDialogState, cached
    // against the staged-reference signature: recomputed only
    // when staged references actually change, not per keystroke.
    private HashSet<string> _comCheckedKeys = new();
    private string? _comCheckedSignature;
    private List<string> _netRendered = new();
    private bool _refreshing;

    public AddReferenceDialog(ProjectSession project)
    {
        _project = project;
        _state = new ReferenceDialogState(project);
        Text = "Add Reference";
        Font = Theme.Ui;
        BackColor = Theme.Surface;
        // Modern, resizable dialog (2026-12-13 user test: fixed
        // size, no scrollbars, filenames cut off). Docked layout
        // throughout so lists grow with the window at any DPI.
        Size = new Size(920, 740);
        MinimumSize = new Size(720, 540);
        FormBorderStyle = FormBorderStyle.Sizable;
        MaximizeBox = true;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;

        var tabs = new TabControl { Dock = DockStyle.Fill, Font = Theme.Ui };
        tabs.SelectedIndexChanged += (_, _) =>
        {
            _state.SelectedTabIndex = tabs.SelectedIndex;
            _comSearchTimer.Stop();
            switch (tabs.SelectedIndex)
            {
                case 0: RefreshNetControls(); break;
                case 1: RefreshComList(); break;
                default: RefreshCurrent(); break;
            }
        };
        _comSearchTimer.Tick += (_, _) =>
        {
            _comSearchTimer.Stop();
            RefreshComList();
        };

        static TableLayoutPanel PageLayout(int rows)
        {
            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = rows,
                Padding = new Padding(16, 12, 16, 12),
                BackColor = Theme.Surface,
            };
            layout.ColumnStyles.Add(
                new ColumnStyle(SizeType.Percent, 100f));
            return layout;
        }
        static Label WrapLabel(string text, bool muted = false)
        {
            var label = DialogHelpers.MakeLabel(text);
            label.AutoSize = false;
            label.Dock = DockStyle.Fill;
            label.TextAlign = ContentAlignment.MiddleLeft;
            if (muted) label.ForeColor = Theme.Muted;
            return label;
        }
        static CheckedListBox MakeCheckedList() => new()
        {
            Dock = DockStyle.Fill,
            Font = Theme.Ui,
            CheckOnClick = true,
            // Both scrollbars: long type names / file paths must
            // be reachable, not clipped (2026-12-13 user test).
            HorizontalScrollbar = true,
            ScrollAlwaysVisible = true,
            IntegralHeight = false,
            BorderStyle = BorderStyle.FixedSingle,
        };

        // ---- .NET tab -------------------------------------------------
        var netPage = new TabPage(".NET") { BackColor = Theme.Surface };
        var netLayout = PageLayout(5);
        netLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        netLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));
        netLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));
        netLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        netLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        var netBrowse = DialogHelpers.MakeButton("Browse…", primary: true);
        netBrowse.Width = 140;
        netBrowse.Anchor = AnchorStyles.Left | AnchorStyles.Top;
        netBrowse.Click += (_, _) => BrowseDotNet();
        _netInfo = WrapLabel("");
        var netListLabel = WrapLabel(
            "WinForms controls in this assembly (checked = in the " +
            "toolbox Custom group after OK):");
        _netControls = MakeCheckedList();
        _netControls.ItemCheck += (_, e) =>
        {
            if (_refreshing) return;
            var fullType = (string)_netControls.Items[e.Index];
            var chosen = e.NewValue == CheckState.Checked;
            _state.SetDotNetControlChecked(fullType, chosen);
            if (e.Index < _netRendered.Count)
                _netRendered[e.Index] =
                    fullType + (chosen ? "\u001f1" : "\u001f0");
            RefreshCurrent();
        };
        AddItemToolTip(_netControls);
        var netHint = WrapLabel(
            "Browsing stages the reference and pre-checks its " +
            "controls. Nothing is applied until OK; Cancel " +
            "discards every change in this dialog.", muted: true);
        netLayout.Controls.Add(netBrowse, 0, 0);
        netLayout.Controls.Add(_netInfo, 0, 1);
        netLayout.Controls.Add(netListLabel, 0, 2);
        netLayout.Controls.Add(_netControls, 0, 3);
        netLayout.Controls.Add(netHint, 0, 4);
        netPage.Controls.Add(netLayout);

        // ---- COM / OCX tab ---------------------------------------------
        _comTab = new TabPage("COM / OCX (loading…)")
            { BackColor = Theme.Surface };
        var comLayout = PageLayout(6);
        comLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
        comLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
        comLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        comLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
        comLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 118));
        comLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 64));
        var comLabel = WrapLabel(
            "Registered COM/OCX components on this PC (Windows " +
            "registry, 32-bit + 64-bit). Checked = in the project " +
            "after OK; unchecking removes it on OK:");
        var searchRow = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        searchRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 100f));
        searchRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Absolute, 150));
        _comSearch = new TextBox
        {
            Dock = DockStyle.Fill,
            Font = Theme.Ui,
            PlaceholderText = "Search name, ProgID or path…",
            Text = _state.ComSearch,
        };
        _comSearch.TextChanged += (_, _) =>
        {
            _state.ComSearch = _comSearch.Text;
            _comSearchTimer.Stop();
            _comSearchTimer.Start();
        };
        _comControlsOnly = new CheckBox
        {
            Text = "Controls only",
            Dock = DockStyle.Fill,
            Font = Theme.Ui,
            Checked = _state.ComControlsOnly,
            TextAlign = ContentAlignment.MiddleLeft,
        };
        _comControlsOnly.CheckedChanged += (_, _) =>
        {
            _state.ComControlsOnly = _comControlsOnly.Checked;
            RefreshComList();
        };
        searchRow.Controls.Add(_comSearch, 0, 0);
        searchRow.Controls.Add(_comControlsOnly, 1, 0);
        _comList = MakeCheckedList();
        _comList.ItemCheck += (_, e) =>
        {
            if (_refreshing) return;
            var component = _comShown[e.Index];
            var chosen = e.NewValue == CheckState.Checked;
            _state.SetRegisteredComChecked(component, chosen);
            if (chosen) _comCheckedKeys.Add(component.StableKey);
            else _comCheckedKeys.Remove(component.StableKey);
            _comCheckedSignature = ComCheckedSignature();
            if (e.Index < _comRendered.Count)
                _comRendered[e.Index] =
                    RenderedKey(component, chosen);
            RefreshCurrent();
            UpdateComStatus();
        };
        AddItemToolTip(_comList);
        var statusRow = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        statusRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 100f));
        statusRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Absolute, 180));
        _comStatus = WrapLabel("Reading the registry…", muted: true);
        _comProgress = new ProgressBar
        {
            Dock = DockStyle.Fill,
            Style = ProgressBarStyle.Marquee,
            MarqueeAnimationSpeed = 30,
        };
        statusRow.Controls.Add(_comStatus, 0, 0);
        statusRow.Controls.Add(_comProgress, 1, 0);

        var browseLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 3,
            RowCount = 3,
            Margin = new Padding(0),
        };
        browseLayout.ColumnStyles.Add(
            new ColumnStyle(SizeType.Absolute, 150));
        browseLayout.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 100f));
        browseLayout.ColumnStyles.Add(
            new ColumnStyle(SizeType.Absolute, 150));
        browseLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));
        browseLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
        browseLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
        var comBrowseLabel = WrapLabel(
            "Or browse for a file that is not registered:");
        browseLayout.SetColumnSpan(comBrowseLabel, 3);
        var comBrowse = DialogHelpers.MakeButton("Browse…");
        comBrowse.Dock = DockStyle.Fill;
        comBrowse.Click += (_, _) => BrowseOcx();
        _ocxPathLabel = WrapLabel("", muted: true);
        browseLayout.SetColumnSpan(_ocxPathLabel, 2);
        var nameLabel = WrapLabel("Control / library name:");
        _ocxName = new TextBox
        {
            Dock = DockStyle.Fill,
            Font = Theme.Ui,
            Text = _state.OcxName,
        };
        _ocxName.TextChanged += (_, _) =>
            _state.OcxName = _ocxName.Text;
        var comAdd = DialogHelpers.MakeButton("Add Reference");
        comAdd.Dock = DockStyle.Fill;
        comAdd.Click += (_, _) => AddOcx();
        browseLayout.Controls.Add(comBrowseLabel, 0, 0);
        browseLayout.Controls.Add(comBrowse, 0, 1);
        browseLayout.Controls.Add(_ocxPathLabel, 1, 1);
        browseLayout.Controls.Add(nameLabel, 0, 2);
        browseLayout.Controls.Add(_ocxName, 1, 2);
        browseLayout.Controls.Add(comAdd, 2, 2);

        var comInfo = WrapLabel(
            "Added OCX controls join the toolbox Custom group on OK " +
            "and are hosted for real (AxHost) with their actual " +
            "properties/events from the type library. Most OCXs " +
            "are 32-bit: such projects build as win-x86, and the " +
            "designer shows the live control when this IDE runs " +
            "as win-x86; otherwise a labeled placeholder explains " +
            "why. The OCX must be registered (regsvr32) on the " +
            "target PC, as with VB6.", muted: true);
        comLayout.Controls.Add(comLabel, 0, 0);
        comLayout.Controls.Add(searchRow, 0, 1);
        comLayout.Controls.Add(_comList, 0, 2);
        comLayout.Controls.Add(statusRow, 0, 3);
        comLayout.Controls.Add(browseLayout, 0, 4);
        comLayout.Controls.Add(comInfo, 0, 5);
        _comTab.Controls.Add(comLayout);

        // ---- Current tab -------------------------------------------------
        var currentPage = new TabPage("Current")
            { BackColor = Theme.Surface };
        var currentLayout = PageLayout(2);
        currentLayout.RowStyles.Add(
            new RowStyle(SizeType.Percent, 100f));
        currentLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
        _current = new ListBox
        {
            Dock = DockStyle.Fill,
            Font = Theme.Ui,
            HorizontalScrollbar = true,
            ScrollAlwaysVisible = true,
            IntegralHeight = false,
            BorderStyle = BorderStyle.FixedSingle,
        };
        AddItemToolTip(_current);
        var removeRow = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0),
        };
        removeRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Absolute, 140));
        removeRow.ColumnStyles.Add(
            new ColumnStyle(SizeType.Percent, 100f));
        var remove = DialogHelpers.MakeButton("Remove");
        remove.Dock = DockStyle.Fill;
        remove.Click += (_, _) => RemoveSelected();
        var currentHint = WrapLabel(
            "Staged references. OK applies, Cancel discards.",
            muted: true);
        removeRow.Controls.Add(remove, 0, 0);
        removeRow.Controls.Add(currentHint, 1, 0);
        currentLayout.Controls.Add(_current, 0, 0);
        currentLayout.Controls.Add(removeRow, 0, 1);
        currentPage.Controls.Add(currentLayout);

        tabs.TabPages.AddRange(new[] { netPage, _comTab, currentPage });
        var ok = DialogHelpers.MakeButton("OK", primary: true);
        ok.Click += (_, _) => ApplyAndClose();
        var cancel = DialogHelpers.MakeButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;
        Controls.Add(tabs);
        Controls.Add(DialogHelpers.ButtonBar(ok, cancel));
        AcceptButton = ok;
        CancelButton = cancel;

        RefreshNetControls();
        RefreshOcxFields();
        RefreshCurrent();
        // Start the registry enumeration NOW, in the constructor,
        // so results are ready (or visibly loading with progress)
        // when the dialog appears — not after tab switching
        // (2026-12-13 user test). The loader is load-once; the
        // OnLoad call below is then a no-op. Completion resumes
        // on the UI thread and renders the list even while the
        // COM tab is not selected.
        LoadRegisteredCom();
    }

    /// <summary>Full row text as a tooltip: filenames/paths are
    /// confirmable even when the column is narrower than the
    /// text.</summary>
    private void AddItemToolTip(ListBox list)
    {
        list.MouseMove += (_, e) =>
        {
            var index = list.IndexFromPoint(e.Location);
            var text = index >= 0 && index < list.Items.Count
                ? list.Items[index]?.ToString()
                : null;
            if (_toolTip.GetToolTip(list) != text)
                _toolTip.SetToolTip(list, text);
        };
    }

    protected override void OnLoad(EventArgs e)
    {
        base.OnLoad(e);
        LoadRegisteredCom();
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        // Invalidate any in-flight registry load and stop the
        // debounce timer: a completion landing after close must
        // not touch this dialog.
        _comLoader.Close();
        _comSearchTimer.Stop();
        base.OnFormClosed(e);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _comLoader.Close();
            _comSearchTimer.Dispose();
        }
        base.Dispose(disposing);
    }

    private bool _applying;

    private void ApplyAndClose()
    {
        // Reentrancy guard: Apply raises project Changed into
        // IDE refresh handlers; a second OK activation landing
        // during that (double-click, Enter repeat, handler
        // pumping messages) must not apply again on top of
        // itself (StackOverflow report, 2026-12-13).
        if (_applying) return;
        _applying = true;
        try
        {
            _state.Apply();
        }
        catch (Exception ex) when (ex is InvalidDataException or
                                       IOException)
        {
            _applying = false;
            MessageBox.Show(this, ex.Message, "Add Reference",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return; // stay open; project untouched
        }
        DialogResult = DialogResult.OK;
        Close();
    }

    /// <summary>Enumerate registered COM/OCX components off the UI
    /// thread (both registry views can hold thousands of keys),
    /// once per dialog. The loader's generation guard drops a
    /// completion that lands after the dialog closed or after a
    /// newer load; awaiting (instead of BeginInvoke from the
    /// background thread) resumes on the UI thread and cannot
    /// race a not-yet-created/disposed window handle.</summary>
    private async void LoadRegisteredCom()
    {
        bool applied;
        try
        {
            applied = await _comLoader.LoadAsync(
                new WindowsRegisteredComSource());
        }
        catch (Exception ex)
        {
            // LoadAsync turns source failures into loader Error;
            // this is only a last-resort guard for async void.
            if (IsDisposed || _comLoader.IsClosed) return;
            _comProgress.Visible = false;
            _comTab.Text = "COM / OCX";
            _comStatus.Text = "Could not read the registry: " +
                ex.Message + " Browse for a file instead.";
            return;
        }
        if (!applied || IsDisposed || _comLoader.IsClosed) return;
        _comProgress.Visible = false;
        if (_comLoader.Error is { } error)
        {
            _comTab.Text = "COM / OCX";
            _comStatus.Text = error;
            return;
        }
        // Render immediately, whichever tab is selected, and put
        // the count in the tab title so the installed list is
        // visibly there without switching tabs to coax it.
        _comTab.Text = _comLoader.Catalog is { } catalog
            ? $"COM / OCX ({catalog.Components.Count})"
            : "COM / OCX";
        RefreshComList();
    }

    private static string RenderedKey(
        RegisteredComComponent component, bool isChecked) =>
        component.StableKey + (isChecked ? "\u001f1" : "\u001f0");

    private string ComCheckedSignature() => string.Join(
        "\n", _state.References.Select(r => r.Identity));

    /// <summary>Checked row keys, always derived from
    /// ReferenceDialogState (the staged source of truth) but
    /// cached until the staged references change, so search /
    /// tab-switch refreshes do not re-scan every component
    /// against every reference on each keystroke.</summary>
    private HashSet<string> ComCheckedKeys()
    {
        var signature = ComCheckedSignature();
        if (_comCheckedSignature == signature)
            return _comCheckedKeys;
        _comCheckedKeys = new HashSet<string>();
        if (_comLoader.Catalog is { } catalog)
            foreach (var component in catalog.Components)
                if (_state.IsRegisteredComChecked(component))
                    _comCheckedKeys.Add(component.StableKey);
        _comCheckedSignature = signature;
        return _comCheckedKeys;
    }

    private void RefreshComList()
    {
        if (_comLoader.Catalog is null) return;
        var shown = _comLoader.Shown(
            _state.ComSearch, _state.ComControlsOnly);
        var checkedKeys = ComCheckedKeys();
        var rendered = shown
            .Select(c => RenderedKey(
                c, checkedKeys.Contains(c.StableKey)))
            .ToList();
        if (rendered.SequenceEqual(_comRendered))
        {
            _comShown = shown;
            // Tab switch / equivalent search / re-render with
            // the same rows and checks: leave the control (and
            // its scroll position and selection) untouched.
            UpdateComStatus();
            return;
        }
        // Preserve scroll + selection by row identity across a
        // real change (filter narrowed/widened, check changed
        // from the Current tab, catalog just loaded).
        // _comShown still holds the previously rendered rows.
        var topIndex = _comList.TopIndex;
        var selectedIndex = _comList.SelectedIndex;
        var selectedKey = selectedIndex >= 0 &&
                          selectedIndex < _comShown.Count
            ? _comShown[selectedIndex].StableKey
            : null;
        _comShown = shown;
        _refreshing = true;
        _comList.BeginUpdate();
        try
        {
            _comList.Items.Clear();
            foreach (var component in shown)
                _comList.Items.Add(component.DisplayText,
                    checkedKeys.Contains(component.StableKey));
            if (shown.Count > 0)
            {
                var restored = -1;
                if (selectedKey is not null)
                    for (var i = 0; i < shown.Count; i++)
                        if (shown[i].StableKey == selectedKey)
                        { restored = i; break; }
                if (restored >= 0)
                    _comList.SelectedIndex = restored;
                else if (selectedIndex >= 0)
                    _comList.SelectedIndex = Math.Min(
                        selectedIndex, shown.Count - 1);
                _comList.TopIndex = Math.Min(
                    Math.Max(topIndex, 0), shown.Count - 1);
            }
        }
        finally
        {
            _comList.EndUpdate();
            _refreshing = false;
        }
        _comRendered = rendered;
        UpdateComStatus();
    }

    private void UpdateComStatus()
    {
        if (_comLoader.Catalog is not { } catalog) return;
        var checkedKeys = ComCheckedKeys();
        var staged = catalog.Components.Count(
            c => checkedKeys.Contains(c.StableKey));
        var text =
            $"{_comShown.Count} of {catalog.Components.Count} " +
            "registered component(s)" +
            (catalog.SkippedCount > 0
                ? $"; {catalog.SkippedCount} skipped " +
                  "(no server file, or .NET COM-visible — use " +
                  "the .NET tab)"
                : "") +
            $". {staged} checked (applied on OK).";
        if (_comStatus.Text != text) _comStatus.Text = text;
    }

    private void RefreshNetControls()
    {
        var catalog = _state.NetCatalog;
        var info = catalog is null
            ? "Choose a .NET assembly (.dll). Its types become " +
              "usable from VB6 code via DotNet.Call/New, and " +
              "checked WinForms controls join the toolbox Custom " +
              "group."
            : $"{catalog.AssemblyName}  {catalog.Version}\n" +
              $"{_state.NetPath}\n" +
              $"{catalog.Types.Count} public type(s), " +
              $"{catalog.ControlTypes.Count} designable control(s).";
        if (_netInfo.Text != info) _netInfo.Text = info;
        var rendered = catalog is null
            ? new List<string>()
            : catalog.ControlTypes.Select(type =>
                type.FullName + (_state.IsDotNetControlChecked(
                    type.FullName) ? "\u001f1" : "\u001f0")).ToList();
        if (rendered.SequenceEqual(_netRendered)) return;
        var topIndex = _netControls.TopIndex;
        var selectedIndex = _netControls.SelectedIndex;
        _refreshing = true;
        _netControls.BeginUpdate();
        try
        {
            _netControls.Items.Clear();
            if (catalog is not null)
                foreach (var type in catalog.ControlTypes)
                    _netControls.Items.Add(type.FullName,
                        _state.IsDotNetControlChecked(type.FullName));
            if (_netControls.Items.Count > 0)
            {
                if (selectedIndex >= 0)
                    _netControls.SelectedIndex = Math.Min(
                        selectedIndex,
                        _netControls.Items.Count - 1);
                _netControls.TopIndex = Math.Min(
                    Math.Max(topIndex, 0),
                    _netControls.Items.Count - 1);
            }
        }
        finally
        {
            _netControls.EndUpdate();
            _refreshing = false;
        }
        _netRendered = rendered;
    }

    private void RefreshOcxFields()
    {
        _ocxPathLabel.Text = _state.OcxPath is null
            ? "" : _state.OcxPath;
        if (_ocxName.Text != _state.OcxName)
            _ocxName.Text = _state.OcxName;
    }

    private void BrowseDotNet()
    {
        using var dialog = new OpenFileDialog
        {
            Filter = ".NET assembly (*.dll)|*.dll|All files (*.*)|*.*",
            Title = "Add .NET reference",
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            _state.StageDotNetAssembly(dialog.FileName);
        }
        catch (Exception ex) when (ex is InvalidDataException or
                                       IOException)
        {
            MessageBox.Show(this, ex.Message, "Add Reference",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        RefreshNetControls();
        RefreshCurrent();
    }

    private void BrowseOcx()
    {
        using var dialog = new OpenFileDialog
        {
            Filter = "OCX / COM library (*.ocx;*.dll;*.tlb)|" +
                     "*.ocx;*.dll;*.tlb|All files (*.*)|*.*",
            Title = "Add COM / OCX reference",
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        _state.SetBrowsedOcx(dialog.FileName);
        RefreshOcxFields();
    }

    private void AddOcx()
    {
        _state.OcxName = _ocxName.Text;
        if (!_state.StageBrowsedOcx())
        {
            MessageBox.Show(this, "Browse for an OCX/COM file first.",
                "Add Reference", MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return;
        }
        RefreshCurrent();
        MessageBox.Show(this,
            "Staged. It joins the toolbox Custom group when you " +
            "click OK (Cancel discards it).",
            "Add Reference", MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }

    private void RefreshCurrent()
    {
        var rows = _state.References.Select(reference =>
            $"{reference.Name}  [{reference.Kind}]  " +
            $"{reference.Path}" +
            (reference.FileExists(_project.ProjectDirectory)
                ? "" : "  (missing)")).ToList();
        if (rows.Count == 0) rows.Add("(no references)");
        if (rows.SequenceEqual(
                _current.Items.Cast<string>())) return;
        var topIndex = _current.TopIndex;
        var selectedIndex = _current.SelectedIndex;
        _current.BeginUpdate();
        try
        {
            _current.Items.Clear();
            foreach (var row in rows) _current.Items.Add(row);
            if (selectedIndex >= 0)
                _current.SelectedIndex = Math.Min(
                    selectedIndex, rows.Count - 1);
            _current.TopIndex = Math.Min(
                Math.Max(topIndex, 0), rows.Count - 1);
        }
        finally { _current.EndUpdate(); }
    }

    private void RemoveSelected()
    {
        if (!_state.RemoveReferenceAt(_current.SelectedIndex)) return;
        RefreshCurrent();
        RefreshNetControls();
        RefreshComList();
    }
}

/// <summary>Modal progress for the on-demand other-bitness IDE
/// publish (2026-12-13 user test: the menu click looked dead for
/// minutes while dotnet publish ran invisibly, then failed with
/// the error hidden in the Output panel). Shows immediately,
/// streams dotnet output live, and can cancel (kills the publish
/// process tree). The caller runs the publish as a task and
/// closes this dialog when it finishes.</summary>
internal sealed class PublishProgressDialog : Form
{
    private readonly TextBox _log = new();
    private readonly Label _status = new();
    private bool _finished;

    public event EventHandler? CancelRequested;

    public PublishProgressDialog(string runtimeId, string command)
    {
        Text = $"VB7 IDE — {runtimeId} IDE 빌드 중";
        Font = Theme.Ui;
        BackColor = Theme.Surface;
        Size = new Size(720, 440);
        MinimumSize = new Size(560, 340);
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;
        // Closing the window means cancel, not "keep publishing
        // invisibly".
        FormClosing += (_, e) =>
        {
            if (_finished) return;
            e.Cancel = true;
            CancelRequested?.Invoke(this, EventArgs.Empty);
            _status.Text = "취소 중…";
        };

        _status.Text =
            $"{runtimeId} IDE를 publish하는 중입니다. " +
            "처음 한 번만 시간이 걸리고, 다음부터는 캐시를 " +
            "재사용합니다.";
        _status.Font = Theme.Ui;
        _status.ForeColor = Theme.Text;
        _status.Dock = DockStyle.Top;
        _status.Height = 40;
        _status.Padding = new Padding(12, 8, 12, 0);

        var progress = new ProgressBar
        {
            Dock = DockStyle.Top,
            Height = 14,
            Style = ProgressBarStyle.Marquee,
            MarqueeAnimationSpeed = 30,
        };

        var commandLabel = new Label
        {
            Text = command,
            Font = Theme.Mono,
            ForeColor = Theme.Muted,
            Dock = DockStyle.Top,
            Height = 34,
            Padding = new Padding(12, 4, 12, 0),
            AutoEllipsis = true,
        };

        _log.Multiline = true;
        _log.ReadOnly = true;
        _log.ScrollBars = ScrollBars.Both;
        _log.WordWrap = false;
        _log.Font = Theme.Mono;
        _log.BorderStyle = BorderStyle.None;
        _log.Dock = DockStyle.Fill;

        var cancel = DialogHelpers.MakeButton("취소");
        cancel.Click += (_, _) =>
        {
            CancelRequested?.Invoke(this, EventArgs.Empty);
            _status.Text = "취소 중…";
            cancel.Enabled = false;
        };

        Controls.Add(_log);
        Controls.Add(DialogHelpers.ButtonBar(cancel));
        Controls.Add(commandLabel);
        Controls.Add(progress);
        Controls.Add(_status);
    }

    public void AppendLog(string line)
    {
        if (_finished || IsDisposed) return;
        _log.AppendText(line + "\r\n");
        _log.SelectionStart = _log.TextLength;
        _log.ScrollToCaret();
    }

    /// <summary>Called by the publish task (any thread) when it is
    /// done: allow closing and close.</summary>
    public void CloseFromWorker()
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            BeginInvoke(CloseFromWorker);
            return;
        }
        _finished = true;
        Close();
    }
}
