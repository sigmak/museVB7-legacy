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

/// <summary>Project Properties: name, exe name, startup object.</summary>
internal sealed class ProjectPropertiesDialog : Form
{
    private readonly TextBox _name = new();
    private readonly TextBox _exeName = new();
    private readonly ComboBox _startup = new();
    private readonly ComboBox _deployment = new();
    private readonly CheckBox _keepGenerated = new();
    private const string FirstFormChoice = "(First form)";
    private const string SubMainChoice = "Sub Main";

    public ProjectPropertiesDialog(ProjectSession session)
    {
        Text = "Project Properties";
        Font = Theme.Ui;
        BackColor = Theme.Surface;
        Size = new Size(520, 404);
        MinimumSize = new Size(520, 404);
        StartPosition = FormStartPosition.CenterParent;
        AutoScaleMode = AutoScaleMode.Dpi;

        var nameLabel = DialogHelpers.MakeLabel("Project name");
        nameLabel.Location = new Point(20, 18);
        _name.Text = session.Project.Name;
        _name.Font = Theme.Ui;
        _name.Location = new Point(20, 42);
        _name.Width = 460;

        var exeLabel = DialogHelpers.MakeLabel(
            "Executable name (blank = project name)");
        exeLabel.Location = new Point(20, 80);
        _exeName.Text = session.Project.ExeName ?? "";
        _exeName.Font = Theme.Ui;
        _exeName.Location = new Point(20, 104);
        _exeName.Width = 460;

        var startupLabel = DialogHelpers.MakeLabel("Startup object");
        startupLabel.Location = new Point(20, 142);
        _startup.DropDownStyle = ComboBoxStyle.DropDownList;
        _startup.Font = Theme.Ui;
        _startup.Location = new Point(20, 166);
        _startup.Width = 460;
        _startup.Items.Add(FirstFormChoice);
        _startup.Items.Add(SubMainChoice);
        foreach (var doc in session.Documents.Where(
                     d => d.Item.Kind == ProjectItemKind.Form))
            _startup.Items.Add(doc.Item.Name);
        _startup.SelectedItem = session.Project.Startup ?? FirstFormChoice;
        if (_startup.SelectedIndex < 0) _startup.SelectedIndex = 0;

        var deploymentLabel = DialogHelpers.MakeLabel(
            "Deployment (Make output form)");
        deploymentLabel.Location = new Point(20, 204);
        _deployment.DropDownStyle = ComboBoxStyle.DropDownList;
        _deployment.Font = Theme.Ui;
        _deployment.Location = new Point(20, 228);
        _deployment.Width = 460;
        foreach (var mode in DeploymentModes.All)
            _deployment.Items.Add(mode.Label());
        _deployment.SelectedIndex =
            DeploymentModes.All.ToList().IndexOf(session.Project.Deployment);

        _keepGenerated.Text =
            "Keep generated C# in the output folder " +
            "(default: obj\\ next to the project)";
        _keepGenerated.Font = Theme.Ui;
        _keepGenerated.ForeColor = Theme.Text;
        _keepGenerated.Location = new Point(20, 268);
        _keepGenerated.AutoSize = true;
        _keepGenerated.Checked = session.Project.KeepGenerated;

        var ok = DialogHelpers.MakeButton("OK", primary: true);
        ok.DialogResult = DialogResult.OK;
        var cancel = DialogHelpers.MakeButton("Cancel");
        cancel.DialogResult = DialogResult.Cancel;
        Controls.Add(DialogHelpers.ButtonBar(ok, cancel));
        Controls.AddRange(new Control[]
        {
            nameLabel, _name, exeLabel, _exeName,
            startupLabel, _startup,
            deploymentLabel, _deployment,
            _keepGenerated,
        });
        AcceptButton = ok;
        CancelButton = cancel;
    }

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
