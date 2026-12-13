using System.Diagnostics;
using VB7.Compiler;
using VB7.Compiler.ActiveX;
using VB7.Designer;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// VB7 integrated IDE main window (roadmap phase 4): modern flat
// WinForms shell (shared Theme from VB7.Designer.UI), Delphi ideas
// welcome, not a VB6 replica.
//
//   Left    Project Explorer (Forms/Modules/Classes, dirty *,
//           startup ▶, context menu)
//   Center  Document tabs; a form has Design + Code tabs
//           (F7 / Shift+F7), modules/classes Code only
//   Right   Toolbox (component palette) + Object Inspector
//           (VB7.Designer.UI, shared with the standalone designer).
//           Always visible by default (View > Toolbox toggles it);
//           the palette is enabled while a Design tab is active and
//           shows a hint otherwise — hiding it outside Design view
//           made it undiscoverable in the first Windows user test.
//   Center bottom  Document status bar (document name, Ln/Col,
//           Insert/Overwrite, CRLF/LF, encoding — belongs to the
//           Form/Code tab area, not the whole IDE)
//   Bottom  Output + Error List (double-click an error to jump),
//           then the IDE status bar (build/message + Git only)
//
// All project/build logic lives in VB7.IDE.Core (ProjectSession,
// BuildService, …); this form is view + gestures only. Build/Make/
// Run go straight through vb7c — there are no Standalone/publish
// steps anywhere in this flow.
// ---------------------------------------------------------------------

internal sealed class MainForm : Form
{
    private ProjectSession? _project;
    private readonly Dictionary<ProjectDocument, DocumentView> _views =
        new();
    // Active document tracking must not depend on the TabControl
    // SelectedIndexChanged event alone: it does not fire for the
    // first tab added before the handle exists (startup form), so
    // the palette stayed disabled and the inspector unbound while
    // the Design tab was on screen (2026-12-13 Windows test).
    private readonly ActiveDocumentTracker<DocumentView> _active = new();
    private DocumentView? _activeView => _active.Active;
    private string _explorerSignature = "";
    private bool _building;
    private FindReplaceDialog? _findDialog;

    private readonly TabControl _docs = new();
    private readonly TreeView _explorer = new();
    private readonly ComponentPalette _palette = new();
    private readonly Label _toolboxHint = new();
    private readonly ObjectInspector _inspector = new();
    private readonly Panel _emptyHint = new();
    private readonly Label _emptyHintText = new();
    private bool _toolboxVisible = true;
    private readonly Panel _rightPanel = new();
    private readonly Splitter _rightSplitter = new();
    private readonly Panel _outputPanel = new();
    private readonly Splitter _outputSplitter = new();
    private readonly TabControl _outputTabs = new();
    private readonly TextBox _output = new();
    private readonly ListView _errors = new();
    // IDE-global status bar (bottom of the whole window): message
    // + Git. Document segments live in the document-area status
    // bar under the Form/Code tabs (2026-12-13 user test: mixing
    // them into the IDE bar made them hard to attribute).
    private readonly ToolStripStatusLabel _status = new();
    private readonly ToolStripStatusLabel _gitStatus = new();
    private readonly ToolStripStatusLabel _docNameStatus = new();
    private readonly ToolStripStatusLabel _caretStatus = new();
    private readonly ToolStripStatusLabel _insertStatus = new();
    private readonly ToolStripStatusLabel _eolStatus = new();
    private readonly ToolStripStatusLabel _encodingStatus = new();
    private readonly ToolStripStatusLabel _languageStatus = new();
    private StatusStrip? _docStatusStrip;
    /// <summary>Insert/Overwrite is one editor-wide mode, mirrored
    /// into every document's CodeEditor.</summary>
    private bool _overwriteMode;
    private readonly GitService _git = new();
    private GitRepoStatus _gitRepo = GitRepoStatus.NotARepository;
    private bool? _gitAvailable;
    private bool _gitBusy;
    private readonly ToolStripMenuItem _recentMenu = new("Recent Projects");
    private readonly ContextMenuStrip _explorerMenu = new();
    private ToolStripButton? _buildButton;
    private ToolStripButton? _runButton;
    private ToolStripMenuItem? _outputMenuItem;
    private ToolStripMenuItem? _snapMenuItem;
    private ToolStripMenuItem? _toolboxMenuItem;
    private string? _ocxRelaunchOfferedFor;
    private bool _ocxRelaunchBusy;

    private readonly BuildService _buildService = new();
    private readonly RecentProjects _recent =
        new(RecentProjects.DefaultPath());

    public MainForm(ProjectSession? project)
    {
        Text = "VB7 IDE";
        // Window/taskbar icon: the shipped VB7 default icon (the
        // exe also carries it via ApplicationIcon).
        using (var iconStream = new MemoryStream(DefaultIcon.Bytes))
            Icon = new Icon(iconStream);
        Font = Theme.Ui;
        BackColor = Theme.Background;
        Size = new Size(1440, 900);
        MinimumSize = new Size(1024, 640);
        KeyPreview = true;
        AutoScaleMode = AutoScaleMode.Dpi;

        _palette.AddRequested += OnPaletteAddRequested;
        _inspector.HandlerRequested += (control, eventName) =>
            _activeView?.EnsureHandlerAndJump(control, eventName);

        Controls.Add(BuildLayout());
        Controls.Add(BuildMenuStrip());
        FormClosing += OnFormClosing;
        // Re-sync once handles exist and the first document tab is
        // really selected (palette/inspector activation).
        Shown += (_, _) => UpdateRightPanel();
        UpdateRightPanel();

        if (project is not null)
            SetProject(project);
        else
            RefreshAll();
    }

    // ---- layout -----------------------------------------------------------

    private Control BuildLayout()
    {
        var root = new Panel { Dock = DockStyle.Fill };

        var toolbar = BuildToolbar();
        toolbar.Dock = DockStyle.Top;

        var statusStrip = new StatusStrip
        {
            BackColor = Theme.Surface,
            Font = Theme.UiSmall,
        };
        _status.Spring = true;
        _status.TextAlign = ContentAlignment.MiddleLeft;
        statusStrip.Items.Add(_status);
        _gitStatus.ToolTipText =
            "Source control: branch and changed-file count " +
            "(Source Control menu)";
        statusStrip.Items.Add(_gitStatus);

        // Document-area status bar, docked under the Form/Code
        // tabs (added to centerHost below): document name on the
        // left, then VS Code-style segments — caret, insert mode,
        // line endings, encoding, language. The encoding /
        // line-ending / insert segments are clickable (convert /
        // toggle), like VS Code.
        var docStatusStrip = new StatusStrip
        {
            BackColor = Theme.Surface,
            Font = Theme.UiSmall,
            SizingGrip = false,
        };
        _docStatusStrip = docStatusStrip;
        _docNameStatus.Spring = true;
        _docNameStatus.TextAlign = ContentAlignment.MiddleLeft;
        _docNameStatus.ToolTipText = "Active document";
        docStatusStrip.Items.Add(_docNameStatus);
        _caretStatus.ToolTipText = "Caret line and column";
        docStatusStrip.Items.Add(_caretStatus);
        _insertStatus.ToolTipText =
            "Insert/Overwrite typing mode (Insert key, or click)";
        _insertStatus.Click += (_, _) =>
            SetOverwriteMode(!_overwriteMode);
        docStatusStrip.Items.Add(_insertStatus);
        _eolStatus.ToolTipText =
            "Line endings of this file (click to convert; " +
            "preserved on save)";
        _eolStatus.Click += (_, _) => ShowLineEndingMenu();
        docStatusStrip.Items.Add(_eolStatus);
        _encodingStatus.ToolTipText =
            "Encoding of this file (click to convert; " +
            "preserved on save)";
        _encodingStatus.Click += (_, _) => ShowEncodingMenu();
        docStatusStrip.Items.Add(_encodingStatus);
        _languageStatus.ToolTipText = "Language mode";
        docStatusStrip.Items.Add(_languageStatus);

        // Left: Project Explorer.
        var leftPanel = new Panel
        {
            Dock = DockStyle.Left,
            Width = 260,
            BackColor = Theme.Surface,
        };
        var explorerTitle = new Label
        {
            Text = "Project Explorer",
            Font = Theme.UiBold,
            ForeColor = Theme.Text,
            Dock = DockStyle.Top,
            Height = 26,
            Padding = new Padding(10, 5, 0, 0),
        };
        _explorer.Dock = DockStyle.Fill;
        _explorer.Font = Theme.Ui;
        _explorer.BorderStyle = BorderStyle.None;
        _explorer.HideSelection = false;
        _explorer.ShowNodeToolTips = true;
        _explorer.NodeMouseDoubleClick += OnExplorerDoubleClick;
        _explorer.MouseDown += (_, e) =>
        {
            if (e.Button == MouseButtons.Right)
                _explorer.SelectedNode = _explorer.GetNodeAt(e.Location);
        };
        _explorerMenu.Opening += (_, _) => BuildExplorerMenu();
        _explorer.ContextMenuStrip = _explorerMenu;
        leftPanel.Controls.Add(_explorer);
        leftPanel.Controls.Add(explorerTitle);
        var leftSplitter = new Splitter
        {
            Dock = DockStyle.Left, Width = 4, BackColor = Theme.Border,
        };

        // Right: Toolbox + inspector. Always visible by default
        // (View > Toolbox hides it); palette enabled in Design view.
        _rightPanel.Dock = DockStyle.Right;
        _rightPanel.Width = 300;
        _rightPanel.BackColor = Theme.Surface;
        var paletteHost = new Panel
        {
            Dock = DockStyle.Top,
            Height = 404,
            BackColor = Theme.Surface,
        };
        var paletteTitle = new Label
        {
            Text = "Toolbox",
            Font = Theme.UiBold,
            ForeColor = Theme.Text,
            Dock = DockStyle.Top,
            Height = 26,
            Padding = new Padding(10, 5, 0, 0),
        };
        _toolboxHint.Text =
            "폼 디자인 탭에서 사용할 수 있습니다.\n" +
            "탐색기에서 폼을 더블클릭하거나 Shift+F7을 누르세요.\n" +
            "Open a form's Design tab (Shift+F7) to add controls.";
        _toolboxHint.Font = Theme.UiSmall;
        _toolboxHint.ForeColor = Theme.Muted;
        _toolboxHint.Dock = DockStyle.Top;
        _toolboxHint.Height = 52;
        _toolboxHint.Padding = new Padding(10, 2, 6, 0);
        _palette.Dock = DockStyle.Fill;
        paletteHost.Controls.Add(_palette);
        paletteHost.Controls.Add(_toolboxHint);
        paletteHost.Controls.Add(paletteTitle);
        var paletteSplitter = new Splitter
        {
            Dock = DockStyle.Top, Height = 4, BackColor = Theme.Border,
        };
        _inspector.Dock = DockStyle.Fill;
        _rightPanel.Controls.Add(_inspector);
        _rightPanel.Controls.Add(paletteSplitter);
        _rightPanel.Controls.Add(paletteHost);
        _rightSplitter.Dock = DockStyle.Right;
        _rightSplitter.Width = 4;
        _rightSplitter.BackColor = Theme.Border;

        // Center: document tabs, with an empty-state hint overlay
        // while nothing is open (startup cancel lands here).
        var centerHost = new Panel
        {
            Dock = DockStyle.Fill,
            BackColor = Theme.Background,
        };
        _docs.Dock = DockStyle.Fill;
        _docs.Font = Theme.Ui;
        _docs.SelectedIndexChanged += (_, _) => OnActiveDocumentChanged();
        _docs.MouseDown += OnDocsMouseDown;
        _emptyHint.Dock = DockStyle.Fill;
        _emptyHint.BackColor = Theme.Background;
        _emptyHintText.Font = Theme.Ui;
        _emptyHintText.ForeColor = Theme.Muted;
        _emptyHintText.Dock = DockStyle.Fill;
        _emptyHintText.TextAlign = ContentAlignment.MiddleCenter;
        _emptyHint.Controls.Add(_emptyHintText);
        centerHost.Controls.Add(_docs);
        centerHost.Controls.Add(_emptyHint);
        // Last added docks outermost: the document status bar
        // reserves the bottom of the tab area, tabs/hint fill the
        // rest. Explorer/toolbox/inspector docking is untouched.
        docStatusStrip.Dock = DockStyle.Bottom;
        centerHost.Controls.Add(docStatusStrip);

        // Bottom: Output / Error List.
        _outputPanel.Dock = DockStyle.Bottom;
        _outputPanel.Height = 190;
        _outputPanel.Visible = false;
        _outputPanel.BackColor = Theme.Surface;
        _outputTabs.Dock = DockStyle.Fill;
        _outputTabs.Font = Theme.Ui;
        var outputPage = new TabPage("Output");
        _output.Multiline = true;
        _output.ReadOnly = true;
        _output.ScrollBars = ScrollBars.Both;
        _output.WordWrap = false;
        _output.Font = Theme.Mono;
        _output.BorderStyle = BorderStyle.None;
        _output.Dock = DockStyle.Fill;
        outputPage.Controls.Add(_output);
        var errorsPage = new TabPage("Error List");
        _errors.Dock = DockStyle.Fill;
        _errors.View = View.Details;
        _errors.FullRowSelect = true;
        _errors.Font = Theme.Ui;
        _errors.BorderStyle = BorderStyle.None;
        _errors.Columns.Add("File", 220);
        _errors.Columns.Add("Line", 56);
        _errors.Columns.Add("Col", 48);
        _errors.Columns.Add("Message", 640);
        _errors.DoubleClick += (_, _) => JumpToSelectedError();
        errorsPage.Controls.Add(_errors);
        _outputTabs.TabPages.Add(outputPage);
        _outputTabs.TabPages.Add(errorsPage);
        _outputPanel.Controls.Add(_outputTabs);
        _outputSplitter.Dock = DockStyle.Bottom;
        _outputSplitter.Height = 4;
        _outputSplitter.BackColor = Theme.Border;
        _outputSplitter.Visible = false;

        // Dock order: fill first, then edges (last added = outermost).
        root.Controls.Add(centerHost);
        root.Controls.Add(_outputSplitter);
        root.Controls.Add(_outputPanel);
        root.Controls.Add(_rightSplitter);
        root.Controls.Add(_rightPanel);
        root.Controls.Add(leftSplitter);
        root.Controls.Add(leftPanel);
        root.Controls.Add(statusStrip);
        root.Controls.Add(toolbar);
        return root;
    }

    private ToolStrip BuildToolbar()
    {
        var strip = new ToolStrip
        {
            BackColor = Theme.Surface,
            GripStyle = ToolStripGripStyle.Hidden,
            Font = Theme.Ui,
            Padding = new Padding(6, 3, 6, 3),
        };
        ToolStripButton Button(string text, EventHandler onClick, string tip)
        {
            var button = new ToolStripButton(text)
            {
                ToolTipText = tip,
                DisplayStyle = ToolStripItemDisplayStyle.Text,
            };
            button.Click += onClick;
            strip.Items.Add(button);
            return button;
        }
        void Separator() => strip.Items.Add(new ToolStripSeparator());

        Button("New", (_, _) => NewProject(), "New project");
        Button("Open", (_, _) => OpenProject(), "Open project (Ctrl+O)");
        Button("Save", (_, _) => SaveCurrent(), "Save current (Ctrl+S)");
        Button("Save All", (_, _) => SaveAll(),
            "Save all (Ctrl+Shift+S)");
        Separator();
        Button("Add Form", (_, _) => AddItem(ProjectItemKind.Form),
            "Add a form to the project");
        Separator();
        _buildButton = Button("Build",
            async (_, _) => await BuildAsync(null, runAfter: false),
            "Build (Ctrl+Shift+B)");
        _buildButton.ForeColor = Theme.Accent;
        _buildButton.Font = Theme.UiBold;
        _runButton = Button("▶ Run",
            async (_, _) => await BuildAsync(null, runAfter: true),
            "Build and run (F5)");
        _runButton.ForeColor = Theme.Accent;
        _runButton.Font = Theme.UiBold;
        return strip;
    }

    private MenuStrip BuildMenuStrip()
    {
        var menu = new MenuStrip
        {
            BackColor = Theme.Surface,
            Font = Theme.Ui,
        };
        ToolStripMenuItem Item(string text, EventHandler onClick,
            string? shortcut = null)
        {
            var item = new ToolStripMenuItem(text)
            {
                ShortcutKeyDisplayString = shortcut,
            };
            item.Click += onClick;
            return item;
        }

        var file = new ToolStripMenuItem("File");
        _recentMenu.DropDownOpening += (_, _) => RebuildRecentMenu();
        file.DropDownItems.AddRange(new ToolStripItem[]
        {
            Item("New Project…", (_, _) => NewProject()),
            Item("Open Project…", (_, _) => OpenProject(), "Ctrl+O"),
            _recentMenu,
            new ToolStripSeparator(),
            Item("Save", (_, _) => SaveCurrent(), "Ctrl+S"),
            Item("Save All", (_, _) => SaveAll(), "Ctrl+Shift+S"),
            new ToolStripSeparator(),
            Item("Exit", (_, _) => Close()),
        });

        var edit = new ToolStripMenuItem("Edit");
        var align = new ToolStripMenuItem("Align");
        foreach (var (text, mode) in new[]
        {
            ("Lefts", DesignerSession.Alignment.Left),
            ("Rights", DesignerSession.Alignment.Right),
            ("Tops", DesignerSession.Alignment.Top),
            ("Bottoms", DesignerSession.Alignment.Bottom),
            ("Centers (horizontal)",
                DesignerSession.Alignment.CenterHorizontal),
            ("Centers (vertical)",
                DesignerSession.Alignment.CenterVertical),
        })
        {
            var captured = mode;
            align.DropDownItems.Add(Item(text, (_, _) =>
                ActiveDesigner?.AlignSelection(captured)));
        }
        edit.DropDownItems.AddRange(new ToolStripItem[]
        {
            Item("Undo", (_, _) => EditUndo(), "Ctrl+Z"),
            Item("Redo", (_, _) => EditRedo(), "Ctrl+Y"),
            new ToolStripSeparator(),
            Item("Find…", (_, _) => ShowFind(replace: false), "Ctrl+F"),
            Item("Replace…", (_, _) => ShowFind(replace: true), "Ctrl+H"),
            Item("Go to Line…", (_, _) => GoToLine(), "Ctrl+G"),
            new ToolStripSeparator(),
            Item("Cut", (_, _) =>
            {
                if (ActiveDesigner?.CutSelectionToText() is { } cut)
                    Clipboard.SetText(cut);
            }, "Ctrl+X"),
            Item("Copy", (_, _) =>
            {
                if (ActiveDesigner?.CopySelectionToText() is { } copy)
                    Clipboard.SetText(copy);
            }, "Ctrl+C"),
            Item("Paste", (_, _) =>
                ActiveDesigner?.PasteFromText(Clipboard.GetText()),
                "Ctrl+V"),
            Item("Duplicate", (_, _) =>
                ActiveDesigner?.DuplicateSelection(), "Ctrl+D"),
            Item("Delete", (_, _) =>
                ActiveDesigner?.DeleteSelection(), "Del"),
            Item("Select All", (_, _) =>
                ActiveDesigner?.SelectAll(), "Ctrl+A"),
            Item("Bring to Front", (_, _) =>
            {
                if (ActiveDesigner?.PrimarySelection is { } c)
                    ActiveDesigner.BringToFront(c);
            }),
            Item("Send to Back", (_, _) =>
            {
                if (ActiveDesigner?.PrimarySelection is { } c)
                    ActiveDesigner.SendToBack(c);
            }),
            align,
        });

        var view = new ToolStripMenuItem("View");
        _toolboxMenuItem = new ToolStripMenuItem("Toolbox")
        {
            CheckOnClick = true,
            Checked = true,
            ShortcutKeyDisplayString = "Ctrl+Alt+X",
        };
        _toolboxMenuItem.CheckedChanged += (_, _) =>
        {
            _toolboxVisible = _toolboxMenuItem.Checked;
            UpdateRightPanel();
        };
        _outputMenuItem = new ToolStripMenuItem("Output")
        {
            CheckOnClick = true,
        };
        _outputMenuItem.CheckedChanged += (_, _) =>
            ShowOutputPanel(_outputMenuItem.Checked);
        _snapMenuItem = new ToolStripMenuItem("Snap to Grid")
        {
            CheckOnClick = true,
            Checked = true,
        };
        _snapMenuItem.CheckedChanged += (_, _) =>
        {
            if (ActiveDesigner is { } designer)
            {
                designer.SnapEnabled = _snapMenuItem.Checked;
                _activeView?.Canvas?.Rebuild();
            }
        };
        var zoom = new ToolStripMenuItem("Zoom");
        foreach (var (text, factor) in new[]
        {
            ("50%", 0.5), ("75%", 0.75), ("100%", 1.0),
            ("125%", 1.25), ("150%", 1.5), ("200%", 2.0),
        })
        {
            var captured = factor;
            zoom.DropDownItems.Add(Item(text, (_, _) =>
            {
                if (_activeView?.Canvas is { } canvas)
                    canvas.Zoom = captured;
            }));
        }
        view.DropDownItems.AddRange(new ToolStripItem[]
        {
            Item("Code", (_, _) => ShowCodeView(), "F7"),
            Item("Design", (_, _) => ShowDesignView(), "Shift+F7"),
            new ToolStripSeparator(),
            _toolboxMenuItem,
            _outputMenuItem,
            _snapMenuItem,
            zoom,
        });

        var project = new ToolStripMenuItem("Project");
        project.DropDownItems.AddRange(new ToolStripItem[]
        {
            Item("Add Form…", (_, _) => AddItem(ProjectItemKind.Form)),
            Item("Add Module…", (_, _) => AddItem(ProjectItemKind.Module)),
            Item("Add Class…", (_, _) => AddItem(ProjectItemKind.Class)),
            new ToolStripSeparator(),
            Item("Remove Item", (_, _) =>
            {
                if (SelectedDocument() is { } doc) RemoveItem(doc);
            }),
            Item("Rename Item…", (_, _) =>
            {
                if (SelectedDocument() is { } doc) RenameItem(doc);
            }),
            Item("Set as Startup", (_, _) =>
            {
                if (SelectedDocument() is { } doc) SetAsStartup(doc);
            }),
            new ToolStripSeparator(),
            Item("Add Reference…", (_, _) => AddReference()),
            Item("Project Properties…", (_, _) => ProjectProperties()),
            new ToolStripSeparator(),
            Item("32비트 OCX용 x86 IDE로 다시 시작…",
                async (_, _) => await RelaunchForOcxAsync(manual: true)),
        });

        var build = new ToolStripMenuItem("Build");
        build.DropDownItems.AddRange(new ToolStripItem[]
        {
            Item("Build", async (_, _) =>
                await BuildAsync(null, runAfter: false), "Ctrl+Shift+B"),
            Item("Make…", async (_, _) => await MakeAsync()),
            Item("Run", async (_, _) =>
                await BuildAsync(null, runAfter: true), "F5"),
        });

        var sourceControl = new ToolStripMenuItem("Source Control");
        sourceControl.DropDownItems.AddRange(new ToolStripItem[]
        {
            Item("Initialize Repository",
                async (_, _) => await GitInitAsync()),
            Item("Commit…", async (_, _) => await GitCommitAsync()),
            new ToolStripSeparator(),
            Item("Push", async (_, _) => await GitPushPullAsync(push: true)),
            Item("Pull", async (_, _) => await GitPushPullAsync(push: false)),
            new ToolStripSeparator(),
            Item("Refresh Status",
                async (_, _) => await RefreshGitStatusAsync()),
        });

        menu.Items.AddRange(new ToolStripItem[]
            { file, edit, view, project, sourceControl, build });
        MainMenuStrip = menu;
        return menu;
    }

    // ---- project open / create ----------------------------------------------

    private void SetProject(ProjectSession session)
    {
        if (_project is not null) _project.Changed -= RefreshAll;
        CloseAllViews();
        _project = session;
        _project.Changed += RefreshAll;
        _explorerSignature = "";
        try
        {
            _recent.Add(session.ProjectPath);
        }
        catch (Exception ex) when (ex is IOException or
                                       UnauthorizedAccessException)
        {
            // The MRU must never block opening a project.
        }
        RefreshAll();
        QueueOcxRelaunchOffer();
        // Open the startup form (or first form/document) for editing.
        var startup = session.Project.Startup is { } name
            ? session.FindDocument(name)
            : null;
        var first = startup
            ?? session.Documents.FirstOrDefault(
                d => d.Item.Kind == ProjectItemKind.Form)
            ?? session.Documents.FirstOrDefault();
        if (first is not null)
            OpenDocument(first, design: first.Designer is not null);
        SetStatus(session.ProjectPath);
        _ = RefreshGitStatusAsync();
    }

    private void NewProject()
    {
        if (!ConfirmDiscardIfDirty()) return;
        using var dialog = new NewProjectDialog();
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            // The dialog also offers Open Existing…; creating over
            // an existing project only happens after its overwrite
            // confirmation (dialog.Overwrite).
            SetProject(dialog.Choice == StartupAction.OpenExisting
                ? ProjectSession.Open(dialog.SelectedProjectPath!)
                : ProjectSession.CreateNew(
                    dialog.ProjectDirectory, dialog.ProjectName,
                    dialog.Overwrite));
        }
        catch (Exception ex)
        {
            ShowError(ex.Message);
        }
    }


    // ---- 32-bit OCX: relaunch as win-x86 IDE -------------------------
    // Most legacy OCX are 32-bit; the real control can only be
    // designed in an IDE of matching bitness. When a project with a
    // 32-bit OCX reference opens in the x64 IDE, offer one-click
    // relaunch of the win-x86 IDE with the same project (release
    // packages ship both builds; from source it publishes first).

    private void QueueOcxRelaunchOffer()
    {
        if (IsHandleCreated)
            BeginInvoke(OfferOcxRelaunch);
        else
            Shown += (_, _) => OfferOcxRelaunch();
    }

    private void OfferOcxRelaunch()
    {
        if (_project is null ||
            _ocxRelaunchOfferedFor == _project.ProjectPath)
            return;
        var plan = CurrentOcxRelaunchPlan();
        if (plan.Action == OcxRelaunchAction.None) return;
        _ocxRelaunchOfferedFor = _project.ProjectPath;
        var answer = MessageBox.Show(this, plan.Message,
            "VB7 IDE — 32-bit OCX", MessageBoxButtons.YesNo,
            MessageBoxIcon.Question);
        if (answer == DialogResult.Yes)
            _ = RelaunchForOcxAsync(manual: false);
    }

    private OcxRelaunchPlan CurrentOcxRelaunchPlan()
    {
        if (_project is null) return OcxRelaunchPlan.None;
        var needed = OcxIdeRelaunch.NeededIdeBitness(
            _project.OcxReferenceBitnesses());
        var rid = needed == AxBitness.X86 ? "win-x86" : "win-x64";
        // Cache freshness stamp: when this IDE build was produced.
        // A cached other-bitness IDE older than the running build
        // is republished instead of launched stale.
        var ownDll = Path.Combine(AppContext.BaseDirectory,
            "VB7.IDE.dll");
        DateTime? ownTime = File.Exists(ownDll)
            ? File.GetLastWriteTimeUtc(ownDll) : null;
        return OcxIdeRelaunch.Plan(
            _project.OcxReferenceBitnesses(),
            PeBitness.CurrentProcess,
            AppContext.BaseDirectory,
            cacheDirectory: OcxIdeRelaunch.DefaultCacheDirectory(),
            newestSourceTimeUtc: ownTime,
            dotnetHostPath: OcxIdeRelaunch.FindDotnetHost(rid),
            dotnetHostChecked: true);
    }

    private void LogRelaunch(string message)
    {
        ShowOutputPanel(true);
        _outputTabs.SelectedIndex = 0;
        _output.AppendText($"> {message}\r\n");
        _output.SelectionStart = _output.TextLength;
        _output.ScrollToCaret();
        SetStatus(message);
    }

    // Every click must produce visible feedback (2026-12-13 user
    // test: menu click looked dead while publish ran silently,
    // then failed with the real error hidden in the Output
    // panel). Log immediately, show a progress dialog while
    // publishing, and put the dotnet error tail in the failure
    // dialog itself.
    private async Task RelaunchForOcxAsync(bool manual)
    {
        if (_ocxRelaunchBusy)
        {
            MessageBox.Show(this,
                "x86 IDE 재시작이 이미 진행 중입니다.",
                "VB7 IDE", MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return;
        }
        if (_project is null)
        {
            if (manual)
                MessageBox.Show(this,
                    "먼저 프로젝트를 여세요. 32비트 OCX를 참조하는 " +
                    "프로젝트를 x64 IDE에서 열면 x86 IDE로 다시 " +
                    "시작할지 물어봅니다.",
                    "VB7 IDE", MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            return;
        }
        _ocxRelaunchBusy = true;
        try
        {
            LogRelaunch("다른 비트수 IDE로 다시 시작 확인 중…");
            var plan = CurrentOcxRelaunchPlan();
            LogRelaunch(
                $"재시작 계획: {plan.Action}" +
                (plan.IdeExePath is null
                    ? "" : $" — {plan.IdeExePath}") +
                (plan.LaunchViaDotnetHost
                    ? $" (호스트: {plan.DotnetHostPath})" : ""));
            if (plan.Action == OcxRelaunchAction.None)
            {
                if (manual)
                    MessageBox.Show(this, NoRelaunchNeededMessage(),
                        "VB7 IDE", MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                return;
            }
            if (plan.Action == OcxRelaunchAction.ShowInstructions)
            {
                MessageBox.Show(this, plan.Message, "VB7 IDE",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!ConfirmDiscardIfDirty())
            {
                LogRelaunch("재시작 취소됨(저장 확인에서 취소).");
                return;
            }

            if (plan.Action == OcxRelaunchAction.PublishThenRelaunch)
            {
                var published = await PublishIdeAsync(plan);
                if (!published) return;
            }
            await LaunchOtherBitnessIdeAsync(plan);
        }
        catch (Exception ex)
        {
            LogRelaunch("재시작 실패: " + ex.Message);
            ShowError("다른 비트수 IDE로 다시 시작하지 못했습니다: " +
                      ex.Message);
        }
        finally
        {
            _ocxRelaunchBusy = false;
        }
    }

    private string NoRelaunchNeededMessage()
    {
        var references = _project!.Project.References
            .Where(r => r.Kind is ReferenceKind.OcxControl or
                                  ReferenceKind.ComTypeLibrary)
            .ToList();
        var bitnesses = _project.OcxReferenceBitnesses();
        var lines = references.Select((r, i) =>
            $"- {r.Name}: " +
            (i < bitnesses.Count ? bitnesses[i].ToString() : "?") +
            (string.IsNullOrEmpty(r.Path) ? "" : $" ({r.Path})"));
        var detail = references.Count == 0
            ? "OCX/COM 참조가 없습니다."
            : "OCX/COM 참조:\n" + string.Join("\n", lines) +
              "\n비트수가 Unknown이면 참조 파일을 찾지 못한 " +
              "것입니다(경로 확인).";
        return "이 프로젝트는 현재 IDE 비트수와 다른 OCX를 " +
            "참조하지 않습니다. 다시 시작할 필요가 없습니다.\n\n" +
            detail;
    }

    private async Task LaunchOtherBitnessIdeAsync(
        OcxRelaunchPlan plan)
    {
        var rid = plan.NeededBitness == AxBitness.X86
            ? "win-x86" : "win-x64";
        if (plan.IdeExePath is null || !File.Exists(plan.IdeExePath))
        {
            ShowError($"{rid} IDE를 찾을 수 없습니다: " +
                      $"{plan.IdeExePath}\n" +
                      "릴리스 패키지의 " + rid +
                      " 폴더를 쓰거나 소스 트리에서 다시 시도하세요.");
            return;
        }
        if (plan.LaunchViaDotnetHost &&
            (plan.DotnetHostPath is null ||
             !File.Exists(plan.DotnetHostPath)))
        {
            ShowError(OcxIdeRelaunch.RuntimeMissingMessage(rid,
                plan.NeededBitness == AxBitness.X86
                    ? "32-bit OCX" : "64-bit OCX"));
            return;
        }
        LogRelaunch($"{rid} IDE 시작: " +
            (plan.LaunchViaDotnetHost
                ? $"{plan.DotnetHostPath} \"{plan.IdeExePath}\""
                : plan.IdeExePath) +
            $" \"{_project!.ProjectPath}\"");
        Process process;
        try
        {
            var start = new ProcessStartInfo
            {
                FileName = plan.LaunchViaDotnetHost
                    ? plan.DotnetHostPath!
                    : plan.IdeExePath,
                UseShellExecute = !plan.LaunchViaDotnetHost,
                WorkingDirectory =
                    Path.GetDirectoryName(plan.IdeExePath) ??
                    AppContext.BaseDirectory,
            };
            if (plan.LaunchViaDotnetHost)
                start.ArgumentList.Add(plan.IdeExePath);
            start.ArgumentList.Add(_project.ProjectPath);
            process = Process.Start(start)!;
        }
        catch (Exception ex)
        {
            LogRelaunch($"{rid} IDE 시작 실패: {ex.Message}");
            ShowError($"{rid} IDE를 시작하지 못했습니다: {ex.Message}");
            return;
        }
        // If the other IDE dies immediately (missing runtime,
        // broken publish), keep this IDE open and say so instead
        // of closing into nothing.
        var exitTask = process.WaitForExitAsync();
        var winner = await Task.WhenAny(exitTask,
            Task.Delay(TimeSpan.FromMilliseconds(1500)));
        if (winner == exitTask && process.HasExited)
        {
            LogRelaunch(
                $"{rid} IDE가 바로 종료됐습니다" +
                $"(종료 코드 {process.ExitCode}).");
            ShowError(
                $"{rid} IDE가 시작하자마자 종료됐습니다" +
                $"(종료 코드 {process.ExitCode}).\n" +
                (plan.NeededBitness == AxBitness.X86
                    ? "32비트 .NET 10 Desktop Runtime이 설치되어 " +
                      "있는지 확인하세요: https://dotnet." +
                      "microsoft.com/download/dotnet/10.0"
                    : "64비트 .NET 10 Desktop Runtime이 설치되어 " +
                      "있는지 확인하세요."));
            return;
        }
        LogRelaunch($"{rid} IDE가 열렸습니다. 이 IDE를 닫습니다.");
        // The other-bitness IDE now owns the project; close this
        // one without re-asking about saves (already confirmed).
        FormClosing -= OnFormClosing;
        Close();
    }

    private async Task<bool> PublishIdeAsync(OcxRelaunchPlan plan)
    {
        var source = OcxIdeRelaunch.FindIdeSourceProject(
            AppContext.BaseDirectory);
        var rid = plan.NeededBitness == AxBitness.X86
            ? "win-x86" : "win-x64";
        if (source is null || plan.PublishOutputDirectory is null)
        {
            ShowError(plan.Message);
            return false;
        }
        var command = plan.PublishCommand ??
            OcxIdeRelaunch.PublishCommand(source, rid,
                plan.PublishOutputDirectory);
        LogRelaunch($"{rid} IDE publish 시작: {command}");
        using var dialog = new PublishProgressDialog(rid, command);
        using var cancel = new CancellationTokenSource();
        dialog.CancelRequested += (_, _) => cancel.Cancel();
        var task = RunPublishAsync(plan, source, rid, dialog,
            cancel.Token);
        dialog.ShowDialog(this);
        return await task;
    }

    private async Task<bool> RunPublishAsync(
        OcxRelaunchPlan plan, string source, string rid,
        PublishProgressDialog dialog, CancellationToken cancel)
    {
        var command = plan.PublishCommand ??
            OcxIdeRelaunch.PublishCommand(source, rid,
                plan.PublishOutputDirectory!);
        var start = new ProcessStartInfo
        {
            FileName = "dotnet",
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
        };
        foreach (var argument in OcxIdeRelaunch.PublishArguments(
                     source, rid, plan.PublishOutputDirectory!))
            start.ArgumentList.Add(argument);

        var collected = new System.Text.StringBuilder();
        var gate = new object();
        void OnLine(string? line)
        {
            if (line is null) return;
            lock (gate) collected.AppendLine(line);
            if (IsDisposed) return;
            BeginInvoke(() =>
            {
                _output.AppendText(line + "\r\n");
                _output.SelectionStart = _output.TextLength;
                _output.ScrollToCaret();
                dialog.AppendLog(line);
            });
        }

        try
        {
            using var process = Process.Start(start)!;
            process.OutputDataReceived += (_, e) => OnLine(e.Data);
            process.ErrorDataReceived += (_, e) => OnLine(e.Data);
            process.BeginOutputReadLine();
            process.BeginErrorReadLine();
            using var registration = cancel.Register(() =>
            {
                try { process.Kill(entireProcessTree: true); }
                catch (InvalidOperationException) { }
            });
            await process.WaitForExitAsync();
            // Drain async line events before reading the log, but
            // never hang on it: MSBuild server nodes can keep the
            // pipe open after dotnet itself exits.
            process.WaitForExit(2000);
            string output;
            lock (gate) output = collected.ToString();
            dialog.CloseFromWorker();
            if (cancel.IsCancellationRequested)
            {
                LogRelaunch($"{rid} IDE publish 취소됨.");
                MessageBox.Show(this, "publish를 취소했습니다.",
                    "VB7 IDE", MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return false;
            }
            if (process.ExitCode != 0 ||
                !File.Exists(plan.IdeExePath))
            {
                LogRelaunch(
                    $"{rid} IDE publish 실패(종료 코드 " +
                    $"{process.ExitCode}).");
                ShowError(OcxIdeRelaunch.PublishFailureMessage(
                    rid, command, process.ExitCode, output));
                return false;
            }
            LogRelaunch(
                $"{rid} IDE publish 완료: {plan.IdeExePath} " +
                "(다음부터는 캐시를 재사용합니다)");
            return true;
        }
        catch (Exception ex)
        {
            dialog.CloseFromWorker();
            string output;
            lock (gate) output = collected.ToString();
            LogRelaunch($"{rid} IDE publish 시작 실패: {ex.Message}");
            ShowError(OcxIdeRelaunch.PublishFailureMessage(
                rid, command, null,
                output + "\n" + ex.Message));
            return false;
        }
    }

    private void OpenProject()
    {
        if (!ConfirmDiscardIfDirty()) return;
        using var dialog = new OpenFileDialog
        {
            Filter = "VB6 project (*.vbp)|*.vbp|All files (*.*)|*.*",
            Title = "Open project",
        };
        if (dialog.ShowDialog(this) == DialogResult.OK)
            OpenProjectPath(dialog.FileName);
    }

    private void OpenProjectPath(string path)
    {
        try
        {
            SetProject(ProjectSession.Open(path));
        }
        catch (Exception ex)
        {
            ShowError($"Could not open {path}:\n{ex.Message}");
        }
    }

    private void RebuildRecentMenu()
    {
        _recentMenu.DropDownItems.Clear();
        if (_recent.Items.Count == 0)
        {
            _recentMenu.DropDownItems.Add(new ToolStripMenuItem(
                "(No recent projects)") { Enabled = false });
            return;
        }
        foreach (var path in _recent.Items)
        {
            var captured = path;
            var item = new ToolStripMenuItem(path);
            item.Click += (_, _) =>
            {
                if (!ConfirmDiscardIfDirty()) return;
                if (!File.Exists(captured))
                {
                    ShowError($"Project file not found:\n{captured}");
                    return;
                }
                OpenProjectPath(captured);
            };
            _recentMenu.DropDownItems.Add(item);
        }
    }

    private bool ConfirmDiscardIfDirty()
    {
        FlushAllViews();
        if (_project is null || !_project.IsDirty) return true;
        var answer = MessageBox.Show(this,
            "The project has unsaved changes. Save them first?",
            "VB7 IDE", MessageBoxButtons.YesNoCancel,
            MessageBoxIcon.Question);
        return answer switch
        {
            DialogResult.Yes => SaveAll(),
            DialogResult.No => true,
            _ => false,
        };
    }

    private void OnFormClosing(object? sender, FormClosingEventArgs e)
    {
        if (!ConfirmDiscardIfDirty())
        {
            e.Cancel = true;
            return;
        }
        _findDialog?.Dispose();
    }

    // ---- documents -------------------------------------------------------------

    private DocumentView OpenDocument(ProjectDocument document,
        bool design)
    {
        if (!_views.TryGetValue(document, out var view))
        {
            view = new DocumentView(document);
            view.CodeEdited += _ => RefreshAll();
            view.CaretMoved += _ => UpdateStatusBar();
            view.Editor.OverwriteMode = _overwriteMode;
            view.OverwriteModeChanged += v =>
                SetOverwriteMode(v.Editor.OverwriteMode);
            view.ViewChanged += _ => UpdateRightPanel();
            view.HandlerRequested += (v, control, eventName) =>
                v.EnsureHandlerAndJump(control, eventName);
            view.PropertiesRequested += (_, _) =>
                _inspector.FocusProperties();
            view.DiagnosticLog += message =>
            {
                _output.AppendText($"> {message}\r\n");
                _output.SelectionStart = _output.TextLength;
                _output.ScrollToCaret();
            };
            _views[document] = view;
            _docs.TabPages.Add(view.Page);
        }
        _docs.SelectedTab = view.Page;
        // Activate explicitly: SelectedIndexChanged does not fire
        // for the first tab (startup form, added before the handle
        // exists) nor when re-opening the already-selected tab, and
        // the Toolbox/inspector enable state follows the active
        // view. Flush the previously active view's code first,
        // mirroring OnActiveDocumentChanged.
        if (_activeView is not null && _activeView != view)
            _activeView.FlushCode();
        _active.Opened(view);
        if (view.IsForm)
        {
            if (design) view.ShowDesign();
            else view.ShowCode();
        }
        UpdateRightPanel();
        RefreshExplorer();
        return view;
    }

    private void CloseView(DocumentView view)
    {
        view.FlushCode();
        _views.Remove(view.Document);
        _docs.TabPages.Remove(view.Page);
        view.Page.Dispose();
        _active.Closed(view, _docs.SelectedTab?.Tag as DocumentView);
        UpdateRightPanel();
    }

    private void CloseAllViews()
    {
        foreach (var view in _views.Values.ToList())
        {
            _docs.TabPages.Remove(view.Page);
            view.Page.Dispose();
        }
        _views.Clear();
        _active.Cleared();
        UpdateRightPanel();
    }

    private void OnActiveDocumentChanged()
    {
        var next = _docs.SelectedTab?.Tag as DocumentView;
        if (_activeView is not null && _activeView != next)
            _activeView.FlushCode();
        _active.Selected(next);
        UpdateRightPanel();
        UpdateStatusBar();
        RefreshExplorer();
    }

    private void OnDocsMouseDown(object? sender, MouseEventArgs e)
    {
        for (var i = 0; i < _docs.TabPages.Count; i++)
        {
            if (!_docs.GetTabRect(i).Contains(e.Location)) continue;
            if (e.Button == MouseButtons.Middle &&
                _docs.TabPages[i].Tag is DocumentView view)
            {
                CloseView(view);
            }
            else if (e.Button == MouseButtons.Right)
            {
                _docs.SelectedIndex = i;
                var menu = new ContextMenuStrip { Font = Theme.Ui };
                var close = new ToolStripMenuItem("Close");
                close.Click += (_, _) =>
                {
                    if (_activeView is { } active) CloseView(active);
                };
                menu.Items.Add(close);
                menu.Show(_docs, e.Location);
            }
            return;
        }
    }

    private DesignerSession? ActiveDesigner =>
        _activeView is { IsDesignActive: true }
            ? _activeView.Document.Designer
            : null;

    private void ShowCodeView()
    {
        if (_activeView is { IsForm: true } view)
        {
            view.ShowCode();
            view.Editor.Focus();
            UpdateRightPanel();
        }
    }

    private void ShowDesignView()
    {
        if (_activeView is { IsForm: true } view)
        {
            view.ShowDesign();
            UpdateRightPanel();
        }
    }

    private void UpdateRightPanel()
    {
        // Toolbox stays visible (View > Toolbox toggles it); only
        // its enabled state follows the Design tab. Hiding the
        // whole panel outside Design view is what made the toolbox
        // "missing" in the first Windows user test.
        //
        // Missed-event fallback: if the tracker has no active view
        // but a document tab is selected, adopt it. Together with
        // explicit activation in OpenDocument this keeps palette +
        // inspector usable from the first shown form onward.
        if (_activeView is null &&
            _docs.SelectedTab?.Tag is DocumentView selected)
            _active.Selected(selected);
        var kind = _activeView switch
        {
            null => ActiveViewKind.None,
            { IsDesignActive: true } => ActiveViewKind.FormDesign,
            { IsForm: true } => ActiveViewKind.FormCode,
            _ => ActiveViewKind.CodeOnly,
        };
        var state = RightPanelState.Resolve(_toolboxVisible, kind);
        _rightPanel.Visible = state.PanelVisible;
        _rightSplitter.Visible = state.PanelVisible;
        _palette.Enabled = state.PaletteEnabled;
        _toolboxHint.Visible = state.HintVisible;
        _inspector.SetSession(state.InspectorBound
            ? _activeView!.Document.Designer
            : null);
        if (_snapMenuItem is not null &&
            _activeView?.Document.Designer is { } designer)
            _snapMenuItem.Checked = designer.SnapEnabled;
        UpdateEmptyHint();
        UpdateStatusBar();
    }

    /// <summary>Center empty-state hint while no document tab is
    /// open: how to create/open a project from the empty IDE, or
    /// how to open a document from the explorer.</summary>
    private void UpdateEmptyHint()
    {
        _emptyHint.Visible = _docs.TabPages.Count == 0;
        _emptyHintText.Text = _project is null
            ? "No project open.\n\n" +
              "File ▸ New Project…\n" +
              "File ▸ Open Project…  (Ctrl+O)\n" +
              "File ▸ Recent Projects"
            : "No document open.\n\n" +
              "Double-click a form, module or class\n" +
              "in the Project Explorer.";
    }

    private void OnPaletteAddRequested(PaletteItem item)
    {
        if (ActiveDesigner is { } designer)
            designer.AddControl(item);
        else
            SetStatus("Open a form in Design view to add controls.");
    }

    private void AddReference()
    {
        if (_project is null)
        {
            SetStatus("Open or create a project first.");
            return;
        }
        using var dialog = new AddReferenceDialog(_project);
        var applied = dialog.ShowDialog(this) == DialogResult.OK;
        RefreshAll();
        // Show the user where the added controls landed.
        if (applied && _project.CustomPaletteItems().Count > 0)
            _palette.ScrollToCustomGroup();
    }

    private void FlushAllViews()
    {
        foreach (var view in _views.Values) view.FlushCode();
    }

    // ---- Project Explorer -------------------------------------------------------

    private void RefreshExplorer()
    {
        if (_project is null)
        {
            if (_explorerSignature != "none")
            {
                _explorerSignature = "none";
                _explorer.Nodes.Clear();
                _explorer.Nodes.Add(
                    "(No project — File ▸ New / Open Project)");
            }
            return;
        }
        var signature = _project.Project.Name + "|" +
            _project.Project.Startup + "|" +
            string.Join("|", _project.Project.References.Select(r =>
                r.Identity)) + "|" +
            string.Join("|", _project.Project.ToolboxControls.Select(e =>
                e.AssemblyPath + ";" + e.FullTypeName)) + "|" +
            string.Join("|", _project.Documents.Select(d =>
                $"{d.Item.Kind}:{d.Item.Name}:" +
                $"{(d.IsDirty || ViewDirty(d) ? "*" : "")}:" +
                $"{_gitRepo.MarkerFor(d.Item.RelativePath, _project.ProjectDirectory)}"));
        if (signature == _explorerSignature)
        {
            SelectExplorerNode(_activeView?.Document);
            return;
        }
        _explorerSignature = signature;
        _explorer.BeginUpdate();
        try
        {
            _explorer.Nodes.Clear();
            var root = new TreeNode(
                _project.Project.Name +
                (_project.IsDirty ? " *" : ""))
            {
                Tag = "project",
                ToolTipText = _project.ProjectPath,
            };
            _explorer.Nodes.Add(root);
            foreach (var (kind, label) in new[]
            {
                (ProjectItemKind.Form, "Forms"),
                (ProjectItemKind.Module, "Modules"),
                (ProjectItemKind.Class, "Classes"),
            })
            {
                var group = new TreeNode(label) { Tag = kind };
                foreach (var doc in _project.Documents.Where(
                             d => d.Item.Kind == kind))
                {
                    var isStartup = kind == ProjectItemKind.Form &&
                        _project.Project.Startup is { } startup &&
                        startup.Equals(doc.Item.Name,
                            StringComparison.OrdinalIgnoreCase);
                    var gitMarker = _gitRepo.MarkerFor(
                        doc.Item.RelativePath,
                        _project.ProjectDirectory);
                    group.Nodes.Add(new TreeNode(
                        doc.Item.Name +
                        (isStartup ? "  ▶" : "") +
                        (doc.IsDirty || ViewDirty(doc) ? " *" : "") +
                        (gitMarker is null ? "" : $"  [{gitMarker}]"))
                    {
                        Tag = doc,
                        ToolTipText = doc.Item.RelativePath +
                            (gitMarker is null
                                ? ""
                                : $"  (git: {gitMarker})"),
                    });
                }
                root.Nodes.Add(group);
            }
            var referencesNode = new TreeNode("References")
            {
                Tag = "references",
            };
            foreach (var reference in _project.Project.References)
            {
                var exists = reference.FileExists(
                    _project.ProjectDirectory);
                referencesNode.Nodes.Add(new TreeNode(
                    reference.Name +
                    (exists ? "" : "  (missing)"))
                {
                    Tag = reference,
                    ToolTipText = $"{reference.Kind}: {reference.Path}" +
                        (reference.Guid is null
                            ? "" : $"\n{reference.Guid} {reference.Version}"),
                });
            }
            root.Nodes.Add(referencesNode);
            _explorer.ExpandAll();
        }
        finally
        {
            _explorer.EndUpdate();
        }
        SelectExplorerNode(_activeView?.Document);
    }

    private bool ViewDirty(ProjectDocument doc) =>
        _views.TryGetValue(doc, out var view) && view.HasUnflushedCode;

    private void SelectExplorerNode(ProjectDocument? document)
    {
        if (document is null) return;
        foreach (TreeNode root in _explorer.Nodes)
        foreach (TreeNode group in root.Nodes)
        foreach (TreeNode node in group.Nodes)
            if (node.Tag == document)
            {
                _explorer.SelectedNode = node;
                return;
            }
    }

    private ProjectDocument? SelectedDocument() =>
        _explorer.SelectedNode?.Tag as ProjectDocument
        ?? _activeView?.Document;

    private void OnExplorerDoubleClick(object? sender,
        TreeNodeMouseClickEventArgs e)
    {
        if (e.Node?.Tag is ProjectDocument doc)
            OpenDocument(doc, design: doc.Designer is not null);
    }

    private void BuildExplorerMenu()
    {
        _explorerMenu.Items.Clear();
        ToolStripMenuItem Item(string text, EventHandler onClick)
        {
            var item = new ToolStripMenuItem(text);
            item.Click += onClick;
            return item;
        }
        switch (_explorer.SelectedNode?.Tag)
        {
            case ProjectDocument doc:
                if (doc.Designer is not null)
                    _explorerMenu.Items.Add(Item("Open Design",
                        (_, _) => OpenDocument(doc, design: true)));
                _explorerMenu.Items.Add(Item("Open Code",
                    (_, _) => OpenDocument(doc, design: false)));
                _explorerMenu.Items.Add(new ToolStripSeparator());
                if (doc.Item.Kind == ProjectItemKind.Form)
                {
                    var startup = new ToolStripMenuItem("Set as Startup")
                    {
                        Checked = _project?.Project.Startup?.Equals(
                            doc.Item.Name,
                            StringComparison.OrdinalIgnoreCase) == true,
                    };
                    startup.Click += (_, _) => SetAsStartup(doc);
                    _explorerMenu.Items.Add(startup);
                }
                _explorerMenu.Items.Add(Item("Rename…",
                    (_, _) => RenameItem(doc)));
                _explorerMenu.Items.Add(Item("Remove",
                    (_, _) => RemoveItem(doc)));
                break;
            case ProjectItemKind kind:
                _explorerMenu.Items.Add(Item($"Add {kind}…",
                    (_, _) => AddItem(kind)));
                break;
            case ProjectReference reference:
                _explorerMenu.Items.Add(Item("Remove Reference",
                    (_, _) =>
                    {
                        _project?.RemoveReference(reference);
                    }));
                _explorerMenu.Items.Add(Item("Add Reference…",
                    (_, _) => AddReference()));
                break;
            case "references":
                _explorerMenu.Items.Add(Item("Add Reference…",
                    (_, _) => AddReference()));
                break;
            default:
                _explorerMenu.Items.Add(Item("Add Form…",
                    (_, _) => AddItem(ProjectItemKind.Form)));
                _explorerMenu.Items.Add(Item("Add Module…",
                    (_, _) => AddItem(ProjectItemKind.Module)));
                _explorerMenu.Items.Add(Item("Add Class…",
                    (_, _) => AddItem(ProjectItemKind.Class)));
                _explorerMenu.Items.Add(new ToolStripSeparator());
                _explorerMenu.Items.Add(Item("Add Reference…",
                    (_, _) => AddReference()));
                _explorerMenu.Items.Add(Item("Project Properties…",
                    (_, _) => ProjectProperties()));
                break;
        }
    }

    // ---- project item operations --------------------------------------------------

    private void AddItem(ProjectItemKind kind)
    {
        if (_project is null)
        {
            SetStatus("Open or create a project first.");
            return;
        }
        var baseName = kind switch
        {
            ProjectItemKind.Form => "Form",
            ProjectItemKind.Module => "Module",
            _ => "Class",
        };
        var n = 1;
        while (_project.FindDocument(baseName + n) is not null) n++;
        var name = InputDialog.Show(this, $"Add {kind}",
            $"{kind} name:", baseName + n);
        if (string.IsNullOrEmpty(name)) return;
        try
        {
            var doc = kind switch
            {
                ProjectItemKind.Form => _project.AddForm(name),
                ProjectItemKind.Module => _project.AddModule(name),
                _ => _project.AddClass(name),
            };
            OpenDocument(doc, design: doc.Designer is not null);
            SetStatus($"Added {doc.Item.RelativePath} " +
                      "(Save All writes the .vbp entry).");
        }
        catch (Exception ex)
        {
            ShowError(ex.Message);
        }
        RefreshAll();
    }

    private void RemoveItem(ProjectDocument doc)
    {
        if (_project is null) return;
        if (_views.TryGetValue(doc, out var view)) view.FlushCode();
        var (confirmed, deleteFile) = RemoveItemDialog.Show(
            this, doc.Item.Name, Path.GetFileName(doc.FullPath));
        if (!confirmed) return;
        try
        {
            _project.RemoveItem(doc, deleteFile);
            if (_views.TryGetValue(doc, out var open)) CloseView(open);
            SetStatus($"Removed {doc.Item.Name} from the project.");
        }
        catch (Exception ex)
        {
            ShowError(ex.Message);
        }
        RefreshAll();
    }

    private void RenameItem(ProjectDocument doc)
    {
        if (_project is null) return;
        if (_views.TryGetValue(doc, out var view)) view.FlushCode();
        var name = InputDialog.Show(this, "Rename Item",
            $"New name for '{doc.Item.Name}':", doc.Item.Name);
        if (string.IsNullOrEmpty(name) || name == doc.Item.Name) return;
        try
        {
            _project.RenameItem(doc, name);
            if (_views.TryGetValue(doc, out var open))
            {
                open.ReloadCodeIfNeeded();
                open.RefreshTitle();
            }
            SetStatus($"Renamed to {name}.");
        }
        catch (Exception ex)
        {
            ShowError(ex.Message);
        }
        RefreshAll();
    }

    private void SetAsStartup(ProjectDocument doc)
    {
        if (_project is null || doc.Item.Kind != ProjectItemKind.Form)
            return;
        _project.SetStartup(doc.Item.Name);
        SetStatus($"Startup form: {doc.Item.Name}");
        RefreshAll();
    }

    private void ProjectProperties()
    {
        if (_project is null)
        {
            SetStatus("Open or create a project first.");
            return;
        }
        using var dialog = new ProjectPropertiesDialog(_project);
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        if (dialog.Version is null)
        {
            ShowError("File version must be Major.Minor.Revision " +
                      "(e.g. 1.0.0).");
            return;
        }
        try
        {
            _project.SetProjectName(dialog.ProjectName);
            _project.SetExeName(dialog.ExeName);
            _project.SetStartup(dialog.Startup);
            _project.SetDeployment(dialog.Deployment);
            _project.SetKeepGenerated(dialog.KeepGenerated);
            _project.SetVersionInfo(dialog.Version,
                dialog.AutoIncrementVersion);
            if (dialog.IconSourcePath is { } iconSource)
            {
                try
                {
                    _project.ImportProjectIcon(iconSource);
                }
                catch (IOException ex)
                {
                    if (MessageBox.Show(this,
                            ex.Message + "\n\nOverwrite it?",
                            "Project Properties",
                            MessageBoxButtons.YesNo,
                            MessageBoxIcon.Question) != DialogResult.Yes)
                        throw new InvalidOperationException(
                            "Project icon not changed.");
                    _project.ImportProjectIcon(iconSource,
                        overwrite: true);
                }
            }
            else if (dialog.IconCleared)
                _project.SetProjectIcon(null);
            SetStatus("Project properties updated " +
                      "(Save All writes the .vbp).");
        }
        catch (Exception ex)
        {
            ShowError(ex.Message);
        }
        RefreshAll();
    }

    // ---- source control (Git v1) -----------------------------------------------------
    //
    // System git CLI via VB7.IDE.Core.GitService. Status bar shows
    // branch + changed count; explorer nodes carry [M]/[?]/[A]
    // markers. No merge-conflict UI / history graph in v1: git's
    // own output lands in the Output panel.

    private async Task<bool> EnsureGitAvailableAsync()
    {
        _gitAvailable ??= await _git.IsGitAvailableAsync();
        if (_gitAvailable.Value) return true;
        ShowError(
            "Git was not found on PATH.\n\n" +
            "Install Git for Windows (https://git-scm.com) and " +
            "restart the IDE to use source control.");
        return false;
    }

    private async Task RefreshGitStatusAsync()
    {
        if (_project is null)
        {
            _gitRepo = GitRepoStatus.NotARepository;
            _gitStatus.Text = "";
            return;
        }
        try
        {
            _gitAvailable ??= await _git.IsGitAvailableAsync();
            _gitRepo = _gitAvailable.Value
                ? await _git.GetStatusAsync(_project.ProjectDirectory)
                : GitRepoStatus.NotARepository;
        }
        catch (Exception)
        {
            _gitRepo = GitRepoStatus.NotARepository;
        }
        _gitStatus.Text = _gitRepo.StatusText;
        _explorerSignature = ""; // markers may have changed
        RefreshExplorer();
    }

    private void LogGitOutput(string title, string output)
    {
        ShowOutputPanel(true);
        _outputTabs.SelectedIndex = 0;
        _output.AppendText($"> git {title}\r\n" +
            output.Replace("\n", "\r\n"));
        if (!output.EndsWith('\n')) _output.AppendText("\r\n");
        _output.SelectionStart = _output.TextLength;
        _output.ScrollToCaret();
    }

    private async Task GitInitAsync()
    {
        if (_project is null || _gitBusy)
        {
            if (_project is null)
                SetStatus("Open or create a project first.");
            return;
        }
        if (!await EnsureGitAvailableAsync()) return;
        if (GitService.FindRepositoryRoot(
                _project.ProjectDirectory) is { } existing)
        {
            SetStatus($"Already a Git repository: {existing}");
            await RefreshGitStatusAsync();
            return;
        }
        _gitBusy = true;
        try
        {
            SaveAll();
            var output = await _git.InitializeRepositoryAsync(
                _project.ProjectDirectory);
            LogGitOutput("init", output +
                ".gitignore written (bin/ and obj/ excluded).\n");
            SetStatus("Git repository initialized. " +
                      "Source Control ▸ Commit… for the first commit.");
        }
        catch (Exception ex)
        {
            ShowError(ex.Message);
        }
        finally
        {
            _gitBusy = false;
            await RefreshGitStatusAsync();
        }
    }

    private async Task GitCommitAsync()
    {
        if (_project is null || _gitBusy)
        {
            if (_project is null)
                SetStatus("Open or create a project first.");
            return;
        }
        if (!await EnsureGitAvailableAsync()) return;
        if (GitService.FindRepositoryRoot(
                _project.ProjectDirectory) is null)
        {
            ShowError(
                "This project is not in a Git repository yet.\n\n" +
                "Use Source Control ▸ Initialize Repository first.");
            return;
        }
        SaveAll();
        await RefreshGitStatusAsync();
        var changed = _gitRepo.Entries
            .Select(e => $"{e.Marker}  {e.Path}")
            .ToList();
        var message = CommitDialog.Show(this, changed);
        if (message is null) return;
        _gitBusy = true;
        try
        {
            var output = await _git.CommitAllAsync(
                _project.ProjectDirectory, message);
            LogGitOutput("commit", output);
            SetStatus("Committed: " + message.Split('\n')[0]);
        }
        catch (Exception ex)
        {
            LogGitOutput("commit", ex.Message + "\n");
            ShowError(ex.Message);
        }
        finally
        {
            _gitBusy = false;
            await RefreshGitStatusAsync();
        }
    }

    private async Task GitPushPullAsync(bool push)
    {
        if (_project is null || _gitBusy)
        {
            if (_project is null)
                SetStatus("Open or create a project first.");
            return;
        }
        if (!await EnsureGitAvailableAsync()) return;
        _gitBusy = true;
        try
        {
            var output = push
                ? await _git.PushAsync(_project.ProjectDirectory)
                : await _git.PullAsync(_project.ProjectDirectory);
            LogGitOutput(push ? "push" : "pull",
                output.Length == 0 ? "(up to date)\n" : output);
            SetStatus(push ? "Pushed." : "Pulled.");
            if (!push)
            {
                // Files may have changed on disk; reopen documents.
                var path = _project.ProjectPath;
                SetProject(ProjectSession.Open(path));
            }
        }
        catch (Exception ex)
        {
            LogGitOutput(push ? "push" : "pull", ex.Message + "\n");
            ShowError(ex.Message);
        }
        finally
        {
            _gitBusy = false;
            await RefreshGitStatusAsync();
        }
    }

    // ---- save ------------------------------------------------------------------------

    private void SaveCurrent()
    {
        if (_activeView is not { } view)
        {
            SaveAll();
            return;
        }
        try
        {
            view.FlushCode();
            view.Document.Save();
            SetStatus($"Saved {view.Document.FullPath}");
        }
        catch (Exception ex)
        {
            ShowError(ex.Message);
        }
        RefreshAll();
    }

    private bool SaveAll()
    {
        if (_project is null) return true;
        try
        {
            FlushAllViews();
            _project.SaveAll();
            SetStatus($"Saved all — {_project.ProjectPath}");
            RefreshAll();
            _ = RefreshGitStatusAsync();
            return true;
        }
        catch (Exception ex)
        {
            ShowError(ex.Message);
            return false;
        }
    }

    // ---- build / make / run --------------------------------------------------------------

    private async Task MakeAsync()
    {
        if (_project is null)
        {
            SetStatus("Open or create a project first.");
            return;
        }
        using var picker = new FolderBrowserDialog
        {
            Description = "Make: choose the output folder for the exe",
            SelectedPath = Directory.Exists(
                    _project.DefaultOutputDirectory)
                ? _project.DefaultOutputDirectory
                : _project.ProjectDirectory,
        };
        if (picker.ShowDialog(this) != DialogResult.OK) return;
        await BuildAsync(picker.SelectedPath, runAfter: false);
    }

    /// <summary>
    /// Save All, run vb7c through BuildService, show Output/Error
    /// List. When ExeName differs from the project name, vb7c still
    /// writes Name.exe; Make renames it to the ExeName destination
    /// (ProjectSession.ExpectedExePath) so the output folder holds
    /// only the runnable exe, and reports that path/size.
    /// </summary>
    private async Task<bool> BuildAsync(string? outputDirectory,
        bool runAfter)
    {
        if (_project is null)
        {
            SetStatus("Open or create a project first.");
            return false;
        }
        if (_building) return false;
        var project = _project;
        if (!SaveAll()) return false;

        var vb7c = BuildService.ResolveVb7c();
        if (vb7c is null)
        {
            using var dialog = new OpenFileDialog
            {
                Filter = "vb7c (vb7c.dll;vb7c.exe)|vb7c.dll;vb7c.exe",
                Title = "Locate vb7c",
            };
            if (dialog.ShowDialog(this) != DialogResult.OK) return false;
            vb7c = dialog.FileName;
            Environment.SetEnvironmentVariable("VB7C", vb7c);
        }

        var command = _buildService.BuildCommand(
            project, vb7c, outputDirectory);
        var outDir = outputDirectory ?? project.DefaultOutputDirectory;
        ShowOutputPanel(true);
        _outputTabs.SelectedIndex = 0;
        _output.Text = $"> {command.DisplayText}\r\n";
        _errors.Items.Clear();
        SetStatus("Building…");
        _building = true;
        SetBuildButtonsEnabled(false);
        try
        {
            var (exitCode, output) = await _buildService.RunAsync(command);
            _output.AppendText(output.Replace("\n", "\r\n"));
            var errors = BuildOutputParser.Parse(output, project);
            foreach (var error in errors)
            {
                var item = new ListViewItem(
                    error.File is null
                        ? ""
                        : Path.GetFileName(error.File));
                item.SubItems.Add(error.Line?.ToString() ?? "");
                item.SubItems.Add(error.Column?.ToString() ?? "");
                item.SubItems.Add(error.Message);
                item.Tag = error;
                _errors.Items.Add(item);
            }
            if (exitCode != 0)
            {
                if (errors.Count > 0) _outputTabs.SelectedIndex = 1;
                SetStatus($"Build failed (exit {exitCode})" +
                          (errors.Count > 0
                              ? $" — {errors.Count} error(s), " +
                                "double-click to jump."
                              : ". See Output."));
                return false;
            }

            // vb7c already wrote the incremented RevisionVer to
            // the .vbp; keep the IDE model in sync.
            if (project.AutoIncrementVersionEnabled)
            {
                project.SyncAutoIncrementedVersion();
                _output.AppendText(
                    $"Version: {project.Project.Version.FileVersionText} " +
                    "(auto-incremented)\r\n");
            }
            var finalExe = FinalizeExe(project, command, outDir);
            if (finalExe is not null && File.Exists(finalExe))
            {
                var size = new FileInfo(finalExe).Length;
                _output.AppendText(
                    $"Output: {finalExe} ({size:N0} bytes)\r\n");
                SetStatus($"Built {finalExe} ({size:N0} bytes)");
            }
            else
            {
                SetStatus("Build succeeded.");
            }
            _output.SelectionStart = _output.TextLength;
            _output.ScrollToCaret();

            if (runAfter && finalExe is not null && File.Exists(finalExe))
            {
                Process.Start(new ProcessStartInfo(finalExe)
                {
                    UseShellExecute = true,
                    WorkingDirectory = outDir,
                });
                SetStatus($"Running {Path.GetFileName(finalExe)}");
            }
            return true;
        }
        catch (Exception ex)
        {
            _output.AppendText(ex.Message + "\r\n");
            SetStatus("Build error: " + ex.Message);
            return false;
        }
        finally
        {
            _building = false;
            SetBuildButtonsEnabled(true);
            RefreshAll();
        }
    }

    private string? FinalizeExe(ProjectSession project,
        CompileCommand command, string outDir)
    {
        var produced = command.ExpectedExePath;
        var final = project.ExpectedExePath(outDir);
        if (produced is not null &&
            !produced.Equals(final, StringComparison.OrdinalIgnoreCase) &&
            File.Exists(produced))
        {
            Directory.CreateDirectory(outDir);
            File.Move(produced, final, overwrite: true);
            _output.AppendText(
                $"ExeName: renamed {Path.GetFileName(produced)} → " +
                $"{Path.GetFileName(final)}\r\n");
        }
        return File.Exists(final) ? final : produced;
    }

    private void SetBuildButtonsEnabled(bool enabled)
    {
        if (_buildButton is not null) _buildButton.Enabled = enabled;
        if (_runButton is not null) _runButton.Enabled = enabled;
    }

    /// <summary>Top-level exception guard target (Program hooks
    /// Application.ThreadException): a designer/IDE exception is
    /// logged to the Output panel and shown, and the IDE keeps
    /// running instead of stopping. Never silent.</summary>
    public void ReportUnhandledException(Exception ex)
    {
        ShowOutputPanel(true);
        _outputTabs.SelectedIndex = 0;
        _output.AppendText(
            $"> Unhandled exception: {ex.GetType().Name}: {ex.Message}\r\n" +
            ex + "\r\n");
        _output.SelectionStart = _output.TextLength;
        _output.ScrollToCaret();
        MessageBox.Show(this,
            $"{ex.GetType().Name}: {ex.Message}\n\n" +
            "The IDE recovered and keeps running. " +
            "Details are in the Output panel.",
            "VB7 IDE", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    private void ShowOutputPanel(bool show)
    {
        _outputPanel.Visible = show;
        _outputSplitter.Visible = show;
        if (_outputMenuItem is not null &&
            _outputMenuItem.Checked != show)
            _outputMenuItem.Checked = show;
    }

    /// <summary>
    /// Error List double-click. Line semantics (from vb7c): module-
    /// prefixed parse errors carry code-section lines, so they jump
    /// straight into the editor; bare "line L" errors are .frm
    /// designer-section lines (no document to jump into — the form
    /// design is the place to look); generated-.cs errors point at
    /// compiler output, shown in the Output tab.
    /// </summary>
    private void JumpToSelectedError()
    {
        if (_errors.SelectedItems.Count == 0 || _project is null) return;
        if (_errors.SelectedItems[0].Tag is not BuildError error) return;
        if (error.File is null)
        {
            SetStatus(error.Line is { } line
                ? $"Designer-section error at .frm line {line}: " +
                  error.Message
                : error.Message);
            _outputTabs.SelectedIndex = 0;
            return;
        }
        if (error.File.EndsWith(".cs", StringComparison.OrdinalIgnoreCase))
        {
            SetStatus("Generated C# error — see Output: " + error.Raw);
            _outputTabs.SelectedIndex = 0;
            return;
        }
        var doc = _project.FindDocument(
                      Path.GetFileNameWithoutExtension(error.File))
                  ?? _project.FindDocument(error.File);
        if (doc is null)
        {
            SetStatus($"Cannot find document for {error.File}");
            return;
        }
        var view = OpenDocument(doc, design: false);
        // vb7c columns come from ANTLR (0-based); the editor's
        // JumpToCodeLine column is 1-based.
        view.JumpToCodeLine(error.Line ?? 1, (error.Column ?? 0) + 1);
    }

    // ---- find / replace / go to line ---------------------------------------------------

    private void ShowFind(bool replace)
    {
        if (_activeView is null)
        {
            SetStatus("Open a document first.");
            return;
        }
        _findDialog ??= new FindReplaceDialog(
            () => _activeView, SetStatus);
        _findDialog.ShowFor(replace, this);
    }

    private void GoToLine()
    {
        if (_activeView is not { } view)
        {
            SetStatus("Open a document first.");
            return;
        }
        view.ShowCode();
        UpdateRightPanel();
        var line = GoToLineDialog.Show(
            this, view.Editor.CaretLine, view.Editor.LineCount);
        if (line is { } target)
        {
            view.Editor.JumpToLine(target);
            view.Editor.Focus();
        }
    }

    // ---- edit dispatch ---------------------------------------------------------------------

    private void EditUndo()
    {
        if (_activeView is { IsDesignActive: true } design)
            design.Document.Designer?.Undo();
        else if (_activeView is { } code && code.Editor.Inner.CanUndo)
            code.Editor.Inner.Undo();
    }

    private void EditRedo()
    {
        if (_activeView is { IsDesignActive: true } design)
            design.Document.Designer?.Redo();
        else if (_activeView is { } code && code.Editor.Inner.CanRedo)
            code.Editor.Inner.Redo();
    }

    // ---- refresh / status ---------------------------------------------------------------------

    private bool _refreshingAll;
    private bool _refreshAllPending;

    private void RefreshAll()
    {
        // Reentrancy guard: RefreshAll is the project Changed
        // handler; anything it touches that raises Changed again
        // (palette/explorer/status side effects) must queue one
        // more round, not recurse until StackOverflow
        // (Add Reference OK path, 2026-12-13).
        if (_refreshingAll)
        {
            _refreshAllPending = true;
            return;
        }
        _refreshingAll = true;
        try
        {
            for (var round = 0; round < 16; round++)
            {
                _refreshAllPending = false;
                RefreshAllCore();
                if (!_refreshAllPending) break;
            }
        }
        finally
        {
            _refreshingAll = false;
            _refreshAllPending = false;
        }
    }

    private void RefreshAllCore()
    {
        // Close views whose document left the project (Remove).
        if (_project is not null)
        {
            foreach (var view in _views.Values
                         .Where(v => !_project.Documents.Contains(
                             v.Document))
                         .ToList())
                CloseView(view);
        }
        foreach (var view in _views.Values) view.RefreshTitle();
        _palette.SetCustomItems(_project?.CustomPaletteItems() ??
                                Array.Empty<PaletteItem>());
        RefreshExplorer();
        Text = _project is null
            ? "VB7 IDE"
            : $"VB7 IDE — {_project.Project.Name}" +
              $"{(_project.IsDirty || _views.Values.Any(
                  v => v.HasUnflushedCode) ? " *" : "")}" +
              $"  ({_project.ProjectPath})";
        UpdateEmptyHint();
        UpdateStatusBar();
    }

    /// <summary>Document-area status bar segments (VS Code style,
    /// under the Form/Code tabs): document name, Ln/Col +
    /// selection, Insert/Overwrite, line endings, encoding,
    /// language — plus the design-tab selection summary in the
    /// caret segment. Encoding/line endings describe the file and
    /// show on both tabs; caret/insert/language are code-only.
    /// The IDE-global bar (message + Git) is refreshed separately.</summary>
    private void UpdateStatusBar()
    {
        if (_activeView is null)
        {
            _docNameStatus.Text = "No document";
            _caretStatus.Text = "";
            _insertStatus.Text = "";
            _eolStatus.Text = "";
            _encodingStatus.Text = "";
            _languageStatus.Text = "";
            return;
        }
        _docNameStatus.Text =
            _activeView.Document.Item.RelativePath +
            (_activeView.IsForm
                ? _activeView.IsDesignActive
                    ? "  [Design]" : "  [Code]"
                : "");
        var format = _activeView.Document.Format;
        _eolStatus.Text = format.LineEndingLabel;
        _encodingStatus.Text = format.EncodingLabel;
        if (_activeView.IsDesignActive &&
            _activeView.Document.Designer is { } designer)
        {
            var primary = designer.PrimarySelection;
            _caretStatus.Text = primary is null ? "" :
                $"{primary.Name} ({primary.ShortType})" +
                (designer.Selection.Count > 1
                    ? $"  \u00b7  {designer.Selection.Count} selected"
                    : "");
            _insertStatus.Text = "";
            _languageStatus.Text = "";
        }
        else
        {
            var (line, column, selected) =
                _activeView.Editor.CaretStatus;
            _caretStatus.Text = EditorStatus.CaretSegment(
                line, column, selected);
            _insertStatus.Text =
                EditorStatus.InsertSegment(_overwriteMode);
            _languageStatus.Text = "VB6";
        }
    }

    private void SetOverwriteMode(bool overwrite)
    {
        _overwriteMode = overwrite;
        foreach (var view in _views.Values)
            view.Editor.OverwriteMode = overwrite;
        UpdateStatusBar();
    }

    private void ShowEncodingMenu()
    {
        if (_activeView is null || _docStatusStrip is null) return;
        var current = _activeView.Document.Format.Encoding;
        var menu = new ContextMenuStrip { Font = Theme.Ui };
        foreach (var kind in new[]
                 {
                     SourceEncodingKind.Utf8,
                     SourceEncodingKind.Utf8Bom,
                     SourceEncodingKind.Cp949,
                 })
        {
            var item = new ToolStripMenuItem(
                SourceText.EncodingLabel(kind))
            {
                Checked = kind == current,
            };
            item.Click += (_, _) => ConvertEncoding(kind);
            menu.Items.Add(item);
        }
        menu.Show(_docStatusStrip, new Point(
            _encodingStatus.Bounds.Left, 0),
            ToolStripDropDownDirection.AboveLeft);
    }

    private void ConvertEncoding(SourceEncodingKind kind)
    {
        if (_activeView is null) return;
        _activeView.FlushCode();
        var document = _activeView.Document;
        if (kind == SourceEncodingKind.Cp949)
        {
            var unmappable = SourceText.UnmappableInCp949(
                document.GetFullText());
            if (unmappable.Count > 0)
            {
                ShowError(
                    "Cannot convert to ANSI (CP949): these " +
                    "characters have no CP949 representation:\n" +
                    string.Join(" ", unmappable.Take(20)) +
                    "\nRemove or replace them first; nothing " +
                    "was changed.");
                return;
            }
        }
        document.SetFormat(document.Format with { Encoding = kind });
        SetStatus($"Encoding: {SourceText.EncodingLabel(kind)} " +
                  "(applies on save)");
        RefreshAll();
    }

    private void ShowLineEndingMenu()
    {
        if (_activeView is null || _docStatusStrip is null) return;
        var current = _activeView.Document.Format.LineEnding;
        var menu = new ContextMenuStrip { Font = Theme.Ui };
        foreach (var (kind, label) in new[]
                 {
                     (LineEndingKind.Crlf, "CRLF (Windows)"),
                     (LineEndingKind.Lf, "LF (Unix)"),
                 })
        {
            var item = new ToolStripMenuItem(label)
            {
                Checked = kind == current,
            };
            item.Click += (_, _) =>
            {
                if (_activeView is null) return;
                _activeView.FlushCode();
                var document = _activeView.Document;
                document.SetFormat(
                    document.Format with { LineEnding = kind });
                SetStatus($"Line endings: {label} " +
                          "(applies on save)");
                RefreshAll();
            };
            menu.Items.Add(item);
        }
        menu.Show(_docStatusStrip, new Point(
            _eolStatus.Bounds.Left, 0),
            ToolStripDropDownDirection.AboveLeft);
    }

    private void SetStatus(string text) => _status.Text = text;

    private void ShowError(string message) =>
        MessageBox.Show(this, message, "VB7 IDE",
            MessageBoxButtons.OK, MessageBoxIcon.Error);

    // ---- keyboard --------------------------------------------------------------------------------

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        switch (keyData)
        {
            case Keys.F5:
                _ = BuildAsync(null, runAfter: true);
                return true;
            case Keys.Control | Keys.Shift | Keys.B:
                _ = BuildAsync(null, runAfter: false);
                return true;
            case Keys.Control | Keys.S: SaveCurrent(); return true;
            case Keys.Control | Keys.Shift | Keys.S:
                SaveAll(); return true;
            case Keys.Control | Keys.O: OpenProject(); return true;
            case Keys.Control | Keys.Alt | Keys.X:
                if (_toolboxMenuItem is not null)
                    _toolboxMenuItem.Checked = !_toolboxMenuItem.Checked;
                return true;
            case Keys.Control | Keys.F:
                ShowFind(replace: false); return true;
            case Keys.Control | Keys.H:
                ShowFind(replace: true); return true;
            case Keys.Control | Keys.G: GoToLine(); return true;
            case Keys.F7: ShowCodeView(); return true;
            case Keys.Shift | Keys.F7: ShowDesignView(); return true;
            case Keys.Control | Keys.W:
                if (_activeView is { } view) CloseView(view);
                return true;
        }

        // Designer shortcuts only while a Design tab is active and
        // the user is not typing in a text/combo/inspector cell.
        var editingText = ActiveControl is TextBoxBase or ComboBox ||
                          _inspector.IsEditing;
        if (!editingText && FocusInDesignSurface() &&
            ActiveDesigner is { } designer)
        {
            switch (keyData)
            {
                case Keys.Delete:
                    designer.DeleteSelection(); return true;
                case Keys.Control | Keys.X:
                    if (designer.CutSelectionToText() is { } cut)
                        Clipboard.SetText(cut);
                    return true;
                case Keys.Control | Keys.C:
                    if (designer.CopySelectionToText() is { } copy)
                        Clipboard.SetText(copy);
                    return true;
                case Keys.Control | Keys.V:
                    designer.PasteFromText(Clipboard.GetText());
                    return true;
                case Keys.Control | Keys.D:
                    designer.DuplicateSelection(); return true;
                case Keys.Control | Keys.A:
                    designer.SelectAll(); return true;
                case Keys.Control | Keys.Z:
                    designer.Undo(); return true;
                case Keys.Control | Keys.Y:
                    designer.Redo(); return true;
                case Keys.Left: Nudge(designer, -1, 0); return true;
                case Keys.Right: Nudge(designer, 1, 0); return true;
                case Keys.Up: Nudge(designer, 0, -1); return true;
                case Keys.Down: Nudge(designer, 0, 1); return true;
            }
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    /// <summary>True when keyboard focus is on the design canvas
    /// (or the document tabs / form itself), so designer shortcuts
    /// do not steal arrows/Delete from the explorer, palette or
    /// inspector grids.</summary>
    private bool FocusInDesignSurface()
    {
        for (var control = ActiveControl; control is not null;
             control = control.Parent)
        {
            if (control is DesignCanvas or TabControl) return true;
            if (control == this) return true;
        }
        return ActiveControl is null;
    }

    private static void Nudge(DesignerSession designer, int dx, int dy)
    {
        var step = designer.SnapEnabled ? designer.GridTwips : 15;
        designer.MoveSelection(dx * step, dy * step);
    }
}
