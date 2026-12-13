using System.Diagnostics;
using VB7.Compiler;

namespace VB7.Designer;

// ---------------------------------------------------------------------
// Designer main window (phase 3B shell; phase 4 extraction): the
// palette, canvas and Object Inspector now live in VB7.Designer.UI
// (shared with the integrated IDE); this form is layout, menus,
// toolbar, file ops and the vb7c output pane. All state lives in
// DesignerSession.
// ---------------------------------------------------------------------

internal sealed class MainForm : Form
{
    private DesignerSession _session;
    private readonly DesignCanvas _canvas;
    private readonly ComponentPalette _palette = new();
    private readonly ObjectInspector _inspector = new();
    private readonly TextBox _output = new();
    private readonly Panel _outputPanel = new();
    private readonly ToolStripStatusLabel _status = new();
    private readonly ToolStripStatusLabel _selectionStatus = new();

    public MainForm(DesignerSession session)
    {
        _session = session;
        _canvas = new DesignCanvas(session);
        _canvas.HandlerRequested += OnHandlerRequested;
        _canvas.PropertiesRequested += _ => _inspector.FocusProperties();
        _palette.AddRequested += item => _session.AddControl(item);
        _inspector.HandlerRequested += OnHandlerRequested;
        _inspector.SetSession(session);

        Text = "VB7 Designer";
        using (var iconStream = new MemoryStream(DefaultIcon.Bytes))
            Icon = new Icon(iconStream);
        Font = Theme.Ui;
        BackColor = Theme.Background;
        Size = new Size(1280, 800);
        MinimumSize = new Size(900, 560);
        KeyPreview = true;
        AutoScaleMode = AutoScaleMode.Dpi;

        Controls.Add(BuildLayout());
        Controls.Add(BuildMenuStrip());
        _session.Changed += RefreshAll;
        FormClosing += OnFormClosing;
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
        statusStrip.Items.Add(_selectionStatus);

        var palette = _palette;
        palette.Dock = DockStyle.Left;
        var paletteSplitter = new Splitter
        {
            Dock = DockStyle.Left, Width = 4, BackColor = Theme.Border,
        };

        var inspector = _inspector;
        inspector.Dock = DockStyle.Right;
        var inspectorSplitter = new Splitter
        {
            Dock = DockStyle.Right, Width = 4, BackColor = Theme.Border,
        };

        _outputPanel.Dock = DockStyle.Bottom;
        _outputPanel.Height = 130;
        _outputPanel.Visible = false;
        _outputPanel.BackColor = Theme.Surface;
        var outputTitle = new Label
        {
            Text = "Output (vb7c)",
            Font = Theme.UiBold,
            ForeColor = Theme.Muted,
            Dock = DockStyle.Top,
            Height = 20,
            Padding = new Padding(8, 3, 0, 0),
        };
        _output.Multiline = true;
        _output.ReadOnly = true;
        _output.ScrollBars = ScrollBars.Vertical;
        _output.Font = Theme.Mono;
        _output.BorderStyle = BorderStyle.None;
        _output.Dock = DockStyle.Fill;
        _outputPanel.Controls.Add(_output);
        _outputPanel.Controls.Add(outputTitle);

        _canvas.Dock = DockStyle.Fill;

        // Dock order: fill first, then edges.
        root.Controls.Add(_canvas);
        root.Controls.Add(_outputPanel);
        root.Controls.Add(inspectorSplitter);
        root.Controls.Add(inspector);
        root.Controls.Add(paletteSplitter);
        root.Controls.Add(palette);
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

        Button("New", (_, _) => NewForm(), "New form (Ctrl+N)");
        Button("Open", (_, _) => OpenForm(), "Open .frm (Ctrl+O)");
        Button("Save", (_, _) => SaveForm(), "Save (Ctrl+S)");
        Separator();
        Button("Undo", (_, _) => _session.Undo(), "Undo (Ctrl+Z)");
        Button("Redo", (_, _) => _session.Redo(), "Redo (Ctrl+Y)");
        Separator();
        Button("Duplicate", (_, _) => _session.DuplicateSelection(),
            "Duplicate selection (Ctrl+D)");
        Button("Delete", (_, _) => _session.DeleteSelection(),
            "Delete selection (Del)");
        Button("Bring to Front", (_, _) =>
        {
            if (_session.PrimarySelection is { } c) _session.BringToFront(c);
        }, "Bring to front");
        Button("Send to Back", (_, _) =>
        {
            if (_session.PrimarySelection is { } c) _session.SendToBack(c);
        }, "Send to back");
        Separator();
        var compile = Button("Compile", async (_, _) => await CompileAsync(run: false),
            "Compile with vb7c (Ctrl+Shift+B)");
        compile.ForeColor = Theme.Accent;
        compile.Font = Theme.UiBold;
        var run = Button("▶ Run", async (_, _) => await CompileAsync(run: true),
            "Compile and run (F5)");
        run.ForeColor = Theme.Accent;
        run.Font = Theme.UiBold;
        Separator();

        var snap = new ToolStripButton("Snap")
        {
            CheckOnClick = true,
            Checked = true,
            ToolTipText = "Snap to grid (120 twips)",
        };
        snap.CheckedChanged += (_, _) =>
        {
            _session.SnapEnabled = snap.Checked;
            _canvas.Rebuild();
        };
        strip.Items.Add(snap);

        strip.Items.Add(new ToolStripLabel("Zoom"));
        var zoom = new ToolStripComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 70,
        };
        zoom.Items.AddRange(new object[]
            { "50%", "75%", "100%", "125%", "150%", "200%" });
        zoom.SelectedIndex = 2;
        zoom.SelectedIndexChanged += (_, _) =>
            _canvas.Zoom = zoom.SelectedIndex switch
            {
                0 => 0.5, 1 => 0.75, 3 => 1.25, 4 => 1.5, 5 => 2.0,
                _ => 1.0,
            };
        strip.Items.Add(zoom);
        return strip;
    }

    private MenuStrip BuildMenuStrip()
    {
        var menu = new MenuStrip
        {
            BackColor = Theme.Surface,
            Font = Theme.Ui,
        };
        ToolStripMenuItem Item(string text, EventHandler onClick)
        {
            var item = new ToolStripMenuItem(text);
            item.Click += onClick;
            return item;
        }
        var file = new ToolStripMenuItem("File");
        file.DropDownItems.AddRange(new ToolStripItem[]
        {
            Item("New", (_, _) => NewForm()),
            Item("Open…", (_, _) => OpenForm()),
            Item("Save", (_, _) => SaveForm()),
            Item("Save As…", (_, _) => SaveFormAs()),
            new ToolStripSeparator(),
            Item("Exit", (_, _) => Close()),
        });
        var edit = new ToolStripMenuItem("Edit");
        edit.DropDownItems.AddRange(new ToolStripItem[]
        {
            Item("Undo", (_, _) => _session.Undo()),
            Item("Redo", (_, _) => _session.Redo()),
            new ToolStripSeparator(),
            Item("Duplicate", (_, _) => _session.DuplicateSelection()),
            Item("Delete", (_, _) => _session.DeleteSelection()),
            Item("Select All", (_, _) => _session.SelectAll()),
            new ToolStripSeparator(),
            Item("Bring to Front", (_, _) =>
            {
                if (_session.PrimarySelection is { } c) _session.BringToFront(c);
            }),
            Item("Send to Back", (_, _) =>
            {
                if (_session.PrimarySelection is { } c) _session.SendToBack(c);
            }),
        });
        var align = new ToolStripMenuItem("Align");
        foreach (var (text, mode) in new[]
        {
            ("Lefts", DesignerSession.Alignment.Left),
            ("Rights", DesignerSession.Alignment.Right),
            ("Tops", DesignerSession.Alignment.Top),
            ("Bottoms", DesignerSession.Alignment.Bottom),
            ("Centers (horizontal)", DesignerSession.Alignment.CenterHorizontal),
            ("Centers (vertical)", DesignerSession.Alignment.CenterVertical),
        })
        {
            var captured = mode;
            align.DropDownItems.Add(Item(text,
                (_, _) => _session.AlignSelection(captured)));
        }
        var build = new ToolStripMenuItem("Build");
        build.DropDownItems.AddRange(new ToolStripItem[]
        {
            Item("Compile", async (_, _) => await CompileAsync(run: false)),
            Item("Compile and Run", async (_, _) => await CompileAsync(run: true)),
            new ToolStripSeparator(),
            Item("View Code", (_, _) => ShowCodeDialog(null)),
        });
        menu.Items.AddRange(new ToolStripItem[] { file, edit, align, build });
        MainMenuStrip = menu;
        return menu;
    }

    private void RefreshAll()
    {
        var file = _session.FilePath is null
            ? _session.Document.Name + ".frm (new)"
            : Path.GetFileName(_session.FilePath);
        Text = $"VB7 Designer — {file}{(_session.IsDirty ? " *" : "")}";
        _status.Text = _session.FilePath ?? "Unsaved form";
        var primary = _session.PrimarySelection;
        _selectionStatus.Text = primary is null ? "" :
            $"{primary.Name} ({primary.ShortType})  " +
            BoundsText(primary) +
            (_session.Selection.Count > 1
                ? $"  ·  {_session.Selection.Count} selected" : "");
        // Palette/inspector/canvas refresh themselves from the
        // session (VB7.Designer.UI controls subscribe to Changed).
    }

    private string BoundsText(FrmControl control)
    {
        var b = _session.GetBounds(control);
        return control.IsForm
            ? $"{b.Width}×{b.Height} twips"
            : $"L{b.Left} T{b.Top} {b.Width}×{b.Height} twips";
    }

    // ---- handler stubs / code viewer -------------------------------------------

    private void OnHandlerRequested(FrmControl control, string eventName)
    {
        var existed = _session.HandlerExists(control, eventName);
        var handler = _session.EnsureHandler(control, eventName);
        _status.Text = existed
            ? $"Handler {handler} already exists."
            : $"Created handler stub {handler}.";
        ShowCodeDialog(handler);
    }

    /// <summary>Minimal code viewer/editor for the code section.
    /// The full code editor is phase 4 (integrated IDE).</summary>
    private void ShowCodeDialog(string? highlightHandler)
    {
        using var dialog = new Form
        {
            Text = $"Code — {_session.Document.Name}",
            Font = Theme.Ui,
            Size = new Size(720, 520),
            StartPosition = FormStartPosition.CenterParent,
            BackColor = Theme.Surface,
        };
        var editor = new RichTextBox
        {
            Dock = DockStyle.Fill,
            Font = Theme.Mono,
            BorderStyle = BorderStyle.None,
            Text = _session.Document.Code.Replace("\n", "\r\n"),
            AcceptsTab = true,
        };
        var buttons = new FlowLayoutPanel
        {
            Dock = DockStyle.Bottom,
            Height = 42,
            FlowDirection = FlowDirection.RightToLeft,
            Padding = new Padding(8),
            BackColor = Theme.Background,
        };
        var apply = new Button { Text = "Apply", Width = 90 };
        var close = new Button { Text = "Close", Width = 90 };
        apply.Click += (_, _) =>
        {
            _session.ReplaceCode(editor.Text.Replace("\r\n", "\n"));
            dialog.Close();
        };
        close.Click += (_, _) => dialog.Close();
        buttons.Controls.Add(apply);
        buttons.Controls.Add(close);
        dialog.Controls.Add(editor);
        dialog.Controls.Add(buttons);
        if (highlightHandler is not null)
        {
            var index = editor.Text.IndexOf(highlightHandler,
                StringComparison.OrdinalIgnoreCase);
            if (index >= 0)
            {
                editor.Select(index, highlightHandler.Length);
                editor.ScrollToCaret();
            }
        }
        dialog.ShowDialog(this);
    }

    // ---- file operations ---------------------------------------------------------

    private bool ConfirmDiscardIfDirty()
    {
        if (!_session.IsDirty) return true;
        var answer = MessageBox.Show(this,
            "The form has unsaved changes. Save them first?",
            "VB7 Designer", MessageBoxButtons.YesNoCancel,
            MessageBoxIcon.Question);
        return answer switch
        {
            DialogResult.Yes => SaveForm(),
            DialogResult.No => true,
            _ => false,
        };
    }

    private void SetSession(DesignerSession session)
    {
        _session.Changed -= RefreshAll;
        _session = session;
        _session.Changed += RefreshAll;
        _canvas.SetSession(session);
        _inspector.SetSession(session);
        RefreshAll();
    }

    private void NewForm()
    {
        if (!ConfirmDiscardIfDirty()) return;
        SetSession(DesignerSession.NewForm());
    }

    private void OpenForm()
    {
        if (!ConfirmDiscardIfDirty()) return;
        using var dialog = new OpenFileDialog
        {
            Filter = "VB6 form (*.frm)|*.frm|All files (*.*)|*.*",
            Title = "Open form",
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        try
        {
            SetSession(DesignerSession.Open(dialog.FileName));
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, ex.Message, "VB7 Designer",
                MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    /// <summary>Top-level exception guard target (Program hooks
    /// Application.ThreadException): log to the Output pane, show
    /// the error, keep running. Never silent.</summary>
    public void ReportUnhandledException(Exception ex)
    {
        _outputPanel.Visible = true;
        _output.AppendText(
            $"> Unhandled exception: {ex.GetType().Name}: {ex.Message}\r\n" +
            ex + "\r\n");
        _output.SelectionStart = _output.TextLength;
        _output.ScrollToCaret();
        MessageBox.Show(this,
            $"{ex.GetType().Name}: {ex.Message}\n\n" +
            "The designer recovered and keeps running. " +
            "Details are in the Output pane.",
            "VB7 Designer", MessageBoxButtons.OK, MessageBoxIcon.Error);
    }

    private bool SaveForm()
    {
        if (_session.FilePath is null) return SaveFormAs();
        _session.Save();
        _status.Text = $"Saved {_session.FilePath}";
        return true;
    }

    private bool SaveFormAs()
    {
        using var dialog = new SaveFileDialog
        {
            Filter = "VB6 form (*.frm)|*.frm|All files (*.*)|*.*",
            FileName = _session.Document.Name + ".frm",
            Title = "Save form",
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return false;
        _session.Save(dialog.FileName);
        _status.Text = $"Saved {_session.FilePath}";
        return true;
    }

    private void OnFormClosing(object? sender, FormClosingEventArgs e)
    {
        if (!ConfirmDiscardIfDirty()) e.Cancel = true;
    }

    // ---- compile / run --------------------------------------------------------------

    private async Task CompileAsync(bool run)
    {
        if (_session.IsDirty || _session.FilePath is null)
        {
            if (!SaveForm()) return;
        }
        var vb7c = DesignerSession.ResolveVb7c();
        if (vb7c is null)
        {
            using var dialog = new OpenFileDialog
            {
                Filter = "vb7c (vb7c.dll;vb7c.exe)|vb7c.dll;vb7c.exe",
                Title = "Locate vb7c",
            };
            if (dialog.ShowDialog(this) != DialogResult.OK) return;
            vb7c = dialog.FileName;
            Environment.SetEnvironmentVariable("VB7C", vb7c);
        }
        var command = _session.BuildCompileCommand(vb7c);
        _outputPanel.Visible = true;
        _output.Text = $"> {command.DisplayText}\r\n";
        _status.Text = "Compiling…";
        try
        {
            var (exitCode, output) = await _session.RunCompileAsync(command);
            _output.AppendText(output.Replace("\n", "\r\n"));
            _output.SelectionStart = _output.TextLength;
            _output.ScrollToCaret();
            if (exitCode != 0)
            {
                _status.Text = $"Compile failed (exit {exitCode}).";
                return;
            }
            _status.Text = $"Compiled {command.ExpectedExePath}";
            if (run && command.ExpectedExePath is not null &&
                File.Exists(command.ExpectedExePath))
            {
                Process.Start(new ProcessStartInfo(command.ExpectedExePath)
                {
                    UseShellExecute = true,
                    WorkingDirectory = command.OutputDirectory,
                });
                _status.Text = $"Running {Path.GetFileName(command.ExpectedExePath)}";
            }
        }
        catch (Exception ex)
        {
            _output.AppendText(ex.Message + "\r\n");
            _status.Text = "Compile error: " + ex.Message;
        }
    }

    // ---- keyboard ----------------------------------------------------------------------

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        var editingText = ActiveControl is TextBoxBase or ComboBox ||
            _inspector.IsEditing;
        switch (keyData)
        {
            case Keys.Control | Keys.N: NewForm(); return true;
            case Keys.Control | Keys.O: OpenForm(); return true;
            case Keys.Control | Keys.S: SaveForm(); return true;
            case Keys.Control | Keys.Shift | Keys.S: SaveFormAs(); return true;
            case Keys.Control | Keys.Z: _session.Undo(); return true;
            case Keys.Control | Keys.Y: _session.Redo(); return true;
            case Keys.F5: _ = CompileAsync(run: true); return true;
            case Keys.Control | Keys.Shift | Keys.B:
                _ = CompileAsync(run: false); return true;
        }
        if (!editingText)
        {
            switch (keyData)
            {
                case Keys.Delete: _session.DeleteSelection(); return true;
                case Keys.Control | Keys.X:
                    if (_session.CutSelectionToText() is { } cut)
                        Clipboard.SetText(cut);
                    return true;
                case Keys.Control | Keys.C:
                    if (_session.CopySelectionToText() is { } copy)
                        Clipboard.SetText(copy);
                    return true;
                case Keys.Control | Keys.V:
                    _session.PasteFromText(Clipboard.GetText());
                    return true;
                case Keys.Control | Keys.D:
                    _session.DuplicateSelection(); return true;
                case Keys.Control | Keys.A: _session.SelectAll(); return true;
                case Keys.Left: Nudge(-1, 0); return true;
                case Keys.Right: Nudge(1, 0); return true;
                case Keys.Up: Nudge(0, -1); return true;
                case Keys.Down: Nudge(0, 1); return true;
            }
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    private void Nudge(int dx, int dy)
    {
        var step = _session.SnapEnabled ? _session.GridTwips : 15;
        _session.MoveSelection(dx * step, dy * step);
    }
}
