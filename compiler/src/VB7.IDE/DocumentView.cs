using VB7.Compiler;
using VB7.Designer;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// One open document in the IDE center area (roadmap phase 4).
//
// Form document: Design tab (DesignCanvas) + Code tab (CodeEditor
// with VB6/Delphi-style Object/Procedure dropdowns), F7 / Shift+F7
// switch. Module/class: Code tab only.
//
// Code sync policy: the editor is the working copy while typing
// (flushing every keystroke into DesignerSession would rebuild the
// canvas and inspector constantly). FlushCode() pushes editor text
// into the ProjectDocument when leaving the Code tab, switching
// documents, saving, building, renaming, or closing. Entering the
// Code tab reloads from the model when they differ (handler stubs,
// renames) — safe because any user edit was flushed on the way out.
// ---------------------------------------------------------------------

internal sealed class DocumentView
{
    private readonly TabControl? _innerTabs;
    private readonly TabPage? _designPage;
    private readonly TabPage _codePage;
    private readonly ComboBox _objectCombo = new();
    private readonly ComboBox _procedureCombo = new();
    private string _objectListKey = "";
    private string _procedureListKey = "";
    private bool _syncingCombos;

    public DocumentView(ProjectDocument document)
    {
        Document = document;
        Editor = new CodeEditor { Dock = DockStyle.Fill };
        Editor.CodeText = document.GetCodeText();
        Editor.TextEdited += () =>
        {
            RefreshTitle();
            RefreshProcedureCombos();
            CodeEdited?.Invoke(this);
        };
        Editor.CaretMoved += () =>
        {
            SyncCombosToCaret();
            CaretMoved?.Invoke(this);
        };
        Editor.OverwriteModeChanged += () =>
            OverwriteModeChanged?.Invoke(this);

        _codePage = new TabPage("Code") { BackColor = Theme.Surface };
        var comboBar = BuildComboBar();
        _codePage.Controls.Add(Editor);
        _codePage.Controls.Add(comboBar);

        Page = new TabPage { BackColor = Theme.Background };
        if (document.Designer is { } designer)
        {
            Canvas = new DesignCanvas(designer) { Dock = DockStyle.Fill };
            Canvas.HandlerRequested += (control, eventName) =>
                HandlerRequested?.Invoke(this, control, eventName);
            Canvas.DiagnosticLog += message =>
                DiagnosticLog?.Invoke(message);
            Canvas.PropertiesRequested += control =>
                PropertiesRequested?.Invoke(this, control);
            _designPage = new TabPage("Design")
            {
                BackColor = Theme.Background,
            };
            _designPage.Controls.Add(Canvas);
            _innerTabs = new TabControl
            {
                Dock = DockStyle.Fill,
                Font = Theme.Ui,
            };
            _innerTabs.TabPages.Add(_designPage);
            _innerTabs.TabPages.Add(_codePage);
            _innerTabs.SelectedIndexChanged += (_, _) =>
            {
                if (!IsDesignActive)
                    ReloadCodeIfNeeded();
                else
                    FlushCode();
                RefreshProcedureCombos();
                ViewChanged?.Invoke(this);
            };
            Page.Controls.Add(_innerTabs);
        }
        else
        {
            Page.Controls.Add(_codePage);
        }
        Page.Tag = this;
        RefreshTitle();
        RefreshProcedureCombos();
    }

    public ProjectDocument Document { get; }
    public TabPage Page { get; }
    public CodeEditor Editor { get; }
    public DesignCanvas? Canvas { get; }

    public bool IsForm => Document.Designer is not null;
    public bool IsDesignActive =>
        _innerTabs is not null && _innerTabs.SelectedTab == _designPage;

    /// <summary>Editor text differs from the model (unflushed edit).</summary>
    public bool HasUnflushedCode =>
        Normalize(Editor.CodeText) != Normalize(Document.GetCodeText());

    public bool IsDirty => Document.IsDirty || HasUnflushedCode;

    public event Action<DocumentView>? CodeEdited;
    public event Action<DocumentView>? CaretMoved;
    public event Action<DocumentView>? OverwriteModeChanged;
    public event Action<DocumentView>? ViewChanged;
    public event Action<DocumentView, FrmControl, string>? HandlerRequested;
    /// <summary>Designer diagnostics (OCX hosting attempts) for
    /// the IDE Output log.</summary>
    public event Action<string>? DiagnosticLog;
    /// <summary>Canvas context-menu "Properties".</summary>
    public event Action<DocumentView, FrmControl>? PropertiesRequested;

    private static string Normalize(string text) =>
        text.Replace("\r\n", "\n").Replace('\r', '\n');

    public void RefreshTitle() =>
        Page.Text = Document.Item.Name + (IsDirty ? " *" : "");

    public void ShowDesign()
    {
        if (_innerTabs is null || _designPage is null) return;
        FlushCode();
        _innerTabs.SelectedTab = _designPage;
    }

    public void ShowCode()
    {
        if (_innerTabs is not null)
            _innerTabs.SelectedTab = _codePage;
        ReloadCodeIfNeeded();
        RefreshProcedureCombos();
    }

    /// <summary>Push editor text into the model when it differs.</summary>
    public void FlushCode()
    {
        if (!HasUnflushedCode) return;
        Document.SetCodeText(Normalize(Editor.CodeText));
        RefreshTitle();
    }

    /// <summary>Pull model code into the editor when it differs
    /// (stub creation, rename). Caret position is preserved where
    /// possible; callers that jump afterwards don't care.</summary>
    public void ReloadCodeIfNeeded()
    {
        if (!HasUnflushedCode) return;
        var line = Editor.CaretLine;
        var column = Editor.CaretColumn;
        Editor.CodeText = Document.GetCodeText();
        Editor.JumpToLine(Math.Min(line, Editor.LineCount), column);
        RefreshTitle();
        RefreshProcedureCombos();
    }

    /// <summary>Ensure a handler stub exists, show the Code tab and
    /// jump to the handler (designer/inspector double-click).</summary>
    public void EnsureHandlerAndJump(FrmControl control, string eventName)
    {
        FlushCode();
        var designer = Document.Designer
            ?? throw new InvalidOperationException("Not a form document.");
        var handler = designer.EnsureHandler(control, eventName);
        ShowCode();
        ReloadCodeIfNeeded();
        var info = ProcedureScanner.Scan(Editor.CodeText)
            .FirstOrDefault(p => p.Name.Equals(handler,
                StringComparison.OrdinalIgnoreCase));
        if (info is null || !Editor.SelectTextOnLine(info.Line, handler))
            Editor.JumpToText(handler);
        Editor.Focus();
    }

    public void JumpToCodeLine(int line, int column = 1)
    {
        ShowCode();
        ReloadCodeIfNeeded();
        Editor.JumpToLine(line, column);
        Editor.Focus();
    }

    // ---- Object / Procedure dropdowns ------------------------------------

    private Panel BuildComboBar()
    {
        var bar = new Panel
        {
            Dock = DockStyle.Top,
            Height = 34,
            BackColor = Theme.Background,
            Padding = new Padding(6, 5, 6, 4),
        };
        _objectCombo.DropDownStyle = ComboBoxStyle.DropDownList;
        _objectCombo.Font = Theme.Ui;
        _objectCombo.Dock = DockStyle.Left;
        _objectCombo.Width = 220;
        _objectCombo.SelectedIndexChanged += (_, _) =>
        {
            if (_syncingCombos) return;
            _procedureListKey = "";
            RefreshProcedureCombos();
        };
        _procedureCombo.DropDownStyle = ComboBoxStyle.DropDownList;
        _procedureCombo.Font = Theme.Ui;
        _procedureCombo.Dock = DockStyle.Fill;
        _procedureCombo.SelectedIndexChanged += (_, _) =>
        {
            if (_syncingCombos) return;
            if (_procedureCombo.SelectedItem is ProcedureChoice choice)
                OnProcedureChosen(choice);
        };
        var spacer = new Panel { Dock = DockStyle.Left, Width = 8 };
        bar.Controls.Add(_procedureCombo);
        bar.Controls.Add(spacer);
        bar.Controls.Add(_objectCombo);
        return bar;
    }

    private sealed record ObjectChoice(string Display, FrmControl? Control)
    {
        public bool IsGeneral => Control is null;
        public override string ToString() => Display;
    }

    private sealed record ProcedureChoice(
        string Display, ProcedureInfo? Info,
        FrmControl? Control, string? EventName)
    {
        public override string ToString() => Display;
    }

    private List<ObjectChoice> BuildObjectChoices()
    {
        var choices = new List<ObjectChoice> { new("(General)", null) };
        if (Document.Designer is { } designer)
        {
            // Form events use the Form_ prefix; list the form itself
            // as "Form" (VB6 editor behavior), then every control.
            choices.Add(new ObjectChoice("Form", designer.Document.Root));
            foreach (var control in designer.Document.AllControls())
                choices.Add(new ObjectChoice(control.Name, control));
        }
        return choices;
    }

    /// <summary>Rebuild the dropdowns when their contents changed
    /// (controls added/renamed, procedures added). Selection is
    /// preserved by display text.</summary>
    public void RefreshProcedureCombos()
    {
        var objects = BuildObjectChoices();
        var objectKey = string.Join("|", objects.Select(o => o.Display));
        _syncingCombos = true;
        try
        {
            if (objectKey != _objectListKey)
            {
                var selected = (_objectCombo.SelectedItem as ObjectChoice)
                    ?.Display;
                _objectListKey = objectKey;
                _objectCombo.Items.Clear();
                foreach (var choice in objects)
                    _objectCombo.Items.Add(choice);
                _objectCombo.SelectedIndex = Math.Max(0,
                    objects.FindIndex(o => o.Display == selected));
            }
        }
        finally
        {
            _syncingCombos = false;
        }

        var currentObject = _objectCombo.SelectedItem as ObjectChoice
            ?? objects[0];
        var procedures = BuildProcedureChoices(currentObject);
        var procedureKey = currentObject.Display + "||" +
            string.Join("|", procedures.Select(p => p.Display));
        if (procedureKey == _procedureListKey) return;
        _procedureListKey = procedureKey;
        _syncingCombos = true;
        try
        {
            var selected = (_procedureCombo.SelectedItem as ProcedureChoice)
                ?.Display;
            _procedureCombo.Items.Clear();
            foreach (var choice in procedures)
                _procedureCombo.Items.Add(choice);
            var index = procedures.FindIndex(p => p.Display == selected);
            _procedureCombo.SelectedIndex =
                index >= 0 ? index : procedures.Count > 0 ? 0 : -1;
        }
        finally
        {
            _syncingCombos = false;
        }
    }

    private List<ProcedureChoice> BuildProcedureChoices(ObjectChoice obj)
    {
        var code = Editor.CodeText;
        var scanned = ProcedureScanner.Scan(code);
        var choices = new List<ProcedureChoice>();
        if (obj.IsGeneral)
        {
            // Plain procedures: no object, or an object that is not
            // a control/form of this document (e.g. Class_Initialize
            // in a class module stays visible here).
            var objectNames = new HashSet<string>(
                BuildObjectChoices().Select(o => o.Display),
                StringComparer.OrdinalIgnoreCase);
            foreach (var info in scanned.Where(p =>
                         p.ObjectName is null ||
                         !objectNames.Contains(p.ObjectName)))
                choices.Add(new ProcedureChoice(
                    info.Name, info, null, null));
            if (choices.Count == 0)
                choices.Add(new ProcedureChoice(
                    "(Declarations)", null, null, null));
            return choices;
        }

        var control = obj.Control!;
        foreach (var descriptor in
                 Document.Designer!.EventDescriptorsFor(control))
        {
            var handler = DesignerSession.HandlerName(
                control, descriptor.Name);
            var info = scanned.FirstOrDefault(p => p.Name.Equals(
                handler, StringComparison.OrdinalIgnoreCase));
            choices.Add(new ProcedureChoice(
                descriptor.Name + (info is not null ? "  ●" : ""),
                info, control, descriptor.Name));
        }
        return choices;
    }

    private void OnProcedureChosen(ProcedureChoice choice)
    {
        if (choice.Info is { } info)
        {
            Editor.JumpToLine(info.Line);
            Editor.Focus();
        }
        else if (choice.Control is { } control &&
                 choice.EventName is { } eventName)
        {
            // VB6/Delphi behavior: picking an event with no handler
            // creates the stub and jumps into it.
            EnsureHandlerAndJump(control, eventName);
        }
    }

    /// <summary>Follow the caret: select the object/procedure the
    /// caret is inside (declarations area -> (General)).</summary>
    private void SyncCombosToCaret()
    {
        if (IsDesignActive) return;
        var caretLine = Editor.CaretLine;
        var scanned = ProcedureScanner.Scan(Editor.CodeText);
        var current = scanned
            .Where(p => p.Line <= caretLine)
            .OrderByDescending(p => p.Line)
            .FirstOrDefault();
        _syncingCombos = true;
        try
        {
            if (current?.ObjectName is { } objectName)
            {
                var index = _objectCombo.Items.Cast<ObjectChoice>()
                    .ToList().FindIndex(o => o.Display.Equals(
                        objectName, StringComparison.OrdinalIgnoreCase));
                if (index >= 0 && _objectCombo.SelectedIndex != index)
                {
                    _objectCombo.SelectedIndex = index;
                    _procedureListKey = "";
                }
            }
            else if (_objectCombo.SelectedIndex != 0)
            {
                _objectCombo.SelectedIndex = 0;
                _procedureListKey = "";
            }
        }
        finally
        {
            _syncingCombos = false;
        }
        RefreshProcedureCombos();
        if (current is null) return;
        _syncingCombos = true;
        try
        {
            var items = _procedureCombo.Items.Cast<ProcedureChoice>()
                .ToList();
            var index = items.FindIndex(p =>
                p.Info?.Name.Equals(current.Name,
                    StringComparison.OrdinalIgnoreCase) == true);
            if (index >= 0) _procedureCombo.SelectedIndex = index;
        }
        finally
        {
            _syncingCombos = false;
        }
    }
}
