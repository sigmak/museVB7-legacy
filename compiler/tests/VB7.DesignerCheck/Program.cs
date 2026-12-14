using VB7.Compiler;
using VB7.Compiler.ActiveX;
using VB7.Designer;

// Roadmap phase 3B acceptance check (headless designer core; the
// WinForms shell cannot run on Linux, so this verifies everything
// below the glass):
//  1. Open every sample .frm in a DesignerSession -> save ->
//     designer section byte-identical, code verbatim, not dirty.
//  2. Edit operations via the core API (palette add with unique
//     naming, move/resize with snap, multi-select, align, z-order,
//     rename with code update, typed property editing in VB6 value
//     formats, delete, duplicate, undo/redo, dirty tracking).
//  3. Edited forms recompile with vb7c's WinForms mode.
//  4. Handler-stub creation (incl. control arrays) compiles;
//     existing handlers are detected and not duplicated.
//  5. Compile-command construction (vb7c .dll/.exe, .vbp discovery).
// Exit code = number of failures.

var examplesDir = args.Length > 0
    ? Path.GetFullPath(args[0])
    : FindExamplesDir();

static string FindExamplesDir()
{
    // Fresh-clone layout: samples are examples/ at the repo root,
    // one level above compiler/. Local workspace layout keeps them
    // under fork/examples/. Accept both (01-Calculator guards
    // against matching compiler/samples, which is something else).
    var dir = new DirectoryInfo(AppContext.BaseDirectory);
    while (dir is not null)
    {
        foreach (var rel in new[] { "examples", Path.Combine("fork", "examples") })
        {
            var candidate = Path.Combine(dir.FullName, rel);
            if (Directory.Exists(Path.Combine(candidate, "01-Calculator")))
                return candidate;
        }
        dir = dir.Parent;
    }
    throw new DirectoryNotFoundException(
        "examples (with 01-Calculator) not found above " +
        AppContext.BaseDirectory);
}

var failures = 0;
var checks = 0;

void Check(string name, Action body)
{
    checks++;
    try
    {
        body();
        Console.WriteLine($"PASS {name}");
    }
    catch (Exception ex)
    {
        failures++;
        Console.WriteLine($"FAIL {name}: {ex.GetType().Name}: {ex.Message.Split('\n')[0]}");
    }
}

static void Assert(bool condition, string what)
{
    if (!condition) throw new InvalidOperationException("assert failed: " + what);
}

static void AssertThrows<T>(Action body, string what) where T : Exception
{
    try { body(); }
    catch (T) { return; }
    throw new InvalidOperationException("expected " + typeof(T).Name + ": " + what);
}

void AssertCompilesWinForms(string frmSource, string formName, string what,
    params ModuleInput[] extraModules)
{
    var inputs = new List<ModuleInput>
        { new(frmSource, formName, ModuleKind.Form) };
    inputs.AddRange(extraModules);
    var result = VbCompiler.CompileProject(inputs,
        "DesignerCheck",
        new CompileOptions(WinForms: true, StartupForm: formName));
    Assert(result.Dll.Length > 0, what + " (dll produced)");
}

// The calculator form calls FormatResult from its .bas module.
ModuleInput CalcModule() => new(
    File.ReadAllText(Path.Combine(examplesDir, "01-Calculator", "Calc.bas")),
    "Calc", ModuleKind.Standard);

// ---- 1. sample round-trip through the designer session ----------------
var frmFiles = Directory.GetFiles(examplesDir, "*.frm",
    SearchOption.AllDirectories).OrderBy(f => f).ToList();
foreach (var frmFile in frmFiles)
{
    var label = Path.GetRelativePath(examplesDir, frmFile);
    Check($"designer-roundtrip {label}", () =>
    {
        var session = DesignerSession.Open(frmFile);
        Assert(!session.IsDirty, "freshly opened form is not dirty");
        var saved = session.SaveToString();
        var original = File.ReadAllText(frmFile).Replace("\r\n", "\n");
        // Designer section byte-identical (samples are VB6-layout);
        // code section verbatim. Whole-file equality is the strong form.
        Assert(saved == original,
            "save reproduces the file byte-for-byte");
        var reparsed = FrmParser.Parse(saved);
        Assert(reparsed.Code == session.Document.Code, "code verbatim");
    });
}

// ---- 2. edit operations -------------------------------------------------
Check("palette add: unique VB6 naming + defaults + container parenting", () =>
{
    var session = DesignerSession.NewForm();
    var button = ControlCatalog.FindPaletteItem("CommandButton")!;
    var first = session.AddControl(button);
    var second = session.AddControl(button);
    Assert(first.Name == "Command1" && second.Name == "Command2",
        $"Command1/Command2 (got {first.Name}/{second.Name})");
    Assert(first.GetString("Caption") == "Command1", "caption defaults to name");
    Assert(first.GetInt("Width") == button.DefaultWidth, "default width");
    Assert(session.PrimarySelection == second, "new control selected");
    Assert(session.IsDirty, "dirty after add");

    var frame = session.AddControl(
        ControlCatalog.FindPaletteItem("VB.Frame")!);
    var inside = session.AddControl(
        ControlCatalog.FindPaletteItem("Label")!); // frame is selected
    Assert(inside.Parent == frame, "adds into selected container");
    Assert(inside.Name == "Label1", "label naming");

    var menu = session.AddControl(ControlCatalog.FindPaletteItem("Menu")!);
    Assert(menu.Parent == session.Document.Root && menu.Name == "mnu1",
        "menu at form level");
    var subMenu = session.AddControl(ControlCatalog.FindPaletteItem("Menu")!);
    Assert(subMenu.Parent == menu, "submenu nests under selected menu");

    var grid = session.AddControl(ControlCatalog.FindPaletteItem("DataGrid")!);
    Assert(grid.TypeName == "MSDataGridLib.DataGrid", "datagrid type name");
    AssertCompilesWinForms(session.SaveToString(), "Form1",
        "palette-built form compiles");
});

Check("move/resize with grid snap, multi-select, align", () =>
{
    var session = DesignerSession.NewForm();
    var a = session.AddControl(ControlCatalog.FindPaletteItem("CommandButton")!,
        left: 240, top: 240);
    var b = session.AddControl(ControlCatalog.FindPaletteItem("TextBox")!,
        left: 240, top: 960);
    session.Select(a);
    session.Select(b, additive: true);
    Assert(session.Selection.Count == 2, "multi-select");
    session.MoveSelection(130, 55); // snaps primary (b) to grid
    var boundsB = session.GetBounds(b);
    Assert(boundsB.Left % 120 == 0 && boundsB.Top % 120 == 0,
        $"snapped to 120-twips grid (got {boundsB.Left},{boundsB.Top})");
    var boundsA = session.GetBounds(a);
    Assert(boundsB.Top - boundsA.Top == 720,
        "relative layout kept in multi-move");

    session.SetBounds(a, 100, 100, 1000, 300);
    var resized = session.GetBounds(a);
    Assert(resized.Left == 120 && resized.Width == 960,
        $"resize snaps (got {resized})");
    session.SetBounds(a, 120, 120, 10, 10);
    Assert(session.GetBounds(a).Width == 120, "minimum size is one grid step");

    session.Select(a);
    session.Select(b, additive: true); // b is anchor
    session.AlignSelection(DesignerSession.Alignment.Left);
    Assert(session.GetBounds(a).Left == session.GetBounds(b).Left,
        "align lefts to primary");

    session.SnapEnabled = false;
    session.Select(a);
    session.MoveSelection(37, 0);
    Assert(session.GetBounds(a).Left % 120 != 0, "snap off moves freely");
});

Check("z-order, delete, duplicate, undo/redo, dirty tracking", () =>
{
    var session = DesignerSession.NewForm();
    var item = ControlCatalog.FindPaletteItem("Label")!;
    var first = session.AddControl(item);
    var second = session.AddControl(item);
    // .frm order is back-to-front: last child is frontmost.
    Assert(session.Document.Root.Children[^1] == second,
        "new control is frontmost");
    session.SendToBack(second);
    Assert(session.Document.Root.Children[0] == second, "send to back");
    session.BringToFront(second);
    Assert(session.Document.Root.Children[^1] == second, "bring to front");

    session.Select(first);
    var copy = session.DuplicateSelection()!;
    Assert(copy.Name == "Label3", $"duplicate gets fresh name (got {copy.Name})");
    Assert(session.GetBounds(copy).Left ==
           session.GetBounds(first).Left + session.GridTwips,
        "duplicate offset by one grid step");

    Assert(session.Delete(copy), "delete duplicate");
    Assert(session.Document.FindControl("Label3") is null, "gone");
    Assert(!session.Delete(session.Document.Root), "root cannot be deleted");

    var dirtyBefore = session.SaveToString();
    session.Undo(); // un-delete
    Assert(session.Document.FindControl("Label3") is not null, "undo restores");
    session.Redo();
    Assert(session.SaveToString() == dirtyBefore, "redo reapplies");

    var temp = Path.Combine(Path.GetTempPath(),
        "vb7-designer-" + Guid.NewGuid().ToString("N") + ".frm");
    try
    {
        session.Save(temp);
        Assert(!session.IsDirty, "clean after save");
        session.AddControl(item);
        Assert(session.IsDirty, "dirty after edit");
        session.Undo();
        Assert(!session.IsDirty, "undo back to saved state is clean");
    }
    finally { File.Delete(temp); }
});

Check("typed property editing in VB6 value formats", () =>
{
    var session = DesignerSession.NewForm();
    var button = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!);
    session.SetPropertyFromText(button, "Caption", "Say \"hi\"");
    Assert(button.GetString("Caption") == "Say \"hi\"", "string with quotes");
    session.SetPropertyFromText(button, "Enabled", "False");
    Assert(button.GetBool("Enabled") == false, "boolean False");
    Assert(button.GetProperty("Enabled")!.Comment == "False",
        "VB6 'False comment written");
    session.SetPropertyFromText(button, "BackColor", "#FF0000");
    Assert(button.GetInt("BackColor") == 0x0000FF, "#RRGGBB -> OLE BGR");
    Assert(button.GetProperty("BackColor")!.Value is FrmValue.Number
        { SourceText: "&H000000FF&" }, "color serialized as &H…&");
    session.SetPropertyFromText(button, "ForeColor", "vbBlue");
    Assert(button.GetInt("ForeColor") == 0xFF0000, "named color vbBlue");
    session.SetPropertyFromText(button, "ForeColor", "&H8000000F&");
    Assert(button.GetInt("ForeColor") == unchecked((int)0x8000000F),
        "system color");
    session.SetPropertyFromText(button, "TabIndex", "3");
    Assert(button.GetInt("TabIndex") == 3, "integer");
    session.SetPropertyFromText(button, "TabIndex", "");
    Assert(!button.HasProperty("TabIndex"), "empty text resets property");

    var check = session.AddControl(ControlCatalog.FindPaletteItem("CheckBox")!);
    session.SetPropertyFromText(check, "Value", "2 - Grayed");
    Assert(check.GetInt("Value") == 2, "enum by choice text");
    session.SetPropertyFromText(check, "Value", "Checked");
    Assert(check.GetInt("Value") == 1, "enum by choice name");

    AssertThrows<FormatException>(
        () => session.SetPropertyFromText(button, "Enabled", "maybe"),
        "bad boolean rejected");
    AssertThrows<FormatException>(
        () => session.SetPropertyFromText(button, "Left", "abc"),
        "bad integer rejected");
    AssertThrows<FormatException>(
        () => session.SetPropertyFromText(button, "BackColor", "octarine"),
        "bad color rejected");

    // Inspector rows: catalog + values, unknown file props preserved.
    var rows = session.GetPropertyRows(button);
    Assert(rows.Any(r => r.Descriptor.Name == "Caption" &&
                         r.Text == "Say \"hi\"" && r.IsSet),
        "caption row with value");
    Assert(rows.Any(r => r.Descriptor.Name == "Enabled" &&
                         r.Text == "False"), "boolean row formatted");
    Assert(rows.Any(r => r.Descriptor.Name == "BackColor" &&
                         r.Text == "&H000000FF&"), "color row formatted");
    AssertCompilesWinForms(session.SaveToString(), "Form1",
        "property-edited form compiles");
});

Check("rename updates code references and handlers", () =>
{
    var calc = Path.Combine(examplesDir, "01-Calculator", "Form1.frm");
    var session = DesignerSession.Open(calc);
    var add = session.Document.FindControl("cmdAdd")!;
    session.Rename(add, "cmdPlus");
    Assert(session.Document.Code.Contains("Private Sub cmdPlus_Click()"),
        "handler renamed");
    Assert(!session.Document.Code.Contains("cmdAdd"), "no stale references");
    AssertThrows<ArgumentException>(
        () => session.Rename(add, "cmdSub"), "duplicate name rejected");
    AssertThrows<ArgumentException>(
        () => session.Rename(add, "9bad"), "invalid identifier rejected");
    AssertCompilesWinForms(session.SaveToString(), "Form1",
        "renamed form compiles", CalcModule());

    session.Rename(session.Document.Root, "frmCalc");
    Assert(session.Document.Code.Contains("Attribute VB_Name = \"frmCalc\""),
        "VB_Name follows form rename");
    Assert(session.Document.Code.Contains("Private Sub Form_Load()"),
        "Form_ handler prefix kept");
});

// ---- 3. edit a sample end-to-end, recompile ------------------------------
Check("sample edit session -> save -> WinForms compile", () =>
{
    var calc = Path.Combine(examplesDir, "01-Calculator", "Form1.frm");
    var session = DesignerSession.Open(calc);
    var originalCode = session.Document.Code;

    var label = session.AddControl(ControlCatalog.FindPaletteItem("Label")!,
        left: 120, top: 1560);
    session.SetPropertyFromText(label, "Name", "lblHint");
    session.SetPropertyFromText(label, "Caption", "Pick an operation");
    var display = session.Document.FindControl("txtDisplay")!;
    session.Select(display);
    session.MoveSelection(120, 0);
    var clear = session.Document.FindControl("cmdClear")!;
    session.SetBounds(clear, 120, 1080, 840, 375);
    session.SetPropertyFromText(session.Document.Root, "Caption", "Calculator!");
    var equals = session.Document.FindControl("cmdEquals")!;
    session.Delete(equals);
    session.EnsureHandler(label, "Click");

    var saved = session.SaveToString();
    var reparsed = FrmParser.Parse(saved);
    Assert(reparsed.FindControl("lblHint")!.GetString("Caption") ==
           "Pick an operation", "added control survives save");
    Assert(reparsed.FindControl("cmdEquals") is null, "deleted stays deleted");
    Assert(reparsed.Code.Contains("Private Sub lblHint_Click()"),
        "handler stub in code");
    Assert(reparsed.Code.Contains("Private Sub cmdAdd_Click()"),
        "original handlers preserved");
    Assert(reparsed.Code.Length > originalCode.Length,
        "code section only grew by the stub");
    AssertCompilesWinForms(saved, "Form1", "edited sample compiles",
        CalcModule());
});

// ---- 4. handler stubs ------------------------------------------------------
Check("handler stubs: create, detect, control array, form events", () =>
{
    var session = DesignerSession.NewForm();
    var button = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!);
    var rows = session.GetEventRows(button);
    Assert(rows.First(r => r.Descriptor.IsDefault).Descriptor.Name == "Click",
        "button default event is Click");
    Assert(!session.HandlerExists(button, "Click"), "no handler yet");
    var handler = session.EnsureHandler(button, "Click");
    Assert(handler == "Command1_Click", "handler name");
    Assert(session.HandlerExists(button, "Click"), "handler detected");
    var codeAfterFirst = session.Document.Code;
    session.EnsureHandler(button, "Click");
    Assert(session.Document.Code == codeAfterFirst, "no duplicate stub");

    var text = session.AddControl(ControlCatalog.FindPaletteItem("TextBox")!);
    session.EnsureHandler(text, "KeyPress");
    Assert(session.Document.Code.Contains(
        "Private Sub Text1_KeyPress(KeyAscii As Integer)"),
        "KeyPress signature");
    session.EnsureHandler(session.Document.Root, "Load");
    Assert(session.Document.Code.Contains("Private Sub Form_Load()"),
        "form Load stub uses Form_ prefix");
    session.EnsureHandler(session.Document.Root, "Unload");
    Assert(session.Document.Code.Contains(
        "Private Sub Form_Unload(Cancel As Integer)"), "Unload signature");
    AssertCompilesWinForms(session.SaveToString(), "Form1",
        "stubbed form compiles");

    // Control array element gets the Index parameter.
    var arraySession = DesignerSession.FromSource("""
        VERSION 5.00
        Begin VB.Form Form1
           Caption         =   "Array"
           ClientHeight    =   3000
           ClientWidth     =   4000
           Begin VB.CommandButton cmdDigit
              Caption         =   "0"
              Height          =   375
              Index           =   0
              Left            =   120
              Top             =   120
              Width           =   495
           End
        End
        Attribute VB_Name = "Form1"
        Option Explicit
        """);
    var element = arraySession.Document.FindControl("cmdDigit")!;
    arraySession.EnsureHandler(element, "Click");
    Assert(arraySession.Document.Code.Contains(
        "Private Sub cmdDigit_Click(Index As Integer)"),
        "control-array Index parameter");
    AssertCompilesWinForms(arraySession.SaveToString(), "Form1",
        "array handler compiles");
});

// ---- 5. compile command construction ---------------------------------------
Check("compile command: .vbp discovery, vb7c dll/exe forms", () =>
{
    var calc = Path.Combine(examplesDir, "01-Calculator", "Form1.frm");
    var session = DesignerSession.Open(calc);
    var input = session.FindCompileInput();
    Assert(input is not null && input.EndsWith("Calculator.vbp"),
        $"finds sibling .vbp (got {input})");

    var dllCommand = session.BuildCompileCommand(
        @"C:\vb7\vb7c.dll", outputDirectory: @"C:\out");
    Assert(dllCommand.FileName == "dotnet", "dll runs via dotnet");
    Assert(dllCommand.Arguments[0] == @"C:\vb7\vb7c.dll", "vb7c path first");
    Assert(dllCommand.Arguments[1] == input, "project input");
    Assert(dllCommand.ExpectedExePath is not null &&
           dllCommand.ExpectedExePath.EndsWith("Calculator.exe"),
        $"expected exe from .vbp Name (got {dllCommand.ExpectedExePath})");

    var exeCommand = session.BuildCompileCommand(@"C:\vb7\vb7c.exe");
    Assert(exeCommand.FileName == @"C:\vb7\vb7c.exe", "exe runs directly");
    Assert(exeCommand.Arguments.Count == 2, "input + output dir");
    Assert(exeCommand.OutputDirectory.EndsWith("bin"),
        "default output is bin/ next to the project");

    var lone = DesignerSession.NewForm();
    Assert(lone.FindCompileInput() is null, "unsaved form has no input");
    AssertThrows<InvalidOperationException>(
        () => lone.BuildCompileCommand("vb7c.dll"),
        "compile before save is an error, not a guess");
});

Check("catalog covers the palette scope, events are codegen-mapped", () =>
{
    var standard = ControlCatalog.Palette
        .Where(p => p.Group == ControlCatalog.StandardGroup)
        .Select(p => p.DisplayName).ToList();
    foreach (var name in new[]
    {
        "Label", "TextBox", "CommandButton", "CheckBox", "OptionButton",
        "ComboBox", "ListBox", "Frame", "PictureBox", "Timer",
        "HScrollBar", "VScrollBar",
    })
        Assert(standard.Contains(name), $"Standard palette has {name}");
    var additional = ControlCatalog.Palette
        .Where(p => p.Group == ControlCatalog.AdditionalGroup)
        .Select(p => p.DisplayName).ToList();
    foreach (var name in new[] { "Menu", "DataGrid", "Shape", "Line", "Image" })
        Assert(additional.Contains(name), $"Additional palette has {name}");
    foreach (var item in ControlCatalog.Palette)
    {
        Assert(ControlCatalog.PropertiesFor(item.ShortType).Count > 0,
            $"{item.DisplayName} has inspector properties");
        Assert(ControlCatalog.EventsFor(item.ShortType)
                   .Any(e => e.IsDefault),
            $"{item.DisplayName} has a default event");
    }
});

// ---- 6. canvas geometry / drag math (2026-12-13 Windows test) -----------
// "Clicking a control moves it to a strange place": selecting must
// be a zero delta, and a drag must move by the exact mouse delta
// at every zoom/DPI, including inside a nested container.
Check("canvas geometry: select is zero-delta, drag is exact", () =>
{
    foreach (var zoom in new[] { 0.5, 1.0, 2.0 })
    foreach (var dpi in new[] { 1.0, 1.25, 1.5, 2.0 })
    {
        var (dx, dy) = CanvasGeometry.DragDeltaTwips(
            300, 200, 300, 200, zoom, dpi);
        Assert(dx == 0 && dy == 0,
            $"zero mouse move = zero twips (zoom {zoom}, dpi {dpi})");

        // 10 px right at zoom 1/dpi 1 = 150 twips; scaling the
        // rendering by zoom*dpi scales the pixel distance for the
        // same twip distance, so the inverse must cancel out.
        var pxFor150Twips = CanvasGeometry.TwipsToPx(150, zoom, dpi);
        var (back, _) = CanvasGeometry.DragDeltaTwips(
            0, 0, pxFor150Twips, 0, zoom, dpi);
        Assert(Math.Abs(back - 150) <= 15,
            $"round-trip 150 twips (zoom {zoom}, dpi {dpi}, got {back})");
    }
    Assert(CanvasGeometry.TwipsToPx(1500, 1.0) == 100, "1500 twips = 100px");
    Assert(CanvasGeometry.TwipsToPx(1500, 0.5) == 50, "50% zoom halves px");
    Assert(CanvasGeometry.TwipsToPx(1500, 2.0) == 200, "200% zoom doubles px");
    Assert(CanvasGeometry.PxToTwips(100, 1.0) == 1500, "100px = 1500 twips");

    var start = new TwipRect(1234, 567, 1215, 375);
    Assert(CanvasGeometry.MovedBounds(start, 0, 0) == start,
        "moved by zero delta keeps exact bounds (off-grid included)");
    Assert(CanvasGeometry.MovedBounds(start, 150, -75) ==
           new TwipRect(1384, 492, 1215, 375), "exact drag delta applied");

    // Resize handles: west/north move the origin, east/south don't.
    Assert(CanvasGeometry.ResizedBounds(start, "se", 120, 60) ==
           new TwipRect(1234, 567, 1335, 435), "se resize");
    Assert(CanvasGeometry.ResizedBounds(start, "nw", 120, 60) ==
           new TwipRect(1354, 627, 1095, 315), "nw resize");
    Assert(CanvasGeometry.ResizedBounds(start, "e", 0, 999).Height == 375,
        "e handle ignores vertical delta");

    // Palette drop centered on cursor, nested container origin
    // subtracted (frame at client px 100,80; cursor 160,110;
    // default 1215x375 twips at zoom 1).
    var (left, top) = CanvasGeometry.DropPositionTwips(
        160, 110, 100, 80, 1215, 375, zoom: 1.0);
    Assert(left == 60 * 15 - 1215 / 2 && top == 30 * 15 - 375 / 2,
        $"nested drop position (got {left},{top})");
    var (formLeft, formTop) = CanvasGeometry.DropPositionTwips(
        160, 110, 0, 0, 1215, 375, zoom: 2.0);
    Assert(formLeft == 80 * 15 - 1215 / 2 &&
           formTop == 55 * 15 - 375 / 2,
        $"form drop at 200% zoom (got {formLeft},{formTop})");
});

Check("simulated select+drag through session moves exactly", () =>
{
    // Mirror DesignCanvas: mouse-down selects (no move), mouse
    // moves apply DragDeltaTwips from the drag-start bounds.
    var session = DesignerSession.NewForm();
    session.SnapEnabled = false;
    var frame = session.AddControl(
        ControlCatalog.FindPaletteItem("VB.Frame")!, left: 240, top: 240);
    var button = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!,
        parent: frame, left: 123, top: 234);
    session.Select(session.Document.Root);
    var before = session.GetBounds(button);

    session.BeginTransaction();
    session.Select(button); // the click that used to jump
    var (zeroX, zeroY) = CanvasGeometry.DragDeltaTwips(
        400, 300, 400, 300, zoom: 1.5);
    Assert(session.GetBounds(button) == before && zeroX == 0 && zeroY == 0,
        "selecting a nested control does not move it");

    var (dx, dy) = CanvasGeometry.DragDeltaTwips(
        400, 300, 430, 285, zoom: 1.5); // +30px, -15px at 150%
    var target = CanvasGeometry.MovedBounds(before, dx, dy);
    var current = session.GetBounds(button);
    session.MoveSelection(target.Left - current.Left,
        target.Top - current.Top);
    session.EndTransaction();
    Assert(session.GetBounds(button) ==
           new TwipRect(before.Left + 300, before.Top - 150,
               before.Width, before.Height),
        $"drag moved by exact delta (got {session.GetBounds(button)})");
    Assert(button.Parent == frame, "still nested in the frame");
});

Check("inspector binding: rows, edit applies + dirty, events", () =>
{
    // What ObjectInspector does: rows from the primary selection,
    // edits via SetPropertyFromText, event rows + stub on
    // double-click. (The grid itself is WinForms; this is the
    // logic under it.)
    var session = DesignerSession.NewForm();
    var button = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!);
    session.Select(button);
    Assert(session.PrimarySelection == button, "selection bound");
    var rows = session.GetPropertyRows(session.PrimarySelection!);
    Assert(rows.Any(r => r.Descriptor.Name == "Caption"),
        "caption row present for selected control");
    var cleanText = session.SaveToString();
    session.SetPropertyFromText(button, "Caption", "Run");
    Assert(button.GetString("Caption") == "Run", "edit applied to model");
    Assert(session.IsDirty && session.SaveToString() != cleanText,
        "edit marks dirty");
    var changed = 0;
    session.Changed += () => changed++;
    session.SetPropertyFromText(button, "Enabled", "False");
    Assert(changed > 0, "edit raises Changed (canvas/inspector refresh)");

    var events = session.GetEventRows(button);
    var click = events.First(e => e.Descriptor.Name == "Click");
    Assert(!click.Exists && click.HandlerName == "Command1_Click",
        "event row before stub");
    session.EnsureHandler(button, "Click"); // inspector double-click
    Assert(session.GetEventRows(button)
               .First(e => e.Descriptor.Name == "Click").Exists,
        "event row shows handler after double-click");
});


// ---- 7. .NET toolbox controls (2026-12-13 expansion) ---------------------
Check("catalog: .NET + Dialogs palette groups", () =>
{
    var net = ControlCatalog.Palette
        .Where(p => p.Group == ControlCatalog.NetGroup)
        .Select(p => p.DisplayName).ToList();
    foreach (var name in new[]
    {
        "TreeView", "ListView", "TabControl", "TabPage",
        "DateTimePicker", "NumericUpDown", "RichTextBox",
        "ProgressBar", "TrackBar", "MonthCalendar", "SplitContainer",
        "ToolStrip", "ToolStripButton", "StatusStrip", "StatusLabel",
        "NotifyIcon",
    })
        Assert(net.Contains(name), $".NET palette has {name}");
    var dialogs = ControlCatalog.Palette
        .Where(p => p.Group == ControlCatalog.DialogsGroup)
        .Select(p => p.DisplayName).ToList();
    foreach (var name in new[]
    {
        "OpenFileDialog", "SaveFileDialog", "FolderBrowserDialog",
        "ColorDialog", "FontDialog",
    })
        Assert(dialogs.Contains(name), $"Dialogs palette has {name}");
    Assert(ControlCatalog.Palette.All(p =>
        p.Group == ControlCatalog.NetGroup ||
        p.Group == ControlCatalog.DialogsGroup
            ? p.TypeName.StartsWith("VB7.")
            : !p.TypeName.StartsWith("VB7.")),
        ".NET controls use VB7.* designer types, VB6 controls do not");
});

Check(".NET controls: palette add, round-trip, WinForms compile", () =>
{
    var session = DesignerSession.NewForm();
    FrmControl Add(string name) =>
        session.AddControl(ControlCatalog.FindPaletteItem(name)!);

    var tree = Add("TreeView");
    session.SetPropertyFromText(tree, "CheckBoxes", "True");
    var list = Add("ListView");
    session.SetPropertyFromText(list, "View", "1 - Details");
    session.SetPropertyFromText(list, "GridLines", "True");
    var tabs = Add("TabControl");
    Assert(tabs.Children.Count(c => c.ShortType == "TabPage") == 2,
        "TabControl comes with two TabPages");
    var page = tabs.Children.First(c => c.ShortType == "TabPage");
    session.Select(page);
    var inPage = Add("CommandButton");
    Assert(inPage.Parent == page, "control added into selected TabPage");
    var picker = Add("DateTimePicker");
    session.SetPropertyFromText(picker, "Format", "1 - Short");
    var numeric = Add("NumericUpDown");
    session.SetPropertyFromText(numeric, "Maximum", "50");
    session.SetPropertyFromText(numeric, "Value", "5");
    var rich = Add("RichTextBox");
    session.SetPropertyFromText(rich, "Text", "hello");
    var progress = Add("ProgressBar");
    session.SetPropertyFromText(progress, "Value", "40");
    var track = Add("TrackBar");
    session.SetPropertyFromText(track, "TickFrequency", "5");
    Add("MonthCalendar");
    var split = Add("SplitContainer");
    Assert(split.Children.Count(c => c.ShortType == "SplitterPanel") == 2,
        "SplitContainer comes with Panel1/Panel2");
    var panel1 = split.Children.First();
    session.Select(panel1);
    var inPanel = Add("Label");
    Assert(inPanel.Parent == panel1,
        "control added into selected SplitterPanel");
    var strip = Add("ToolStrip");
    var stripButton = Add("ToolStripButton");
    Assert(stripButton.Parent == strip,
        "ToolStripButton nests in the ToolStrip");
    var status = Add("StatusStrip");
    var statusLabel = Add("ToolStripStatusLabel");
    Assert(statusLabel.Parent == status,
        "StatusLabel nests in the StatusStrip");
    var notify = Add("NotifyIcon");
    Assert(ControlCatalog.IsNonVisual(notify) &&
           notify.Parent == session.Document.Root,
        "NotifyIcon is a tray component on the form");
    var open = Add("OpenFileDialog");
    session.SetPropertyFromText(open, "Filter", "Text|*.txt");
    Add("SaveFileDialog");
    Add("FolderBrowserDialog");
    var color = Add("ColorDialog");
    session.SetPropertyFromText(color, "Color", "#FF0000");
    Add("FontDialog");

    // Event stubs for .NET events + code using .NET members.
    session.EnsureHandler(tree, "AfterSelect");
    session.EnsureHandler(numeric, "ValueChanged");
    session.EnsureHandler(stripButton, "Click");
    session.ReplaceCode(session.Document.Code + $"""

        Private Sub Form_Load()
            {tree.Name}.Nodes.Add "root"
            {list.Name}.Items.Add "item"
            {tabs.Name}.SelectedIndex = 1
            {progress.Name}.Value = 40
            {notify.Name}.Visible = True
            If {open.Name}.ShowDialog() = 1 Then
                {rich.Name}.Text = {open.Name}.FileName
            End If
        End Sub
        """);

    var saved = session.SaveToString();
    Assert(saved.Contains("Begin VB7.TreeView"), "VB7.* type in .frm");
    var reparsed = FrmParser.Parse(saved);
    Assert(FrmSerializer.Serialize(reparsed) == saved,
        ".frm with .NET controls round-trips byte-stable");
    AssertCompilesWinForms(saved, "Form1",
        "form with .NET controls compiles");
});

Check("inspector model: categories, font row, modified state", () =>
{
    var session = DesignerSession.NewForm();
    var button = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!);
    var rows = session.GetPropertyRows(button);
    string CategoryOf(string name) => rows
        .First(r => r.Descriptor.Name == name)
        .Descriptor.EffectiveCategory;
    Assert(CategoryOf("Left") == "Layout", "Left in Layout");
    Assert(CategoryOf("Caption") == "Appearance", "Caption in Appearance");
    Assert(CategoryOf("Enabled") == "Behavior", "Enabled in Behavior");
    Assert(CategoryOf("Tag") == "Misc", "Tag in Misc");
    Assert(rows.First(r => r.Descriptor.Name == "Caption").IsSet,
        "Caption set by palette default (bold in inspector)");
    Assert(!rows.First(r => r.Descriptor.Name == "ToolTipText").IsSet,
        "unset property not marked modified");

    var fontRow = rows.First(r => r.Descriptor.Name == "Font");
    Assert(fontRow.Descriptor.Kind == PropertyKind.Font && !fontRow.IsSet,
        "Font row present, unset");
    session.SetPropertyFromText(button, "Font", "Consolas, 12, Bold");
    var after = session.GetPropertyRows(button)
        .First(r => r.Descriptor.Name == "Font");
    Assert(after.IsSet && after.Text == "Consolas, 12, Bold",
        $"font row round-trips (got '{after.Text}')");
    Assert(session.SaveToString().Contains("BeginProperty Font"),
        "font saved as BeginProperty block");
    AssertCompilesWinForms(session.SaveToString(), "Form1",
        "form with inspector-set font compiles");
    session.SetPropertyFromText(button, "Font", "");
    Assert(!session.GetPropertyRows(button)
        .First(r => r.Descriptor.Name == "Font").IsSet,
        "empty font text resets to default");
});


// ---- 8. canvas overlay policy (TabControl Panel crash, 2026-12-13) ------
Check("overlay: adornments never parented into a designed control", () =>
{
    // Every catalog type: overlay host is the surface, so a
    // selection frame/grip/guide Panel can never land inside a
    // child-restricting control (TabControl threw ArgumentException
    // on a child Panel when clicked).
    foreach (var item in ControlCatalog.Palette)
        Assert(CanvasOverlay.HostFor(item.ShortType) ==
               OverlayHost.Surface,
            $"overlay host for {item.ShortType} is the surface");
    Assert(CanvasOverlay.HostFor("Form") == OverlayHost.Surface,
        "overlay host for Form is the surface");

    // Child restrictions audited per type.
    Assert(CanvasOverlay.RestrictionFor("TabControl") ==
           ChildRestriction.TabPagesOnly, "TabControl: TabPages only");
    Assert(CanvasOverlay.RestrictionFor("SplitContainer") ==
           ChildRestriction.SplitterPanelsOnly,
        "SplitContainer: splitter panels only");
    Assert(CanvasOverlay.RestrictionFor("ToolStrip") ==
           ChildRestriction.StripItemsOnly, "ToolStrip: items only");
    Assert(CanvasOverlay.RestrictionFor("StatusStrip") ==
           ChildRestriction.StripItemsOnly, "StatusStrip: items only");
    foreach (var leaf in new[]
             { "DataGrid", "MonthCalendar", "TreeView", "ListView",
               "Frame", "PictureBox", "TabPage", "SplitterPanel" })
        Assert(CanvasOverlay.RestrictionFor(leaf) ==
               ChildRestriction.None, $"{leaf}: no child restriction");

    // Visual-parenting matrix the canvas routing relies on.
    Assert(CanvasOverlay.CanParentVisual("TabControl", "TabPage"),
        "TabPage may parent into TabControl");
    Assert(!CanvasOverlay.CanParentVisual("TabControl", "Label"),
        "Label may not parent into TabControl (routed to page)");
    Assert(!CanvasOverlay.CanParentVisual("TabControl", "Timer"),
        "Timer placeholder Panel may not parent into TabControl");
    Assert(CanvasOverlay.CanParentVisual("TabPage", "Label"),
        "Label may parent into TabPage");
    Assert(CanvasOverlay.CanParentVisual("SplitContainer",
               "SplitterPanel"),
        "SplitterPanel may parent into SplitContainer");
    Assert(!CanvasOverlay.CanParentVisual("SplitContainer", "Label"),
        "Label may not parent into SplitContainer (routed to Panel1)");
    Assert(CanvasOverlay.CanParentVisual("ToolStrip",
               "ToolStripButton"),
        "ToolStripButton may parent into ToolStrip");
    Assert(!CanvasOverlay.CanParentVisual("ToolStrip", "Label"),
        "Label may not parent into ToolStrip");
    Assert(CanvasOverlay.IsLayoutOwned("TabPage") &&
           CanvasOverlay.IsLayoutOwned("SplitterPanel") &&
           !CanvasOverlay.IsLayoutOwned("TabControl"),
        "TabPage/SplitterPanel layout-owned, TabControl framed");

    // Frame = four thin edges around the rect, center uncovered.
    var rect = new PxRect(100, 50, 200, 120);
    var edges = CanvasOverlay.FrameEdges(rect);
    Assert(edges.Count == 4, "frame has four edges");
    Assert(edges.All(e => e.Width <= 2 || e.Height <= 2),
        "frame edges are thin (control stays visible/clickable)");
    Assert(edges[0] == new PxRect(98, 48, 204, 2), "top edge");
    Assert(edges[1] == new PxRect(98, 170, 204, 2), "bottom edge");
    var grips = CanvasOverlay.GripPoints(rect);
    Assert(grips.Count == 8 && grips[0] == ("nw", 100, 50) &&
           grips[4] == ("se", 300, 170), "grip points at corners");
    var (xs, ys) = CanvasOverlay.GuidePositions(rect,
        new PxRect(100, 300, 200, 40));
    Assert(xs.Contains(100) && xs.Contains(300) && ys.Count == 0,
        "guides align on shared vertical edges only");
});

Check("TabControl: click-select, drag, TabPage selection (model)", () =>
{
    var session = DesignerSession.NewForm();
    var tabs = session.AddControl(
        ControlCatalog.FindPaletteItem("TabControl")!);
    var pages = tabs.Children
        .Where(c => c.ShortType == "TabPage").ToList();
    Assert(pages.Count == 2, "TabControl placed with two TabPages");

    // Click the TabControl: selection only, no movement, and the
    // adornment policy puts its frame in the overlay (the crash
    // was a Panel parented into the TabControl on click).
    var before = session.GetBounds(tabs);
    session.Select(tabs);
    Assert(session.PrimarySelection == tabs, "TabControl selected");
    Assert(session.GetBounds(tabs) == before,
        "click-select does not move the TabControl");
    Assert(CanvasOverlay.HostFor(tabs.ShortType) ==
           OverlayHost.Surface, "TabControl frame lives in overlay");

    // Drag it: bounds follow the delta, pages stay attached.
    session.BeginTransaction();
    session.MoveSelection(240, 120);
    session.EndTransaction();
    var after = session.GetBounds(tabs);
    Assert(after.Left == before.Left + 240 &&
           after.Top == before.Top + 120, "TabControl dragged");
    Assert(tabs.Children.Count(c => c.ShortType == "TabPage") == 2,
        "TabPages still children after drag");

    // TabPage selection still works (inspector shows it; no frame).
    session.Select(pages[1]);
    Assert(session.PrimarySelection == pages[1],
        "second TabPage selectable");
    Assert(CanvasOverlay.IsLayoutOwned(pages[1].ShortType),
        "TabPage gets no frame (layout-owned)");

    // Control inside the page: selectable, framed via overlay.
    var button = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!);
    Assert(button.Parent == pages[1],
        "button added into selected TabPage");
    session.Select(button);
    Assert(session.PrimarySelection == button,
        "in-page control selectable");
    Assert(CanvasOverlay.HostFor(button.ShortType) ==
           OverlayHost.Surface,
        "in-page frame lives in overlay, not in the TabPage");
    AssertCompilesWinForms(session.SaveToString(), "Form1",
        "TabControl form compiles after select/drag");
});

Check("foreign child in TabControl block: routed, round-trips", () =>
{
    // Hand-edited/legacy file: a Label nested directly in the
    // TabControl block. The canvas must not parent its visual
    // into the TabControl (ArgumentException); policy routes it
    // into a TabPage, and the file itself round-trips as-is.
    var source = """
        VERSION 5.00
        Begin VB.Form Form1
           Caption         =   "Form1"
           ClientHeight    =   3600
           ClientLeft      =   0
           ClientTop       =   0
           ClientWidth     =   4800
           Begin VB7.TabControl TabControl1
              Height          =   1815
              Left            =   240
              Top             =   240
              Width           =   3615
              Begin VB7.TabPage TabPage1
                 Caption         =   "TabPage1"
              End
              Begin VB.Label Label1
                 Caption         =   "stray"
                 Height          =   255
                 Left            =   120
                 Top             =   120
                 Width           =   1215
              End
           End
        End
        Attribute VB_Name = "Form1"
        Option Explicit
        """ + "\n";
    var session = DesignerSession.FromSource(source);
    var tabs = session.Document.AllControls()
        .First(c => c.ShortType == "TabControl");
    var stray = tabs.Children.First(c => c.ShortType == "Label");
    Assert(!CanvasOverlay.CanParentVisual(
               tabs.ShortType, stray.ShortType),
        "stray Label visual must be routed, not parented in");
    session.Select(stray);
    Assert(session.PrimarySelection == stray,
        "stray control still selectable");
    Assert(session.SaveToString() == source,
        "file with stray child round-trips byte-for-byte");
});


// ---- 9. resize grabbing: handles, edge band, cursor, Esc -------
// 2026-12-13 Windows test: "the resize-cursor point passes too
// fleetingly" — grips were 8x8px exact-hit only. Now: 9px visible
// handles (DPI-scaled, zoom-independent), 18px handle hit zones,
// 8px band along every edge, cursor over the whole band.
Check("resize hit test: handle zones + edge band at zoom/DPI", () =>
{
    // Sizes: constant physical size — DPI scales, zoom does not.
    Assert(CanvasOverlay.HandleVisualSizePx(1.0) == 9, "handle 9px @100%");
    Assert(CanvasOverlay.HandleVisualSizePx(1.5) == 14, "handle 14px @150%");
    Assert(CanvasOverlay.HandleVisualSizePx(2.0) == 18, "handle 18px @200%");
    Assert(CanvasOverlay.HandleHitSizePx(1.0) == 18, "hit zone 18px @100%");
    Assert(CanvasOverlay.HandleHitSizePx(2.0) == 36, "hit zone 36px @200%");
    Assert(CanvasOverlay.EdgeBandHalfPx(1.0) == 4, "band 8px total @100%");
    Assert(CanvasOverlay.EdgeBandHalfPx(1.5) == 6, "band 12px total @150%");

    foreach (var zoom in new[] { 0.5, 1.0, 2.0 })
    foreach (var dpi in new[] { 1.0, 1.25, 1.5, 2.0 })
    {
        // A 3000x1500-twip control rendered at this zoom; the
        // band is in device px, so grabbability must not shrink
        // at 50% zoom or grow unwieldy at 200%.
        var w = CanvasGeometry.TwipsToPx(3000, zoom);
        var h = CanvasGeometry.TwipsToPx(1500, zoom);
        var rect = new PxRect(100, 80, w, h);
        var band = CanvasOverlay.EdgeBandHalfPx(dpi);
        var midX = rect.Left + rect.Width / 2;
        var midY = rect.Top + rect.Height / 2;
        string? Hit(int x, int y) =>
            CanvasOverlay.HitTestResize(rect, x, y, dpi);

        // Edge band: just inside and just outside every edge.
        Assert(Hit(rect.Right - band + 1, midY) == "e",
            $"inside east band (zoom {zoom}, dpi {dpi})");
        Assert(Hit(rect.Right + band, midY) == "e",
            $"outside east band edge (zoom {zoom}, dpi {dpi})");
        Assert(Hit(rect.Left - band, midY) == "w", "west band");
        Assert(Hit(midX, rect.Top - band) == "n", "north band");
        Assert(Hit(midX, rect.Bottom + band) == "s", "south band");
        // Beyond the band: no resize (move/select territory).
        Assert(Hit(rect.Right + band + 12, midY) is null,
            $"past east band misses (zoom {zoom}, dpi {dpi})");
        Assert(Hit(midX, midY) is null, "center misses");
        Assert(Hit(rect.Left - band - 12, rect.Top - band - 12)
               is null, "far outside corner misses");
        // Corner zone: diagonal grab outside the rect, beyond
        // the edge band, still gets the corner handle.
        var zone = CanvasOverlay.HandleHitSizePx(dpi) / 2;
        Assert(Hit(rect.Right + zone - 1, rect.Bottom + zone - 1)
               == "se", $"se corner zone (zoom {zoom}, dpi {dpi})");
        Assert(Hit(rect.Left - zone + 1, rect.Top - zone + 1)
               == "nw", "nw corner zone");
        Assert(Hit(rect.Right + zone - 1, rect.Top - zone + 1)
               == "ne", "ne corner zone");
        Assert(Hit(rect.Left - zone + 1, rect.Bottom + zone - 1)
               == "sw", "sw corner zone");
        // Midpoint handles grab from their zone too.
        Assert(Hit(midX, rect.Top - zone + 1) == "n",
            "north midpoint zone");
    }

    // Small control: overlapping corner zones pick the nearest.
    var small = new PxRect(0, 0, 20, 14);
    Assert(CanvasOverlay.HitTestResize(small, 19, 13) == "se",
        "small control se nearest");
    Assert(CanvasOverlay.HitTestResize(small, 1, 1) == "nw",
        "small control nw nearest");

    // Visible grip squares centered on the corners/edges.
    var grips = CanvasOverlay.GripRects(new PxRect(100, 50, 200, 120));
    Assert(grips.Count == 8 && grips.All(g =>
               g.Rect.Width == 9 && g.Rect.Height == 9),
        "eight 9px grip squares @100%");
    Assert(grips[4].Handle == "se" &&
           grips[4].Rect == new PxRect(296, 166, 9, 9),
        "se grip centered on corner");
    Assert(CanvasOverlay.GripRects(new PxRect(0, 0, 100, 60), 2.0)
               .All(g => g.Rect.Width == 18),
        "grip squares 18px @200% DPI");

    // Cursor classification for every handle + none.
    Assert(CanvasOverlay.CursorForHandle("nw") ==
           ResizeCursorKind.SizeNWSE &&
           CanvasOverlay.CursorForHandle("se") ==
           ResizeCursorKind.SizeNWSE, "nw/se cursor");
    Assert(CanvasOverlay.CursorForHandle("ne") ==
           ResizeCursorKind.SizeNESW &&
           CanvasOverlay.CursorForHandle("sw") ==
           ResizeCursorKind.SizeNESW, "ne/sw cursor");
    Assert(CanvasOverlay.CursorForHandle("e") ==
           ResizeCursorKind.SizeWE &&
           CanvasOverlay.CursorForHandle("w") ==
           ResizeCursorKind.SizeWE, "e/w cursor");
    Assert(CanvasOverlay.CursorForHandle("n") ==
           ResizeCursorKind.SizeNS &&
           CanvasOverlay.CursorForHandle("s") ==
           ResizeCursorKind.SizeNS, "n/s cursor");
    Assert(CanvasOverlay.CursorForHandle(null) ==
           ResizeCursorKind.None, "no handle, no resize cursor");
});

Check("resize drag math: min size clamp, size chip text", () =>
{
    var start = new TwipRect(1000, 500, 1500, 750);
    // Dragging se far past the nw corner clamps at the minimum
    // instead of flipping the rect.
    Assert(CanvasGeometry.ResizedBoundsClamped(
               start, "se", -9999, -9999, 120, 120) ==
           new TwipRect(1000, 500, 120, 120), "se clamps at min");
    // West/north clamping keeps the opposite edge fixed.
    var west = CanvasGeometry.ResizedBoundsClamped(
        start, "w", 9999, 0, 120, 120);
    Assert(west == new TwipRect(2380, 500, 120, 750) &&
           west.Right == start.Right, "w clamp keeps east edge");
    var north = CanvasGeometry.ResizedBoundsClamped(
        start, "nw", 9999, 9999, 120, 120);
    Assert(north == new TwipRect(2380, 1130, 120, 120) &&
           north.Right == start.Right &&
           north.Bottom == start.Bottom,
        "nw clamp keeps se corner");
    // Normal drags are untouched by the clamp.
    Assert(CanvasGeometry.ResizedBoundsClamped(
               start, "se", 150, 75, 120, 120) ==
           new TwipRect(1000, 500, 1650, 825), "normal se drag");
    Assert(CanvasGeometry.SizeIndicatorText(3615, 1815) ==
           "3615 × 1815 twips (241 × 121 px)", "size chip text");
});

Check("Esc cancel: bounds restored, no undo step, selection kept", () =>
{
    // Mirror DesignCanvas.CancelGesture: snapshot at gesture
    // start, mutate inside the transaction, restore inside it,
    // then CancelTransaction drops the undo snapshot.
    var session = DesignerSession.NewForm();
    session.SnapEnabled = false;
    var button = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!,
        left: 240, top: 240);
    session.Select(button);
    var before = session.GetBounds(button);
    var undoBefore = session.CanUndo;

    session.BeginTransaction();
    var b = CanvasGeometry.ResizedBoundsClamped(
        before, "se", 600, 300, 120, 120);
    session.SetBounds(button, b.Left, b.Top, b.Width, b.Height);
    Assert(session.GetBounds(button) != before, "resize applied");
    session.SetBounds(button, before.Left, before.Top,
        before.Width, before.Height, snap: false);
    session.CancelTransaction();
    Assert(session.GetBounds(button) == before,
        "Esc restores exact start bounds");
    Assert(session.CanUndo == undoBefore,
        "cancel leaves no undo step");
    Assert(session.PrimarySelection == button,
        "selection preserved across cancel");

    // A completed gesture still produces exactly one undo step.
    session.BeginTransaction();
    session.SetBounds(button, before.Left, before.Top,
        before.Width + 150, before.Height);
    session.EndTransaction();
    Assert(session.Undo(), "completed resize undoes");
    var restored = session.Document.AllControls()
        .First(c => c.Name == button.Name); // Restore reparses
    Assert(session.GetBounds(restored).Width == before.Width,
        "one undo step returns to the pre-resize width");
});


Check("custom controls: palette add, inspector rows, handler stub, OCX", () =>
{
    var info = new CustomControlInfo(
        "AcmeControls", "Acme.Controls.Gauge", IsVisual: true,
        new CustomPropertyInfo[]
        {
            new("Value", "System.Int32", CanWrite: true),
            new("Label", "System.String", CanWrite: true),
            new("Style", "Acme.Controls.GaugeStyle", CanWrite: true,
                new[] { "Flat", "Round" }),
            new("Text", "System.String", CanWrite: true),
            new("Enabled", "System.Boolean", CanWrite: true),
        },
        new[] { "Click", "ValueChanged" },
        "/tmp/AcmeControls.dll");
    var session = DesignerSession.NewForm();
    session.CustomControls = new[] { info };
    var gauge = session.AddControl(PaletteItem.ForCustom(info),
        left: 240, top: 240);
    Assert(gauge.TypeName == "VB7Ext.AcmeControls.Acme.Controls.Gauge",
        "custom control stored with VB7 extension type");
    Assert(gauge.Name == "Gauge1", "named after short type");
    var rows = session.GetPropertyRows(gauge);
    Assert(rows.Any(r => r.Descriptor.Name == "Value"),
        "inspector shows custom property from type metadata");
    Assert(rows.Any(r => r.Descriptor.Name == "Left" &&
           r.Descriptor.Kind == PropertyKind.Integer),
        "geometry rows in twips for custom control");
    var styleRow = rows.First(r => r.Descriptor.Name == "Style");
    Assert(styleRow.Descriptor.Kind == PropertyKind.Enum &&
           styleRow.Descriptor.Choices!.Length == 2,
        "enum property with choices");
    session.SetPropertyFromText(gauge, "Value", "42");
    Assert(gauge.GetInt("Value") == 42, "custom property set");
    session.SetPropertyFromText(gauge, "Style", "Round");
    Assert(gauge.GetInt("Style") == 1, "enum stored as ordinal");
    var events = session.GetEventRows(gauge);
    Assert(events.Any(r => r.Descriptor.Name == "ValueChanged"),
        "custom event in inspector");
    var handler = session.EnsureHandler(gauge, "ValueChanged");
    Assert(handler == "Gauge1_ValueChanged" &&
           session.Document.Code.Contains("Private Sub Gauge1_ValueChanged()"),
        "event handler stub created");
    // .frm round-trip byte-stable for the custom block.
    var text = session.SaveToString();
    var reparsed = FrmParser.Parse(text);
    Assert(FrmSerializer.Serialize(reparsed) == text,
        "custom control .frm round-trips byte-identical");
    // Missing assembly: descriptor absent -> placeholder rows, no crash.
    var orphan = DesignerSession.FromSource(text);
    var orphanGauge = orphan.Document.AllControls()
        .First(c => c.Name == "Gauge1");
    Assert(orphan.GetPropertyRows(orphanGauge).Count > 0,
        "missing assembly still shows geometry rows");
    Assert(orphan.CustomInfoFor(orphanGauge) is null,
        "descriptor absent when assembly not referenced");
    // OCX placeholder from toolbox.
    var ocx = session.AddControl(PaletteItem.ForOcx("MSFlexGrid"),
        left: 240, top: 1800);
    Assert(ocx.TypeName == "VB7Ocx.MSFlexGrid", "OCX extension type");
    Assert(session.GetPropertyRows(ocx).Any(
               r => r.Descriptor.Name == "Caption"),
        "OCX common property rows");
    Assert(session.GetEventRows(ocx).Any(
               r => r.Descriptor.Name == "Click"),
        "OCX common events");
});


// ---- form icon (VB7Icon, 2026-12-13) ------------------------------------
//
// Inspector Icon row <-> VB7Icon .frm property, import copy into
// the .frm folder, missing/invalid placeholder state, legacy .frx
// Icon handling, WinForms codegen + embedded resource, missing
// icon compile error.

static byte[] MakeTestIcoBytes(int size)
{
    var xor = new byte[size * size * 4];
    for (var i = 0; i < size * size; i++)
        xor[i * 4 + 3] = 255;
    var maskRow = (size + 31) / 32 * 4;
    var dib = new byte[40 + xor.Length + maskRow * size];
    BitConverter.GetBytes(40).CopyTo(dib, 0);
    BitConverter.GetBytes(size).CopyTo(dib, 4);
    BitConverter.GetBytes(size * 2).CopyTo(dib, 8);
    BitConverter.GetBytes((ushort)1).CopyTo(dib, 12);
    BitConverter.GetBytes((ushort)32).CopyTo(dib, 14);
    xor.CopyTo(dib, 40);
    var ico = new byte[6 + 16 + dib.Length];
    BitConverter.GetBytes((ushort)1).CopyTo(ico, 2);
    BitConverter.GetBytes((ushort)1).CopyTo(ico, 4);
    ico[6] = (byte)size;
    ico[7] = (byte)size;
    BitConverter.GetBytes((ushort)1).CopyTo(ico, 10);
    BitConverter.GetBytes((ushort)32).CopyTo(ico, 12);
    BitConverter.GetBytes((uint)dib.Length).CopyTo(ico, 14);
    BitConverter.GetBytes(22u).CopyTo(ico, 18);
    dib.CopyTo(ico, 22);
    return ico;
}

Check("form icon: inspector row, VB7Icon storage, round-trip", () =>
{
    var session = DesignerSession.NewForm("Form1");
    var root = session.Document.Root;
    var row = session.GetPropertyRows(root)
        .First(r => r.Descriptor.Name == "Icon");
    Assert(row.Descriptor.Kind == PropertyKind.Icon &&
           row.Text == "" && !row.IsSet,
        "Icon row present, unset = program icon");
    Assert(session.IconState(root) ==
           DesignerSession.FormIconState.Unset, "state Unset");

    session.SetPropertyFromText(root, "Icon", "app.ico");
    var text = session.SaveToString();
    Assert(text.Contains("VB7Icon") && text.Contains("\"app.ico\""),
        "stored as VB7Icon extension property");
    var reparsed = FrmParser.Parse(text);
    Assert(FrmSerializer.Serialize(reparsed) == text,
        "VB7Icon .frm round-trips byte-identical");
    row = session.GetPropertyRows(root)
        .First(r => r.Descriptor.Name == "Icon");
    Assert(row.IsSet && row.Text.Contains("app.ico"),
        "row shows the icon path");
    Assert(session.IconState(root) ==
           DesignerSession.FormIconState.Missing,
        "missing file state (placeholder, no crash)");
    Assert(row.Text.Contains("(not found)"),
        "missing placeholder text in inspector row");

    session.SetPropertyFromText(root, "Icon", "");
    Assert(!session.SaveToString().Contains("VB7Icon"),
        "clearing removes VB7Icon (back to program icon)");
});

Check("form icon: import copies next to .frm, states transition", () =>
{
    var dir = Path.Combine(Path.GetTempPath(),
        "vb7-icon-" + Guid.NewGuid().ToString("N"));
    Directory.CreateDirectory(dir);
    try
    {
        var frmPath = Path.Combine(dir, "Form1.frm");
        var session = DesignerSession.NewForm("Form1");
        session.Save(frmPath);
        var elsewhere = Path.Combine(Path.GetTempPath(),
            "vb7-icon-src-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(elsewhere);
        try
        {
            var source = Path.Combine(elsewhere, "mine.ico");
            File.WriteAllBytes(source, MakeTestIcoBytes(32));
            var name = session.ImportFormIcon(
                session.Document.Root, source);
            Assert(name == "mine.ico" &&
                   File.Exists(Path.Combine(dir, "mine.ico")),
                "icon copied into the .frm folder");
            Assert(session.IconState(session.Document.Root) ==
                   DesignerSession.FormIconState.Ok, "state Ok");
            // Corrupt the copied file: Invalid, not a crash.
            File.WriteAllText(Path.Combine(dir, "mine.ico"), "junk");
            Assert(session.IconState(session.Document.Root) ==
                   DesignerSession.FormIconState.Invalid,
                "state Invalid for a non-icon file");
            var row = session.GetPropertyRows(session.Document.Root)
                .First(r => r.Descriptor.Name == "Icon");
            Assert(row.Text.Contains("(invalid .ico)"),
                "invalid placeholder text in inspector row");
            // Invalid source never imports.
            var bad = Path.Combine(elsewhere, "bad.ico");
            File.WriteAllText(bad, "hello");
            AssertThrows<CompileException>(
                () => session.ImportFormIcon(
                    session.Document.Root, bad),
                "invalid .ico rejected at import");
        }
        finally { Directory.Delete(elsewhere, recursive: true); }
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("form icon: legacy .frx Icon placeholder + replacement", () =>
{
    var source =
        "VERSION 5.00\n" +
        "Begin VB.Form Form1\n" +
        "   Caption         =   \"Form1\"\n" +
        "   Icon            =   \"Form1.frx\":0000\n" +
        "End\n" +
        "Attribute VB_Name = \"Form1\"\n";
    var session = DesignerSession.FromSource(source);
    var root = session.Document.Root;
    var row = session.GetPropertyRows(root)
        .First(r => r.Descriptor.Name == "Icon");
    Assert(row.Text.Contains(".frx") && !row.IsSet,
        "legacy .frx Icon shown as not-loaded placeholder");
    Assert(session.SaveToString() == source,
        "unmodified legacy .frm round-trips byte-identical");
    session.SetPropertyFromText(root, "Icon", "new.ico");
    var text = session.SaveToString();
    Assert(text.Contains("VB7Icon") && !text.Contains(".frx"),
        "setting a VB7 icon replaces the legacy .frx Icon");
});

Check("form icon: WinForms codegen, embedded resource, errors", () =>
{
    var dir = Path.Combine(Path.GetTempPath(),
        "vb7-icon-gen-" + Guid.NewGuid().ToString("N"));
    Directory.CreateDirectory(dir);
    try
    {
        File.WriteAllBytes(Path.Combine(dir, "app.ico"),
            MakeTestIcoBytes(32));
        var frm =
            "VERSION 5.00\n" +
            "Begin VB.Form Form1\n" +
            "   Caption         =   \"Form1\"\n" +
            "   VB7Icon         =   \"app.ico\"\n" +
            "End\n" +
            "Attribute VB_Name = \"Form1\"\n";
        var result = VbCompiler.CompileProject(
            new[]
            {
                new ModuleInput(frm, "Form1", ModuleKind.Form,
                    Path.Combine(dir, "Form1.frm")),
            },
            "IconGen",
            new CompileOptions(WinForms: true, StartupForm: "Form1"));
        Assert(result.GeneratedCSharp.Contains(
                   "VB7.WinForms.VbIcon.FromResource") &&
               result.GeneratedCSharp.Contains(
                   "VB7.FormIcon.Form1.ico"),
            "generated code sets Form.Icon from embedded resource");
        Assert(result.IconResources is not null &&
               result.IconResources.ContainsKey(
                   "VB7.FormIcon.Form1.ico"),
            "icon resource reported for publish re-embedding");
        Assert(System.Text.Encoding.UTF8.GetString(result.Dll)
                   .Contains("VB7.FormIcon.Form1.ico"),
            "icon manifest resource embedded in dll");

        // Project icon fallback for a form without its own.
        var plainFrm = frm.Replace(
            "   VB7Icon         =   \"app.ico\"\n", "");
        var fallback = VbCompiler.CompileProject(
            new[]
            {
                new ModuleInput(plainFrm, "Form1", ModuleKind.Form,
                    Path.Combine(dir, "Form1.frm")),
            },
            "IconGen2",
            new CompileOptions(WinForms: true, StartupForm: "Form1",
                ProjectIcon: MakeTestIcoBytes(48)));
        Assert(fallback.GeneratedCSharp.Contains(
                   "VB7.ProjectIcon.ico"),
            "form without icon uses the project icon resource");

        // Missing form icon: clear compile error naming the file.
        var missingFrm = frm.Replace("app.ico", "gone.ico");
        try
        {
            VbCompiler.CompileProject(
                new[]
                {
                    new ModuleInput(missingFrm, "Form1",
                        ModuleKind.Form,
                        Path.Combine(dir, "Form1.frm")),
                },
                "IconGen3",
                new CompileOptions(WinForms: true,
                    StartupForm: "Form1"));
            throw new InvalidOperationException(
                "missing form icon compiled");
        }
        catch (CompileException ex)
        {
            Assert(ex.Message.Contains("gone.ico") &&
                   ex.Message.Contains("Form1"),
                "missing form icon error is clear: " + ex.Message);
        }
    }
    finally { Directory.Delete(dir, recursive: true); }
});


// ---- Dock / Anchors (2026-12-13 Windows feedback) ---------------------
Check("dock layout math: edges, Fill remainder, z-order, clamp", () =>
{
    var laid = DockLayout.LayoutChildren(4800, 3600, new[]
    {
        new DockLayout.Child(VbDock.Top, new TwipRect(100, 100, 900, 600)),
        new DockLayout.Child(VbDock.Bottom, new TwipRect(0, 0, 900, 300)),
        new DockLayout.Child(VbDock.Left, new TwipRect(0, 0, 900, 900)),
        new DockLayout.Child(VbDock.Fill, new TwipRect(0, 0, 100, 100)),
        new DockLayout.Child(VbDock.None, new TwipRect(240, 240, 900, 375)),
    });
    Assert(laid[0] == new TwipRect(0, 0, 4800, 600), "Top strip");
    Assert(laid[1] == new TwipRect(0, 3300, 4800, 300), "Bottom strip");
    Assert(laid[2] == new TwipRect(0, 600, 900, 2700), "Left strip");
    Assert(laid[3] == new TwipRect(900, 600, 3900, 2700),
        "Fill takes the remainder");
    Assert(laid[4] == new TwipRect(240, 240, 900, 375),
        "undocked bounds untouched");

    // .frm order is back-to-front; back-most docks outermost, so
    // the first Top child wins the top strip, the next stacks
    // inside it (WinForms dock order).
    var stacked = DockLayout.LayoutChildren(4800, 3600, new[]
    {
        new DockLayout.Child(VbDock.Top, new TwipRect(0, 0, 0, 300)),
        new DockLayout.Child(VbDock.Top, new TwipRect(0, 0, 0, 600)),
        new DockLayout.Child(VbDock.Right, new TwipRect(0, 0, 900, 0)),
    });
    Assert(stacked[0].Top == 0 && stacked[1].Top == 300,
        "first docked child is outermost");
    Assert(stacked[2] == new TwipRect(3900, 900, 900, 2700),
        "Right strip inside the Top strips");

    // Overfilled parent: later strips squeeze to zero, no
    // negative sizes.
    var squeezed = DockLayout.LayoutChildren(1200, 900, new[]
    {
        new DockLayout.Child(VbDock.Top, new TwipRect(0, 0, 0, 1200)),
        new DockLayout.Child(VbDock.Fill, new TwipRect(0, 0, 100, 100)),
    });
    Assert(squeezed[0].Height == 900 && squeezed[1].Height == 0,
        "overfill clamps at zero");
});

Check("anchor math: stretch, move, float; resize handles per dock", () =>
{
    var b = new TwipRect(3600, 3000, 900, 375);
    // Parent grows 4800x3600 -> 6000x4200 (+1200/+600).
    Assert(DockLayout.AnchoredBounds(b,
               VbAnchors.Right | VbAnchors.Bottom,
               4800, 3600, 6000, 4200) ==
           new TwipRect(4800, 3600, 900, 375),
        "Right+Bottom moves with the corner");
    Assert(DockLayout.AnchoredBounds(b,
               VbAnchors.Left | VbAnchors.Right |
               VbAnchors.Top | VbAnchors.Bottom,
               4800, 3600, 6000, 4200) ==
           new TwipRect(3600, 3000, 2100, 975),
        "all sides stretches");
    Assert(DockLayout.AnchoredBounds(b, DockAnchor.DefaultAnchors,
               4800, 3600, 6000, 4200) == b,
        "Top+Left default stays put");
    Assert(DockLayout.AnchoredBounds(b, VbAnchors.None,
               4800, 3600, 6000, 4200) ==
           new TwipRect(4200, 3300, 900, 375),
        "no anchors floats by half the delta");

    Assert(DockLayout.AllowedResizeHandles(VbDock.Top)
               .SequenceEqual(new[] { "s" }), "Top: free edge only");
    Assert(DockLayout.AllowedResizeHandles(VbDock.Bottom)
               .SequenceEqual(new[] { "n" }), "Bottom: free edge only");
    Assert(DockLayout.AllowedResizeHandles(VbDock.Left)
               .SequenceEqual(new[] { "e" }), "Left: free edge only");
    Assert(DockLayout.AllowedResizeHandles(VbDock.Right)
               .SequenceEqual(new[] { "w" }), "Right: free edge only");
    Assert(DockLayout.AllowedResizeHandles(VbDock.Fill).Count == 0,
        "Fill: no resize handles");
    Assert(DockLayout.AllowedResizeHandles(VbDock.None).Count == 8,
        "undocked: all handles");
    Assert(DockLayout.CanDragMove(VbDock.None) &&
           !DockLayout.CanDragMove(VbDock.Fill),
        "docked controls do not drag-move");
});

Check("inspector model: Dock/Anchors rows, storage, greyed anchors", () =>
{
    // Every visual palette type carries both rows; form/menu/
    // timer/tray/layout-owned types do not.
    foreach (var item in ControlCatalog.Palette)
    {
        var catalogRows = ControlCatalog.PropertiesFor(item.ShortType);
        var expect = ControlCatalog.HasDockAnchors(item.ShortType);
        Assert(catalogRows.Any(r => r.Name == "Dock") == expect &&
               catalogRows.Any(r => r.Name == "Anchors") == expect,
            $"{item.ShortType} Dock/Anchors rows = {expect}");
    }
    Assert(!ControlCatalog.PropertiesFor("Form")
        .Any(r => r.Name is "Dock" or "Anchors"), "form has neither");

    var session = DesignerSession.NewForm();
    var button = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!,
        session.Document.Root, 240, 240);
    var buttonRows = session.GetPropertyRows(button);
    var dockRow = buttonRows.Single(r => r.Descriptor.Name == "Dock");
    var anchorRow = buttonRows.Single(r => r.Descriptor.Name == "Anchors");
    Assert(dockRow.Text == "0 - None" && !dockRow.IsSet &&
           dockRow.Enabled, "Dock defaults to None, unset");
    Assert(anchorRow.Text == "[Top, Left]" && !anchorRow.IsSet &&
           anchorRow.Enabled, "Anchors default summary, unset");
    Assert(!session.SaveToString().Contains("VB7Dock") &&
           !session.SaveToString().Contains("VB7Anchors"),
        "defaults write no extension lines (pure VB6 file)");

    // Expandable sub-row model: toggle sides through the session.
    session.SetAnchorSide(button, VbAnchors.Right, true);
    Assert(button.GetInt("VB7Anchors") == 13 &&
           button.GetProperty("VB7Anchors")!.Comment ==
               "Top, Left, Right",
        "VB7Anchors flags + comment stored");
    Assert(session.GetPropertyRows(button)
               .Single(r => r.Descriptor.Name == "Anchors").Text ==
           "[Top, Left, Right]", "summary follows the sides");
    session.SetAnchorSide(button, VbAnchors.Right, false);
    Assert(button.GetProperty("VB7Anchors") is null,
        "back to default removes the line");
    session.SetPropertyFromText(button, "Anchors", "[Bottom, Right]");
    Assert(DesignerSession.AnchorsOf(button) ==
           (VbAnchors.Bottom | VbAnchors.Right),
        "summary text parses");
    AssertThrows<FormatException>(
        () => session.SetPropertyFromText(button, "Anchors", "[Middle]"),
        "bad anchor side rejected");

    // Dock set: stored, commented, Anchors greyed but preserved.
    session.SetPropertyFromText(button, "Dock", "1 - Top");
    Assert(button.GetInt("VB7Dock") == 1 &&
           button.GetProperty("VB7Dock")!.Comment == "Top",
        "VB7Dock stored with edge comment");
    anchorRow = session.GetPropertyRows(button)
        .Single(r => r.Descriptor.Name == "Anchors");
    Assert(!anchorRow.Enabled && anchorRow.Text == "[Bottom, Right]",
        "Anchors greyed while docked, value preserved");
    session.SetPropertyFromText(button, "Dock", "0 - None");
    Assert(button.GetProperty("VB7Dock") is null &&
           session.GetPropertyRows(button)
               .Single(r => r.Descriptor.Name == "Anchors").Enabled,
        "undocking removes the line and re-enables Anchors");

    // Strips keep their legacy plain Dock storage name.
    var strip = session.AddControl(
        ControlCatalog.FindPaletteItem("ToolStrip")!,
        session.Document.Root, 0, 0);
    Assert(strip.GetInt("Dock") == 1 &&
           strip.GetProperty("VB7Dock") is null,
        "ToolStrip still stores plain Dock = 1 (Top)");
    session.SetPropertyFromText(strip, "Dock", "2 - Bottom");
    Assert(strip.GetInt("Dock") == 2 &&
           strip.GetProperty("VB7Dock") is null,
        "strip Dock edit keeps legacy storage");
});

Check("dock/anchor session layout: dock, fill, form resize, move skip", () =>
{
    var session = DesignerSession.NewForm(); // 4800x3600 client
    var root = session.Document.Root;
    var frame = session.AddControl(
        ControlCatalog.FindPaletteItem("Frame")!, root, 240, 240);
    session.SetBounds(frame, 240, 240, 2400, 600, snap: false);
    session.SetPropertyFromText(frame, "Dock", "Top");
    Assert(session.GetBounds(frame) == new TwipRect(0, 0, 4800, 600),
        "docking Top relayouts stored bounds");
    var text = session.AddControl(
        ControlCatalog.FindPaletteItem("TextBox")!, root, 240, 1200);
    session.SetPropertyFromText(text, "Dock", "Fill");
    Assert(session.GetBounds(text) ==
           new TwipRect(0, 600, 4800, 3000),
        "Fill takes the remainder under the Top frame");

    // Form resize: docked children follow live.
    session.SetBounds(root, 0, 0, 6000, 4200, snap: false);
    Assert(session.GetBounds(frame) == new TwipRect(0, 0, 6000, 600),
        "Top frame stretches with the form");
    Assert(session.GetBounds(text) ==
           new TwipRect(0, 600, 6000, 3600),
        "Fill follows the form resize");

    // Docked controls do not drag-move.
    session.Select(text);
    session.MoveSelection(600, 600);
    Assert(session.GetBounds(text) ==
           new TwipRect(0, 600, 6000, 3600),
        "MoveSelection skips docked controls");

    // Anchored child follows the form corner on resize.
    var anchored = DesignerSession.NewForm();
    var button = anchored.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!,
        anchored.Document.Root, 3600, 3000);
    anchored.SetBounds(button, 3600, 3000, 900, 375, snap: false);
    anchored.SetPropertyFromText(button, "Anchors", "[Bottom, Right]");
    anchored.SetBounds(anchored.Document.Root, 0, 0, 6000, 4200,
        snap: false);
    Assert(anchored.GetBounds(button) ==
           new TwipRect(4800, 3600, 900, 375),
        "Right+Bottom anchored button follows the corner");
});

Check("dock/anchors .frm round-trip + WinForms codegen", () =>
{
    var frm =
        "VERSION 5.00\n" +
        "Begin VB.Form Form1\n" +
        "   Caption         =   \"Form1\"\n" +
        "   ClientHeight    =   3600\n" +
        "   ClientWidth     =   4800\n" +
        "   Begin VB.Frame Frame1\n" +
        "      Caption         =   \"Frame1\"\n" +
        "      Height          =   600\n" +
        "      Left            =   0\n" +
        "      Top             =   0\n" +
        "      Width           =   4800\n" +
        "      VB7Dock         =   1  'Top\n" +
        "   End\n" +
        "   Begin VB.TextBox Text1\n" +
        "      Height          =   3000\n" +
        "      Left            =   0\n" +
        "      Top             =   600\n" +
        "      Width           =   4800\n" +
        "      VB7Dock         =   5  'Fill\n" +
        "      VB7Anchors      =   13  'Top, Left, Right\n" +
        "   End\n" +
        "   Begin VB.CommandButton Command1\n" +
        "      Caption         =   \"Command1\"\n" +
        "      Height          =   375\n" +
        "      Left            =   3600\n" +
        "      Top             =   3000\n" +
        "      Width           =   900\n" +
        "      VB7Anchors      =   10  'Bottom, Right\n" +
        "   End\n" +
        "   Begin VB7.ToolStrip ToolStrip1\n" +
        "      Height          =   375\n" +
        "      Left            =   0\n" +
        "      Top             =   0\n" +
        "      Width           =   4800\n" +
        "      Dock            =   1\n" +
        "   End\n" +
        "End\n" +
        "Attribute VB_Name = \"Form1\"\n";
    var session = DesignerSession.FromSource(frm);
    Assert(!session.IsDirty &&
           session.SaveToString() == frm,
        "VB7Dock/VB7Anchors lines round-trip byte-identical");
    Assert(DesignerSession.DockOf(
               session.Document.FindControl("Frame1")!) == VbDock.Top &&
           DesignerSession.AnchorsOf(
               session.Document.FindControl("Command1")!) ==
               (VbAnchors.Bottom | VbAnchors.Right) &&
           DesignerSession.DockOf(
               session.Document.FindControl("ToolStrip1")!) ==
               VbDock.Top,
        "dock/anchors parsed (legacy strip Dock included)");

    var result = VbCompiler.CompileProject(
        new[] { new ModuleInput(frm, "Form1", ModuleKind.Form) },
        "DockAnchorGen",
        new CompileOptions(WinForms: true, StartupForm: "Form1"));
    var code = result.GeneratedCSharp;
    Assert(code.Contains(
               "Frame1.Dock = System.Windows.Forms.DockStyle.Top;") &&
           code.Contains(
               "Text1.Dock = System.Windows.Forms.DockStyle.Fill;") &&
           code.Contains(
               "ToolStrip1.Dock = System.Windows.Forms.DockStyle.Top;"),
        "Dock assignments generated");
    Assert(code.Contains(
               "Command1.Anchor = " +
               "System.Windows.Forms.AnchorStyles.Bottom | " +
               "System.Windows.Forms.AnchorStyles.Right;"),
        "Anchor flags generated");
    Assert(code.Contains("ignored while Dock is set"),
        "docked anchors carry the override comment");
    Assert(result.Dll.Length > 0, "dock/anchor form compiles");
});



Check("palette: Custom group right after Standard, entries kept", () =>
{
    var custom = new[]
    {
        PaletteItem.ForOcx("MSFlexGrid"),
        new PaletteItem("VB7Ext.AcmeControls.Acme.Controls.Gauge",
            "Gauge", ControlCatalog.CustomGroup, "Gauge", 2415, 1215,
            "AcmeControls", "Acme.Controls.Gauge"),
    };
    var ordered = ControlCatalog.OrderedPaletteItems(custom);
    var groups = ordered.Select(i => i.Group).Distinct().ToList();
    Assert(groups.SequenceEqual(new[]
        {
            ControlCatalog.StandardGroup, ControlCatalog.CustomGroup,
            ControlCatalog.AdditionalGroup, ControlCatalog.NetGroup,
            ControlCatalog.DialogsGroup,
        }),
        "group order Standard, Custom, Additional, .NET, Dialogs: " +
        string.Join(",", groups));
    var customItems = ordered
        .Where(i => i.Group == ControlCatalog.CustomGroup).ToList();
    Assert(customItems.Count == 2 &&
           customItems[0].DisplayName == "MSFlexGrid" &&
           customItems[1].DisplayName == "Gauge",
        "custom entries present in order");
    Assert(ControlCatalog.OrderedPaletteItems(
               Array.Empty<PaletteItem>()).Count ==
           ControlCatalog.Palette.Count,
        "no custom items: built-in palette unchanged");
});



// ---- real ActiveX hosting: inspector rows/events from the model -------
//
// Fixture type-library model (the Windows reader fills the same
// model from a real .ocx). With the model, the Object Inspector
// shows the OCX's own properties/events; without it, the common
// placeholder rows (checked above) remain.

Check("activex: inspector rows + event stubs from type library", () =>
{
    var library = new AxTypeLibrary("MSFlexGridLib",
        Bitness: AxBitness.X86,
        CoClasses: new[]
        {
            new AxCoClass("MSFlexGrid",
                Guid.Parse("{6266D3A0-531B-11CF-91F6-C2863C385E30}"),
                Properties: new[]
                {
                    new AxProperty("Rows", 13, AxType.Long),
                    new AxProperty("Text", 0, AxType.String),
                    new AxProperty("TextMatrix", 31, AxType.String,
                        IndexParameters: new[]
                        {
                            new AxParameter("Row", AxType.Long),
                            new AxParameter("Col", AxType.Long),
                        }),
                    new AxProperty("BackColor", -501,
                        new AxType(AxVarType.UInt32, "OLE_COLOR")),
                    new AxProperty("Font", -512,
                        new AxType(AxVarType.Dispatch, "IFontDisp")),
                },
                Events: new[]
                {
                    new AxEvent("Click", -600, IsDefault: true),
                    new AxEvent("RowColChange", 69),
                    new AxEvent("BeforeEdit", 70, new[]
                    {
                        new AxParameter("Row", AxType.Long),
                        new AxParameter("Cancel",
                            new AxType(AxVarType.Boolean,
                                ByRef: true)),
                    }),
                }),
        });
    var session = DesignerSession.NewForm();
    session.ActiveXTypeLibraries = new[] { library };
    var grid = session.AddControl(
        PaletteItem.ForOcx(library.Classes[0]),
        left: 240, top: 240);
    Assert(grid.TypeName == "VB7Ocx.MSFlexGrid", "OCX frm type");
    Assert(session.ActiveXInfoFor(grid) is not null,
        "model matched by coclass name");
    var rows = session.GetPropertyRows(grid);
    Assert(rows.Any(r => r.Descriptor.Name == "Rows" &&
           r.Descriptor.Kind == PropertyKind.Integer &&
           r.Descriptor.Category == "OCX"),
        "inspector shows OCX property from type library");
    Assert(rows.Any(r => r.Descriptor.Name == "BackColor" &&
           r.Descriptor.Kind == PropertyKind.Color),
        "OLE_COLOR property is a color row");
    Assert(rows.Any(r => r.Descriptor.Name == "Font" &&
           r.Descriptor.Kind == PropertyKind.Font),
        "IFontDisp property is a font row");
    Assert(rows.Any(r => r.Descriptor.Name == "TextMatrix" &&
           r.Descriptor.ReadOnly),
        "indexed property shown read-only (no feature hiding)");
    Assert(rows.Any(r => r.Descriptor.Name == "Dock") &&
           rows.Any(r => r.Descriptor.Name == "Anchors"),
        "Dock/Anchors rows still present");
    session.SetPropertyFromText(grid, "Rows", "7");
    Assert(grid.GetInt("Rows") == 7,
        "OCX property edits into the .frm model");

    var events = session.GetEventRows(grid);
    Assert(events.Any(r => r.Descriptor.Name == "RowColChange"),
        "OCX event in Events tab");
    var beforeEdit = events.First(
        r => r.Descriptor.Name == "BeforeEdit");
    Assert(beforeEdit.Descriptor.Parameters ==
           "Row As Long, ByRef Cancel As Boolean",
        "event signature from type library: " +
        beforeEdit.Descriptor.Parameters);
    var handler = session.EnsureHandler(grid, "BeforeEdit");
    Assert(handler == "MSFlexGrid1_BeforeEdit" &&
           session.Document.Code.Contains(
               "Private Sub MSFlexGrid1_BeforeEdit(" +
               "Row As Long, ByRef Cancel As Boolean)"),
        "handler stub carries the OCX signature");
    var click = events.First(r => r.Descriptor.Name == "Click");
    Assert(click.Descriptor.IsDefault, "default event marked");

    // Model -> inspector rows directly (catalog level).
    var catalogRows = ControlCatalog.OcxPropertiesFor(
        library.Classes[0]);
    Assert(catalogRows.Any(r => r.Name == "Text"),
        "catalog OCX rows include Text");
    var catalogEvents = ControlCatalog.OcxEventsFor(
        library.Classes[0]);
    Assert(catalogEvents.Any(e => e.Name == "GotFocus"),
        "common host events appended");
});

// StackOverflow fix (2026-12-13): a Changed handler that edits
// the model again on every notification (canvas/inspector refresh
// loop shape) must coalesce and terminate, not recurse.
Check("stackoverflow: re-entrant Changed handler terminates", () =>
{
    var session = DesignerSession.NewForm();
    var calls = 0;
    session.Changed += () =>
    {
        calls++;
        Assert(calls < 100, "Changed handler loop terminates");
        session.Select(session.Document.Root);
    };
    session.Select(session.Document.Root);
    Assert(calls <= 16,
        $"re-entrant select bounded (calls={calls})");
    Assert(session.PrimarySelection == session.Document.Root,
        "selection intact after coalesced notifications");
});


// ---- custom .NET controls: full-feature audit (2026-12-13) -----------
//
// User directive: reference controls must expose ALL original
// features, no limiting. A rich fixture control assembly is compiled
// in-test (Roslyn, WindowsDesktop targeting pack) and cataloged from
// metadata: inherited TextBox/Control/Component surface, attributes,
// enum actual values, flags, custom delegate signatures, methods
// (ByRef/out/params/static/generic), fields, indexer, read-only,
// static, Browsable(false), nested + generic types. Then inspector
// rows, serialization round-trip for every feasible type, event
// stubs, and the codec's C# literals.

static string BuildRichControlAssembly(string directory)
{
    var source = """
        using System;
        using System.Collections.Generic;
        using System.Collections.Specialized;
        using System.ComponentModel;
        using System.Drawing;
        using System.Drawing.Design;
        using System.Globalization;
        using System.Windows.Forms;

        namespace Acme.Rich
        {
            [Flags]
            public enum GaugeFlags { None = 0, Border = 1, Ticks = 4, Labels = 8 }
            public enum GaugeStyle { Flat = 0, Round = 5, Square = -2 }

            public class GaugeEventArgs : EventArgs
            {
                public int Level { get; set; }
                public bool Cancel { get; set; }
            }
            public delegate void GaugeChangedHandler(object sender, GaugeEventArgs e);

            public struct Threshold
            {
                public int Low;
                public int High;
            }
            public class ThresholdConverter : TypeConverter
            {
                public override bool CanConvertFrom(
                    ITypeDescriptorContext? context, Type sourceType) =>
                    sourceType == typeof(string);
                public override object? ConvertFrom(
                    ITypeDescriptorContext? context, CultureInfo? culture,
                    object value)
                {
                    var parts = ((string)value).Split(',');
                    return new Threshold
                    {
                        Low = int.Parse(parts[0].Trim()),
                        High = int.Parse(parts[1].Trim()),
                    };
                }
                public override object? ConvertTo(
                    ITypeDescriptorContext? context, CultureInfo? culture,
                    object? value, Type destinationType) =>
                    value is Threshold t ? t.Low + ", " + t.High : null;
            }
            public class DummyEditor : UITypeEditor { }

            [DefaultEvent("GaugeChanged")]
            [DefaultProperty("Value")]
            [Description("Rich gauge")]
            [Category("Acme")]
            public class RichGauge : TextBox
            {
                [Category("Gauge")]
                [Description("The value")]
                [DefaultValue(42)]
                public int Value { get; set; }
                public GaugeStyle Style { get; set; }
                public GaugeFlags Flags { get; set; }
                public Color Accent { get; set; }
                public Font HeaderFont { get; set; } = new Font("Segoe UI", 9);
                public DateTime When { get; set; }
                public int? Maybe { get; set; }
                public string[] Names { get; set; } = Array.Empty<string>();
                public List<int> Scores { get; set; } = new();
                public StringCollection Tags { get; set; } = new();
                public Point Offset { get; set; }
                public Padding InnerPadding { get; set; }
                public Guid Id { get; set; }
                public TimeSpan Span { get; set; }
                public long Big { get; set; }
                public decimal Money { get; set; }
                public double Ratio { get; set; }
                public char Mark { get; set; }
                public int Index { get; set; }
                [Browsable(false)]
                public string Secret { get; set; } = "";
                public string ReadOnlyProp { get; } = "ro";
                public static int SharedCount { get; set; }
                public string this[int i]
                {
                    get => "";
                    set { }
                }
                [DesignerSerializationVisibility(
                    DesignerSerializationVisibility.Content)]
                public List<string> ContentItems { get; } = new();
                [Editor(typeof(DummyEditor), typeof(UITypeEditor))]
                [TypeConverter(typeof(ThresholdConverter))]
                public Threshold Limit { get; set; }

                public event GaugeChangedHandler? GaugeChanged;
                public event EventHandler<GaugeEventArgs>? GenericChanged;

                public int Compute(int x, ref int y, out string label,
                    params string[] rest)
                {
                    label = "";
                    return x + y;
                }
                public void Reset() { }
                public T Echo<T>(T value) => value;
                public static RichGauge Create() => new();
                public const int MaxValue = 100;
                public readonly string Kind = "gauge";
                public void Raise() =>
                    GaugeChanged?.Invoke(this, new GaugeEventArgs());

                public class NestedGauge : Control
                {
                    public int NestedValue { get; set; }
                }
            }

            public class RichComponent : Component
            {
                public string Title { get; set; } = "";
                public event EventHandler? Ping;
                public void RaisePing() => Ping?.Invoke(this, EventArgs.Empty);
            }

            public class GenericGauge<T> : Control
            {
                public T? Data { get; set; }
            }
        }
        """;
    var references = ((string)AppContext.GetData(
            "TRUSTED_PLATFORM_ASSEMBLIES")!)
        .Split(Path.PathSeparator)
        .Select(p => (Microsoft.CodeAnalysis.MetadataReference)
            Microsoft.CodeAnalysis.MetadataReference.CreateFromFile(p))
        .ToList();
    var refDir = VbCompiler.FindWindowsDesktopRefDir()
        ?? throw new InvalidOperationException(
            "WindowsDesktop ref pack not found for fixture assembly");
    foreach (var dll in Directory.GetFiles(refDir, "*.dll"))
        references.Add(Microsoft.CodeAnalysis.MetadataReference
            .CreateFromFile(dll));
    var compilation = Microsoft.CodeAnalysis.CSharp.CSharpCompilation.Create(
        "AcmeRich",
        new[] { Microsoft.CodeAnalysis.CSharp.CSharpSyntaxTree
            .ParseText(source) },
        references,
        new Microsoft.CodeAnalysis.CSharp.CSharpCompilationOptions(
            Microsoft.CodeAnalysis.OutputKind.DynamicallyLinkedLibrary));
    var path = Path.Combine(directory, "AcmeRich.dll");
    using (var stream = File.Create(path))
    {
        var emit = compilation.Emit(stream);
        if (!emit.Success)
            throw new InvalidOperationException(
                "fixture assembly failed: " + string.Join("; ",
                    emit.Diagnostics
                        .Where(d => d.Severity ==
                            Microsoft.CodeAnalysis.DiagnosticSeverity.Error)
                        .Select(d => d.ToString())));
    }
    return path;
}

var richDir = Directory.CreateDirectory(Path.Combine(
    Path.GetTempPath(), "vb7-rich-" + Guid.NewGuid().ToString("N"))).FullName;
var richDll = BuildRichControlAssembly(richDir);
var richCatalog = AssemblyCatalog.Read(richDll);
var richType = richCatalog.FindType("Acme.Rich.RichGauge")!;
var richInfo = richCatalog.ToCustomControlInfo("Acme.Rich.RichGauge")!;

Check("custom full: catalog completeness (inherited, attributes, signatures)", () =>
{
    Assert(richType.IsControl && richType.IsDesignable,
        "RichGauge is a designable control");
    Assert(richType.DefaultEvent == "GaugeChanged" &&
           richType.DefaultProperty == "Value" &&
           richType.Description == "Rich gauge",
        "type design metadata (DefaultEvent/Property/Description)");
    // Inherited surface from the real framework metadata, not a
    // hand-written subset: TextBox + TextBoxBase + Control +
    // Component + Object.
    foreach (var name in new[]
             {
                 "Value", "Lines", "Multiline", "PasswordChar",
                 "MaxLength", "SelectionStart", "Anchor", "Location",
                 "Size", "Margin", "Padding", "Cursor",
                 "ContextMenuStrip", "DataBindings", "AccessibleName",
                 "RightToLeft", "ImeMode", "Site", "Container",
                 "Secret", "ReadOnlyProp", "SharedCount", "Item",
                 "ContentItems", "Limit", "HeaderFont",
             })
        Assert(richType.Properties.Any(p => p.Name == name),
            $"property catalogued: {name}");
    Assert(richType.Properties.Count > 100,
        $"full inherited property surface ({richType.Properties.Count})");
    var value = richType.Properties.First(p => p.Name == "Value");
    Assert(value.Category == "Gauge" &&
           value.Description == "The value" &&
           value.DefaultValueText == "42",
        "Category/Description/DefaultValue attributes");
    var secret = richType.Properties.First(p => p.Name == "Secret");
    Assert(!secret.Browsable, "Browsable(false) recorded, not filtered");
    var readOnly = richType.Properties.First(p => p.Name == "ReadOnlyProp");
    Assert(readOnly.CanRead && !readOnly.CanWrite,
        "read-only property catalogued");
    var shared = richType.Properties.First(p => p.Name == "SharedCount");
    Assert(shared.IsStatic, "static property catalogued");
    var indexer = richType.Properties.First(p => p.Name == "Item");
    Assert(indexer.IsIndexer &&
           indexer.IndexParameters is [{ TypeName: "System.Int32" }],
        "indexer catalogued with index parameters");
    var content = richType.Properties.First(p => p.Name == "ContentItems");
    Assert(content.SerializationVisibility == "Content",
        "DesignerSerializationVisibility.Content recorded");
    var limit = richType.Properties.First(p => p.Name == "Limit");
    Assert(limit.TypeConverterTypeName == "Acme.Rich.ThresholdConverter" &&
           limit.EditorTypeName == "Acme.Rich.DummyEditor",
        "TypeConverter/UITypeEditor metadata");
    var style = richType.Properties.First(p => p.Name == "Style");
    Assert(style.EffectiveEnumValues.Any(v =>
               v.Name == "Round" && v.Value == 5) &&
           style.EffectiveEnumValues.Any(v =>
               v.Name == "Square" && v.Value == -2),
        "enum actual values (not ordinals)");
    var flags = richType.Properties.First(p => p.Name == "Flags");
    Assert(flags.IsFlagsEnum, "flags enum detected");
    var dock = richType.Properties.First(p => p.Name == "Dock");
    Assert(dock.IsEnum && dock.EnumChoices!.Contains("Fill"),
        "framework enum choices resolved (DockStyle)");

    // Events with full delegate signatures.
    var gaugeChanged = richType.EventInfos!
        .First(e => e.Name == "GaugeChanged");
    Assert(gaugeChanged.Parameters.Count == 2 &&
           gaugeChanged.Parameters[1].TypeName ==
               "Acme.Rich.GaugeEventArgs",
        "custom delegate signature with custom EventArgs");
    var generic = richType.EventInfos!
        .First(e => e.Name == "GenericChanged");
    Assert(generic.Parameters[1].TypeName == "Acme.Rich.GaugeEventArgs",
        "EventHandler<T> signature");
    foreach (var name in new[]
             { "TextChanged", "MouseClick", "KeyDown", "Disposed",
               "BindingContextChanged" })
        Assert(richType.Events.Contains(name),
            $"inherited event catalogued: {name}");

    // Methods / fields / constructors.
    var compute = richType.Methods!.First(m => m.Name == "Compute");
    Assert(compute.Parameters[1].IsByRef &&
           compute.Parameters[2].IsOut &&
           compute.Parameters[3].IsParams,
        "method ByRef/out/params parameters");
    Assert(richType.Methods!.Any(m => m.Name == "Create" && m.IsStatic),
        "static method catalogued");
    Assert(richType.Methods!.Any(m => m.Name == "Echo" && m.IsGeneric),
        "generic method catalogued");
    Assert(richType.Methods!.Any(m => m.Name == "Focus") &&
           richType.Methods!.Any(m => m.Name == "ToString"),
        "inherited methods catalogued");
    Assert(richType.Fields!.Any(f => f.Name == "MaxValue" &&
               f.IsConstant && f.ConstantValueText == "100"),
        "const field with value");
    Assert(richType.Fields!.Any(f => f.Name == "Kind" && f.IsReadOnly),
        "readonly field catalogued");
    Assert(richType.Constructors!.Count >= 1,
        "constructors catalogued");

    // Nested + generic + component types.
    var nested = richCatalog.FindType("Acme.Rich.RichGauge+NestedGauge");
    Assert(nested is not null && nested.IsDesignable,
        "nested public control catalogued and designable");
    var genericType = richCatalog.Types.First(t =>
        t.Name.StartsWith("GenericGauge"));
    Assert(genericType.IsGeneric && !genericType.IsDesignable &&
           genericType.IsControl,
        "open generic catalogued, not placeable");
    var component = richCatalog.FindType("Acme.Rich.RichComponent")!;
    Assert(component.IsComponent && !component.IsControl &&
           component.Properties.Any(p => p.Name == "Site") &&
           component.Events.Contains("Disposed"),
        "component with inherited Component surface");
});

Check("custom full: inspector rows for every property", () =>
{
    var session = DesignerSession.NewForm();
    session.CustomControls = new[] { richInfo };
    var gauge = session.AddControl(PaletteItem.ForCustom(richInfo),
        left: 240, top: 240);
    var rows = session.GetPropertyRows(gauge);
    // Every catalog property except the represented geometry/Name/
    // Dock/Anchor has a row.
    foreach (var property in richInfo.Properties)
    {
        if (property.Name is "Left" or "Top" or "Width" or "Height" or
            "Name" or "Dock" or "Anchor")
            continue;
        Assert(rows.Any(r => r.Descriptor.Name == property.Name),
            $"inspector row present: {property.Name}");
    }
    Assert(rows.Count > 100, $"inspector row count ({rows.Count})");
    var secret = rows.First(r => r.Descriptor.Name == "Secret");
    Assert(secret.Enabled && !secret.Descriptor.Browsable,
        "Browsable(false) row shown and editable");
    foreach (var name in new[] { "ReadOnlyProp", "SharedCount", "Item" })
    {
        var row = rows.First(r => r.Descriptor.Name == name);
        Assert(!row.Enabled && row.Descriptor.ReadOnly,
            $"{name} row shown disabled (set in code)");
    }
    AssertThrows<FormatException>(
        () => session.SetPropertyFromText(gauge, "ReadOnlyProp", "x"),
        "read-only edit rejected with reason");
    var value = rows.First(r => r.Descriptor.Name == "Value");
    Assert(value.Descriptor.EffectiveCategory == "Gauge" &&
           value.Text == "42" && !value.IsSet,
        "category + DefaultValue shown unset");
    var style = rows.First(r => r.Descriptor.Name == "Style");
    Assert(style.Descriptor.ChoiceValues is [0, 5, -2],
        "enum row carries actual values");
    var events = session.GetEventRows(gauge);
    var gaugeChanged = events.First(e =>
        e.Descriptor.Name == "GaugeChanged");
    Assert(gaugeChanged.Descriptor.IsDefault,
        "DefaultEvent marked as double-click default");
    Assert(gaugeChanged.Descriptor.Parameters ==
           "sender As Object, e As Object",
        "event stub signature: " + gaugeChanged.Descriptor.Parameters);
    var handler = session.EnsureHandler(gauge, "GaugeChanged");
    Assert(session.Document.Code.Contains(
               "Private Sub " + handler +
               "(sender As Object, e As Object)"),
        "handler stub carries the delegate signature");
});

Check("custom full: serialization round-trip of all feasible types", () =>
{
    var session = DesignerSession.NewForm();
    session.CustomControls = new[] { richInfo };
    var gauge = session.AddControl(PaletteItem.ForCustom(richInfo),
        left: 240, top: 240);
    void Set(string name, string text) =>
        session.SetPropertyFromText(gauge, name, text);

    Set("Value", "7");
    Set("Style", "Round");
    Set("Flags", "Border, Labels");
    Set("Accent", "#80FF0000");
    Set("When", "2026-01-02 03:04:05");
    Set("Maybe", "(none)");
    Set("Names", "alpha\nbeta,gamma");
    Set("Scores", "1\n2\n3");
    Set("Tags", "one\ntwo");
    Set("Offset", "10, 20");
    Set("InnerPadding", "1, 2, 3, 4");
    Set("Id", "{11111111-2222-3333-4444-555555555555}");
    Set("Span", "01:30:00");
    Set("Big", "9223372036854775807");
    Set("Money", "1234.5678");
    Set("Ratio", "0.125");
    Set("Mark", "Q");
    Set("Secret", "hidden-but-set");
    Set("Index", "3");
    Set("Limit", "1, 9");
    Set("ContentItems", "x\ny");
    Set("HeaderFont", "Consolas, 12, Bold");
    Set("Text", "\"\""); // explicit empty string

    var text = session.SaveToString();
    Assert(text.Contains("Style") && gauge.GetInt("Style") == 5,
        "enum stored as actual value 5");
    Assert(gauge.GetInt("Flags") == 9, "flags stored combined (1|8)");
    Assert(gauge.GetString("Accent") == "#80FF0000",
        "alpha color stored as #AARRGGBB");
    Assert(gauge.GetProperty("Maybe")!.Value is FrmValue.Raw,
        "nullable Nothing stored as Nothing token");
    Assert(text.Contains("BeginProperty HeaderFont"),
        "font block under its own property name");
    Assert(text.Contains("VB7Index"),
        "custom Index stored as VB7Index (array Index untouched)");
    Assert(gauge.GetProperty("Big")!.Value is FrmValue.Number big &&
           big.SourceText == "9223372036854775807",
        "Int64 exact digits preserved");
    Assert(CustomValueCodec.DecodeCollectionItems(
               gauge.GetProperty("Names")!.Value) is
           ["alpha", "beta,gamma"],
        "string collection items with commas survive");

    // Round-trip: reparse, reattach catalog, rows show same values.
    var reopened = DesignerSession.FromSource(text);
    reopened.CustomControls = new[] { richInfo };
    var gauge2 = reopened.Document.AllControls()
        .First(c => c.Name == gauge.Name);
    string RowText(string name) => reopened.GetPropertyRows(gauge2)
        .First(r => r.Descriptor.Name == name).Text;
    Assert(RowText("Style") == "5 - Round", "enum row round-trips");
    Assert(RowText("Flags") == "9 - Border, Labels",
        "flags row round-trips");
    Assert(RowText("Accent") == "#80FF0000", "alpha color round-trips");
    Assert(RowText("Maybe") == "(none)", "Nothing round-trips");
    Assert(RowText("Names") == "alpha\nbeta,gamma",
        "collection round-trips");
    Assert(RowText("Offset") == "10, 20", "Point round-trips");
    Assert(RowText("HeaderFont") == "Consolas, 12, Bold",
        "HeaderFont block round-trips");
    Assert(RowText("Big") == "9223372036854775807",
        "Int64 round-trips exactly");
    Assert(RowText("Limit") == "1, 9",
        "complex TypeConverter string round-trips");
    Assert(RowText("Text") == "\"\"", "empty string round-trips");
    Assert(FrmSerializer.Serialize(FrmParser.Parse(text)) == text,
        ".frm byte-stable with all encodings");

    // Named color + reset-to-default.
    Set("Accent", "Red");
    Assert(gauge.GetString("Accent") == "Red",
        "named color stored by name");
    Set("Value", "");
    Assert(gauge.GetProperty("Value") is null,
        "empty text resets to default (line removed)");
    Set("Names", "[]");
    Assert(CustomValueCodec.DecodeCollectionItems(
               gauge.GetProperty("Names")!.Value) is { Count: 0 },
        "[] stores an empty collection");
});

Check("custom full: codec C# literals for codegen", () =>
{
    string Literal(string name, string inspectorText)
    {
        var property = richInfo.FindProperty(name)!;
        var value = CustomValueCodec.ParseInspectorText(
            property, inspectorText, out _);
        return CustomValueCodec.CSharpLiteral(property, value)!;
    }
    Assert(Literal("Style", "Round") ==
           "Acme.Rich.GaugeStyle.Round", "enum named literal");
    Assert(Literal("Flags", "Border, Labels") ==
           "Acme.Rich.GaugeFlags.Border | Acme.Rich.GaugeFlags.Labels",
        "flags literal");
    Assert(Literal("Accent", "#80FF0000").Contains("FromArgb"),
        "alpha color literal");
    Assert(Literal("Accent", "Red").Contains("FromName(\"Red\")"),
        "named color literal");
    Assert(Literal("When", "2026-01-02").Contains("DateTime.Parse"),
        "DateTime literal");
    Assert(Literal("Maybe", "(none)") == "null", "Nothing literal");
    Assert(Literal("Names", "a\nb") ==
           "new System.String[] { \"a\", \"b\" }", "string[] literal");
    Assert(Literal("Scores", "1\n2").Contains(
               "List<System.Int32> { 1, 2 }"), "List<int> literal");
    Assert(Literal("Offset", "10, 20") ==
           "new System.Drawing.Point(10, 20)", "Point literal");
    Assert(Literal("InnerPadding", "1, 2, 3, 4") ==
           "new System.Windows.Forms.Padding(1, 2, 3, 4)",
        "Padding literal");
    Assert(Literal("Big", "9223372036854775807") ==
           "9223372036854775807L", "Int64 literal");
    Assert(Literal("Money", "1.5") == "1.5M", "decimal literal");
    Assert(Literal("Mark", "Q") == "'Q'", "char literal");
    var limit = Literal("Limit", "1, 9");
    Assert(limit.Contains("ThresholdConverter") &&
           limit.Contains("ConvertFromInvariantString(\"1, 9\")"),
        "complex literal via its TypeConverter: " + limit);
    Assert(CustomValueCodec.CSharpTypeName(
               "System.Collections.Generic.List[System.String]") ==
           "System.Collections.Generic.List<System.String>",
        "generic C# type spelling");
});

// ---- toolbox icons (2026-12-13) ---------------------------------------
// Every Toolbox row shows its own icon before the text: built-in
// vector glyphs, the original ToolboxBitmap/OCX icon for
// reference-loaded controls, or a generated initials tile.

Check("toolbox icons: every built-in item resolves to a glyph", () =>
{
    var ids = new HashSet<string>();
    foreach (var item in ControlCatalog.Palette)
    {
        var descriptor = ToolboxIcons.For(item);
        Assert(descriptor.Kind == ToolboxIconKind.BuiltIn,
            item.TypeName + " is built-in, got " + descriptor.Kind);
        Assert(descriptor.Id.Length > 0 &&
               descriptor.Initials.Length > 0,
            item.TypeName + " has id + fallback initials");
        Assert(ids.Add(descriptor.Id),
            "glyph id unique: " + descriptor.Id);
    }
    Assert(ToolboxIcons.BuiltInIconIds.Count ==
           ControlCatalog.Palette.Count,
        "one glyph per built-in palette item (" +
        ToolboxIcons.BuiltInIconIds.Count + " vs " +
        ControlCatalog.Palette.Count + ")");
    // Dialogs get the circle fallback shape, controls rounded.
    var dialog = ControlCatalog.Palette.First(
        p => p.Group == ControlCatalog.DialogsGroup);
    Assert(ToolboxIcons.For(dialog).Shape ==
           ToolboxIconShape.Circle, "dialog fallback shape circle");
});

Check("toolbox icons: DPI pixel sizes are exact, never scaled", () =>
{
    Assert(ToolboxIcons.PixelSize(1.0) == 16, "100% -> 16px");
    Assert(ToolboxIcons.PixelSize(1.25) == 20, "125% -> 20px");
    Assert(ToolboxIcons.PixelSize(1.5) == 24, "150% -> 24px");
    Assert(ToolboxIcons.PixelSize(2.0) == 32, "200% -> 32px");
    Assert(ToolboxIcons.PixelSize(0.5) == 16, "below 100% clamps");
});

Check("toolbox icons: generated fallback for custom/OCX", () =>
{
    Assert(ToolboxIcons.InitialsFor("fpSpread") == "FS",
        "fpSpread initials");
    Assert(ToolboxIcons.InitialsFor("MSFlexGrid") == "MS",
        "MSFlexGrid initials");
    Assert(ToolboxIcons.InitialsFor("Gauge") == "Ga",
        "Gauge initials");
    Assert(ToolboxIcons.InitialsFor("TreeView") == "TV",
        "TreeView initials");
    Assert(ToolboxIcons.AccentFor("Acme.Gauge") ==
           ToolboxIcons.AccentFor("Acme.Gauge"),
        "accent deterministic");

    var custom = ToolboxIcons.For(PaletteItem.ForCustom(
        new CustomControlInfo("AcmeControls", "Acme.Controls.Gauge",
            true, Array.Empty<CustomPropertyInfo>(),
            Array.Empty<string>(),
            AssemblyPath: "AcmeControls.dll")));
    Assert(custom.Kind == ToolboxIconKind.Generated &&
           custom.Shape == ToolboxIconShape.RoundedSquare &&
           custom.Initials == "Ga",
        "custom without bitmap -> generated tile");

    var ocxNoPath = ToolboxIcons.For(
        PaletteItem.ForOcx("fpSpread"));
    Assert(ocxNoPath.Kind == ToolboxIconKind.Generated &&
           ocxNoPath.Shape == ToolboxIconShape.Diamond &&
           ocxNoPath.Initials == "FS",
        "OCX without path -> generated diamond");
    var ocxPath = ToolboxIcons.For(
        PaletteItem.ForOcx("fpSpread", @"C:\OCX\fpSpread.ocx"));
    Assert(ocxPath.Kind == ToolboxIconKind.Extracted &&
           ocxPath.OcxPath is not null &&
           ocxPath.Initials == "FS",
        "OCX with path -> extracted, fallback kept");
});

Check("toolbox icons: search filter keeps items and icons", () =>
{
    var custom = new[] { PaletteItem.ForOcx("fpSpread") };
    var all = ControlCatalog.OrderedPaletteItems(custom);
    Assert(ControlCatalog.FilterPaletteItems(all, "").Count ==
           all.Count, "empty query keeps everything");
    var tree = ControlCatalog.FilterPaletteItems(all, "tree");
    Assert(tree.Count == 1 &&
           tree[0].DisplayName == "TreeView" &&
           ToolboxIcons.For(tree[0]).Kind ==
               ToolboxIconKind.BuiltIn,
        "filter by name keeps built-in icon");
    var spread = ControlCatalog.FilterPaletteItems(all, "SPREAD");
    Assert(spread.Count == 1 &&
           ToolboxIcons.For(spread[0]).Shape ==
               ToolboxIconShape.Diamond,
        "filter is case-insensitive, custom icon kept");
    Assert(ControlCatalog.FilterPaletteItems(all, "zzzz").Count ==
           0, "no match -> empty");
    Assert(ControlCatalog.FilterPaletteItems(all, "dialogs")
               .Count == 5, "filter by group");
});

static byte[] TestBmp16()
{
    // Minimal 16x16 24bpp BMP (the classic toolbox bitmap).
    var pixels = new byte[16 * 16 * 3];
    for (var i = 0; i < pixels.Length; i++) pixels[i] = 0x40;
    using var stream = new MemoryStream();
    void U16(int v) =>
        stream.Write(BitConverter.GetBytes((ushort)v));
    void U32(int v) => stream.Write(BitConverter.GetBytes(v));
    stream.WriteByte((byte)'B');
    stream.WriteByte((byte)'M');
    U32(54 + pixels.Length);
    U32(0);
    U32(54);
    U32(40);
    U32(16);
    U32(16);
    U16(1);
    U16(24);
    U32(0);
    U32(pixels.Length);
    U32(0); U32(0); U32(0); U32(0);
    stream.Write(pixels);
    return stream.ToArray();
}

Check("toolbox icons: ToolboxBitmapAttribute extracted from assembly",
    () =>
{
    var dir = Directory.CreateDirectory(Path.Combine(
        Path.GetTempPath(),
        "vb7-icons-" + Guid.NewGuid().ToString("N"))).FullName;
    try
    {
        var bmp = TestBmp16();
        var source = """
            using System.Drawing;
            using System.Windows.Forms;
            namespace Acme.Controls
            {
                [ToolboxBitmap(typeof(Gauge), "Gauge.bmp")]
                public class Gauge : Control { }
                [ToolboxBitmap(typeof(Dial))]
                public class Dial : Control { }
                public class DerivedGauge : Gauge { }
                [ToolboxBitmap("filegauge.bmp")]
                public class FileGauge : Control { }
                public class Plain : Control { }
            }
            """;
        var references = ((string)AppContext.GetData(
                "TRUSTED_PLATFORM_ASSEMBLIES")!)
            .Split(Path.PathSeparator)
            .Select(p => (Microsoft.CodeAnalysis.MetadataReference)
                Microsoft.CodeAnalysis.MetadataReference
                    .CreateFromFile(p))
            .ToList();
        var refDir = VbCompiler.FindWindowsDesktopRefDir()
            ?? throw new InvalidOperationException(
                "WindowsDesktop ref pack not found");
        foreach (var dll in Directory.GetFiles(refDir, "*.dll"))
            references.Add(Microsoft.CodeAnalysis.MetadataReference
                .CreateFromFile(dll));
        var compilation = Microsoft.CodeAnalysis.CSharp
            .CSharpCompilation.Create("IconControls",
                new[] { Microsoft.CodeAnalysis.CSharp
                    .CSharpSyntaxTree.ParseText(source) },
                references,
                new Microsoft.CodeAnalysis.CSharp
                    .CSharpCompilationOptions(
                        Microsoft.CodeAnalysis.OutputKind
                            .DynamicallyLinkedLibrary));
        var path = Path.Combine(dir, "IconControls.dll");
        var resources = new[]
        {
            new Microsoft.CodeAnalysis.ResourceDescription(
                "Acme.Controls.Gauge.bmp",
                () => new MemoryStream(bmp), isPublic: true),
            new Microsoft.CodeAnalysis.ResourceDescription(
                "Acme.Controls.Dial.bmp",
                () => new MemoryStream(bmp), isPublic: true),
        };
        using (var stream = File.Create(path))
        {
            var emit = compilation.Emit(stream,
                manifestResources: resources);
            Assert(emit.Success, "fixture assembly emits: " +
                string.Join("; ", emit.Diagnostics
                    .Where(d => d.Severity ==
                        Microsoft.CodeAnalysis.DiagnosticSeverity
                            .Error)
                    .Select(d => d.ToString())));
        }

        var catalog = AssemblyCatalog.Read(path);
        var gauge = catalog.FindType("Acme.Controls.Gauge")!;
        Assert(gauge.ToolboxBitmapResources is { Count: > 0 } &&
               gauge.ToolboxBitmapResources[0] ==
                   "Acme.Controls.Gauge.bmp",
            "(Type, name) candidate is namespace + name: " +
            string.Join(",", gauge.ToolboxBitmapResources ??
                             Array.Empty<string>()));
        var dial = catalog.FindType("Acme.Controls.Dial")!;
        Assert(dial.ToolboxBitmapResources?[0] ==
               "Acme.Controls.Dial.bmp",
            "(Type) candidate is FullName + .bmp");
        var derived = catalog.FindType(
            "Acme.Controls.DerivedGauge")!;
        Assert(derived.ToolboxBitmapResources?[0] ==
               "Acme.Controls.Gauge.bmp",
            "derived control inherits base toolbox bitmap");
        var fileGauge = catalog.FindType(
            "Acme.Controls.FileGauge")!;
        Assert(fileGauge.ToolboxBitmapFile == "filegauge.bmp" &&
               fileGauge.ToolboxBitmapResources is null,
            "(string) form is an image file");
        var plain = catalog.FindType("Acme.Controls.Plain")!;
        Assert(plain.ToolboxBitmapResources is null &&
               plain.ToolboxBitmapFile is null,
            "no attribute -> no bitmap (generated tile)");

        var extracted = ToolboxBitmap.FromAssembly(path,
            gauge.ToolboxBitmapResources);
        Assert(extracted is not null &&
               extracted.Format == ToolboxImageFormat.Bmp &&
               extracted.Bytes.SequenceEqual(bmp),
            "manifest bitmap extracted byte-identical");
        Assert(ToolboxBitmap.ExtractManifestResource(path,
                   "Acme.Controls.Missing.bmp") is null,
            "missing resource -> null, not a crash");
        Assert(ToolboxBitmap.FromAssembly(path,
                   new[] { "Acme.Controls.Missing.bmp" }) is null,
            "no candidate exists -> null (generated fallback)");

        var descriptor = ToolboxIcons.For(PaletteItem.ForCustom(
            catalog.ToCustomControlInfo("Acme.Controls.Gauge")!));
        Assert(descriptor.Kind == ToolboxIconKind.Extracted &&
               descriptor.AssemblyPath == path,
            "palette item resolves to extracted icon");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("toolbox icons: OCX PE icon/bitmap resources extracted", () =>
{
    // Icon: stamp the VB7 default icon into a PE, extract it back
    // as .ico (the OCX RT_GROUP_ICON/RT_ICON path).
    var pe = VbCompiler.CreateAppHost("fake.dll");
    var stamped = PeVersionResource.Stamp(pe, new VersionInfo(),
        "fake.ocx", "fake", DefaultIcon.Bytes);
    var ico = PeVersionResource.TryExtractIconIco(stamped);
    Assert(ico is not null, "icon group extracted");
    var parsed = IcoFile.Parse(ico!, "extracted");
    var original = IcoFile.Parse(DefaultIcon.Bytes, "default");
    Assert(parsed.Entries.Count == original.Entries.Count &&
           parsed.SizeList == original.SizeList,
        "extracted .ico carries every size: " + parsed.SizeList);
    var fromPe = ToolboxBitmap.FromPeBytes(stamped, "fake.ocx");
    Assert(fromPe is not null &&
           fromPe.Format == ToolboxImageFormat.Ico,
        "PE toolbox image prefers the icon");
    Assert(PeVersionResource.TryExtractIconIco(pe) is null,
        "PE without icon resources -> null");
    Assert(PeVersionResource.TryExtractBitmapBmp(stamped) is null,
        "PE without bitmap resources -> null");

    // Bitmap: emit a PE carrying an RT_BITMAP win32 resource
    // (the other classic OCX toolbox-bitmap form).
    var dib = TestBmp16()[14..]; // DIB = BMP minus file header
    using var res = new MemoryStream();
    void ResU32(int v) => res.Write(BitConverter.GetBytes(v));
    void ResU16(int v) =>
        res.Write(BitConverter.GetBytes((ushort)v));
    // Leading empty entry (32 bytes).
    ResU32(0); ResU32(32);
    for (var i = 0; i < 6; i++) ResU32(0);
    // RT_BITMAP (type 2), id 1, neutral language.
    ResU32(dib.Length);
    ResU32(32);
    ResU16(0xFFFF); ResU16(2);      // type
    ResU16(0xFFFF); ResU16(1);      // name
    ResU32(0);                      // data version
    ResU16(0x1010);                 // memory flags
    ResU16(0);                      // language
    ResU32(0);                      // version
    ResU32(0);                      // characteristics
    res.Write(dib);
    while (res.Length % 4 != 0) res.WriteByte(0);
    res.Position = 0;

    var references = ((string)AppContext.GetData(
            "TRUSTED_PLATFORM_ASSEMBLIES")!)
        .Split(Path.PathSeparator)
        .Select(p => (Microsoft.CodeAnalysis.MetadataReference)
            Microsoft.CodeAnalysis.MetadataReference
                .CreateFromFile(p))
        .ToList();
    var compilation = Microsoft.CodeAnalysis.CSharp
        .CSharpCompilation.Create("BitmapOcx",
            new[] { Microsoft.CodeAnalysis.CSharp.CSharpSyntaxTree
                .ParseText("public class X { }") },
            references,
            new Microsoft.CodeAnalysis.CSharp
                .CSharpCompilationOptions(
                    Microsoft.CodeAnalysis.OutputKind
                        .DynamicallyLinkedLibrary));
    using var peStream = new MemoryStream();
    var emit = compilation.Emit(peStream, win32Resources: res);
    Assert(emit.Success, "bitmap PE emits: " + string.Join("; ",
        emit.Diagnostics
            .Where(d => d.Severity ==
                Microsoft.CodeAnalysis.DiagnosticSeverity.Error)
            .Select(d => d.ToString())));
    var bmp = PeVersionResource.TryExtractBitmapBmp(
        peStream.ToArray());
    Assert(bmp is not null &&
           ToolboxBitmap.Sniff(bmp) == ToolboxImageFormat.Bmp &&
           bmp.Length == 14 + dib.Length &&
           BitConverter.ToInt32(bmp, 10) == 54,
        "RT_BITMAP extracted as .bmp with pixel offset 54");
    var fromBitmapPe = ToolboxBitmap.FromPeBytes(
        peStream.ToArray(), "bitmap.ocx");
    Assert(fromBitmapPe is not null &&
           fromBitmapPe.Format == ToolboxImageFormat.Bmp,
        "bitmap-only PE toolbox image is the bitmap");
});


// ---- OCX drag-move: foreign child window mouse routing ----------
// 2026-12-14 Windows test: fpSpread hosted for real and resized,
// but mouse-dragging to move it did nothing — the OCX's own child
// window ate every mouse message, so the canvas handlers wired to
// the VbAxHost wrapper never fired. The canvas now intercepts
// foreign-child messages via a message filter; the routing policy
// + gesture machine are core logic, verified here.
Check("mouse routing: foreign child intercepted, rest passes", () =>
{
    // Foreign child window (real OCX window inside the host):
    // designer owns the mouse, originals are swallowed.
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.LeftDown,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: false) ==
        DesignerMouseAction.DesignerGesture, "OCX left-down starts gesture");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.Move,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: true) ==
        DesignerMouseAction.DesignerGesture, "OCX move tracks drag");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.Move,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: false) ==
        DesignerMouseAction.DesignerGesture, "OCX move is designer hover");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.LeftUp,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: true) ==
        DesignerMouseAction.DesignerGesture, "OCX left-up finishes drag");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.LeftUp,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: false) ==
        DesignerMouseAction.Swallow, "paired OCX left-up swallowed");
    Assert(CanvasMouseRouting.Decide(
        DesignerMouseMessage.LeftDoubleClick,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: false) ==
        DesignerMouseAction.DesignerDoubleClick,
        "OCX double-click opens handler");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.RightDown,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: false) ==
        DesignerMouseAction.DesignerContextMenu,
        "OCX right-down is designer context menu");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.ContextMenu,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: false) ==
        DesignerMouseAction.DesignerContextMenu,
        "OCX context-menu message intercepted");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.RightUp,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: false) ==
        DesignerMouseAction.Swallow, "OCX right-up swallowed");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.Wheel,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: false) ==
        DesignerMouseAction.Swallow, "OCX wheel inert at design time");
    // WM_SETCURSOR is designer-owned over designed controls:
    // answering it is what stops an OCX restoring its own
    // cursor over the move cross (per-OCX cross difference).
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.SetCursor,
        DesignerMouseTarget.ForeignChildWindow, gestureActive: false) ==
        DesignerMouseAction.DesignerCursor,
        "OCX set-cursor answered by designer");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.SetCursor,
        DesignerMouseTarget.DesignedVisual, gestureActive: false) ==
        DesignerMouseAction.DesignerCursor,
        "visual set-cursor answered by designer");
    // Geometric area ownership: same decisions whatever window
    // the message was aimed at (non-descendant OCX window,
    // windowless site, transparent part).
    foreach (var (message, expected) in new[]
    {
        (DesignerMouseMessage.LeftDown,
            DesignerMouseAction.DesignerGesture),
        (DesignerMouseMessage.Move,
            DesignerMouseAction.DesignerGesture),
        (DesignerMouseMessage.LeftUp,
            DesignerMouseAction.Swallow),
        (DesignerMouseMessage.LeftDoubleClick,
            DesignerMouseAction.DesignerDoubleClick),
        (DesignerMouseMessage.RightDown,
            DesignerMouseAction.DesignerContextMenu),
        (DesignerMouseMessage.ContextMenu,
            DesignerMouseAction.DesignerContextMenu),
        (DesignerMouseMessage.RightUp,
            DesignerMouseAction.Swallow),
        (DesignerMouseMessage.Wheel,
            DesignerMouseAction.Swallow),
        (DesignerMouseMessage.SetCursor,
            DesignerMouseAction.DesignerCursor),
    })
        Assert(CanvasMouseRouting.Decide(message,
            DesignerMouseTarget.DesignedControlArea,
            gestureActive: false) == expected,
            $"area {message} routed to designer");
    // Idle, everything else passes through: the designed visual
    // itself (mouse messages keep their handler path, no
    // double-fire; only its cursor is designer-owned),
    // designer surfaces/adornments, outside canvas.
    foreach (var message in Enum.GetValues<DesignerMouseMessage>())
        Assert(CanvasMouseRouting.Decide(message,
            DesignerMouseTarget.DesignedVisual,
            gestureActive: false) ==
            (message == DesignerMouseMessage.SetCursor
                ? DesignerMouseAction.DesignerCursor
                : DesignerMouseAction.PassThrough),
            $"idle {message} to designed visual");
    foreach (var target in new[]
    {
        DesignerMouseTarget.CanvasSurface,
        DesignerMouseTarget.Adornment,
        DesignerMouseTarget.OutsideCanvas,
    })
    foreach (var message in Enum.GetValues<DesignerMouseMessage>())
        Assert(CanvasMouseRouting.Decide(message, target,
            gestureActive: false) == DesignerMouseAction.PassThrough,
            $"idle {message} to {target} passes through");

    // Gesture running (2026-12-14 retest: OCX drag felt odd next
    // to standard controls): the designer owns the mouse for
    // every kind — move/up route to the gesture whatever window
    // they were aimed at (capture semantics, mouse may leave the
    // control), other buttons are swallowed so nothing else
    // starts mid-gesture.
    foreach (var target in Enum.GetValues<DesignerMouseTarget>())
    {
        Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.Move,
            target, gestureActive: true) ==
            DesignerMouseAction.DesignerGesture,
            $"gesture move to {target} tracked by designer");
        Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.LeftUp,
            target, gestureActive: true) ==
            DesignerMouseAction.DesignerGesture,
            $"gesture up to {target} finishes designer gesture");
        Assert(CanvasMouseRouting.Decide(
            DesignerMouseMessage.SetCursor, target,
            gestureActive: true) ==
            DesignerMouseAction.DesignerCursor,
            $"gesture set-cursor to {target} stays designer-locked");
        foreach (var message in new[]
        {
            DesignerMouseMessage.LeftDown,
            DesignerMouseMessage.LeftDoubleClick,
            DesignerMouseMessage.RightDown,
            DesignerMouseMessage.RightUp,
            DesignerMouseMessage.Wheel,
            DesignerMouseMessage.ContextMenu,
        })
            Assert(CanvasMouseRouting.Decide(message, target,
                gestureActive: true) == DesignerMouseAction.Swallow,
                $"gesture {message} to {target} swallowed");
    }
});

Check("OCX-hosted drag: down-move-up moves, click/Esc do not", () =>
{
    // Mirror DesignCanvas with every message arriving from the
    // OCX's foreign child window (routing = DesignerGesture):
    // down begins the move gesture BEFORE selecting, moves apply
    // the absolute delta from gesture start, up finishes.
    var session = DesignerSession.NewForm();
    session.SnapEnabled = false;
    var spread = session.AddControl(
        ControlCatalog.FindPaletteItem("PictureBox")!,
        left: 300, top: 240);
    var other = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!,
        left: 3000, top: 240);
    session.Select(session.Document.Root);
    var gesture = new CanvasGestureMachine();
    var before = session.GetBounds(spread);

    // Plain click on the OCX: selects, moves nothing.
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.LeftDown,
        DesignerMouseTarget.ForeignChildWindow, gesture.IsActive) ==
        DesignerMouseAction.DesignerGesture, "click routed to designer");
    Assert(gesture.BeginMove(100, 80, before), "move gesture begins");
    session.BeginTransaction();
    session.Select(spread);
    gesture.AnchorStartBounds(session.GetBounds(
        session.PrimarySelection!));
    var (zeroX, zeroY) = CanvasGeometry.DragDeltaTwips(
        gesture.StartPx.X, gesture.StartPx.Y, 100, 80, zoom: 1.0);
    Assert(zeroX == 0 && zeroY == 0 &&
           session.GetBounds(spread) == before,
        "clicking the OCX selects without moving it");
    Assert(gesture.Finish() == CanvasGestureKind.Move &&
           !gesture.IsActive, "click gesture finishes");
    session.EndTransaction();
    Assert(session.PrimarySelection == spread, "OCX selected by click");

    // Drag: +40px, +20px at zoom 1 = +600, +300 twips.
    Assert(gesture.BeginMove(100, 80, session.GetBounds(spread)),
        "drag gesture begins");
    session.BeginTransaction();
    var (dx, dy) = CanvasGeometry.DragDeltaTwips(
        gesture.StartPx.X, gesture.StartPx.Y, 140, 100, zoom: 1.0);
    var target = CanvasGeometry.MovedBounds(gesture.StartBounds, dx, dy);
    var current = session.GetBounds(spread);
    session.MoveSelection(target.Left - current.Left,
        target.Top - current.Top);
    // A second begin (double-click race) cannot corrupt the drag.
    Assert(!gesture.BeginMove(0, 0, before) &&
           !gesture.BeginResize("se", 0, 0, before) &&
           gesture.IsMoving, "second gesture begin rejected");
    Assert(gesture.Finish() == CanvasGestureKind.Move, "drag finishes");
    session.EndTransaction();
    Assert(session.GetBounds(spread) == new TwipRect(
        before.Left + 600, before.Top + 300,
        before.Width, before.Height),
        $"OCX dragged by exact delta (got {session.GetBounds(spread)})");
    Assert(session.GetBounds(other).Left == 3000,
        "unselected sibling untouched");

    // Esc mid-drag restores the exact start bounds, no undo step.
    var dragged = session.GetBounds(spread);
    Assert(gesture.BeginMove(200, 200, dragged), "esc drag begins");
    session.BeginTransaction();
    session.MoveSelection(450, 450);
    Assert(session.GetBounds(spread) != dragged, "esc drag moved first");
    Assert(gesture.Cancel() == CanvasGestureKind.Move &&
           !gesture.IsActive, "esc cancels gesture");
    session.SetBounds(spread, dragged.Left, dragged.Top,
        dragged.Width, dragged.Height, snap: false);
    session.CancelTransaction();
    Assert(session.GetBounds(spread) == dragged,
        "esc restores pre-drag bounds exactly");

    // Multi-select drag through the OCX moves the whole selection.
    session.Select(spread);
    session.Select(other, additive: true);
    var spreadBefore = session.GetBounds(spread);
    var otherBefore = session.GetBounds(other);
    Assert(gesture.BeginMove(50, 50,
        session.GetBounds(session.PrimarySelection!)),
        "multi drag begins");
    session.BeginTransaction();
    var (mdx, mdy) = CanvasGeometry.DragDeltaTwips(
        gesture.StartPx.X, gesture.StartPx.Y, 60, 44, zoom: 2.0);
    var mTarget = CanvasGeometry.MovedBounds(
        gesture.StartBounds, mdx, mdy);
    var mCurrent = session.GetBounds(session.PrimarySelection!);
    session.MoveSelection(mTarget.Left - mCurrent.Left,
        mTarget.Top - mCurrent.Top);
    gesture.Finish();
    session.EndTransaction();
    Assert(session.GetBounds(spread).Left ==
           spreadBefore.Left + mdx &&
           session.GetBounds(other).Left == otherBefore.Left + mdx &&
           session.GetBounds(spread).Top == spreadBefore.Top + mdy,
        "multi-selection follows OCX drag at 200% zoom");
});


Check("gesture equivalence: standard vs OCX-hosted drag", () =>
{
    // Same down/move/up script through both delivery paths —
    // standard control (messages to the designed visual) and
    // OCX-hosted (down to the foreign child window, then moves
    // aimed wherever capture/adornments/the moving OCX window
    // put them). Final bounds must be identical: click selects
    // without moving, drag moves exactly, Esc restores.
    static TwipRect RunScript(DesignerMouseTarget downTarget,
        DesignerMouseTarget[] moveTargets, bool esc)
    {
        var session = DesignerSession.NewForm();
        session.SnapEnabled = false;
        var control = session.AddControl(
            ControlCatalog.FindPaletteItem("PictureBox")!,
            left: 300, top: 240);
        session.Select(session.Document.Root);
        var gesture = new CanvasGestureMachine();
        var before = session.GetBounds(control);

        // Click: down + up at the same point. The down reaches
        // the same gesture-begin either way: standard controls
        // through their own handler (PassThrough), OCX through
        // foreign-child interception (DesignerGesture).
        Assert(CanvasMouseRouting.Decide(
            DesignerMouseMessage.LeftDown, downTarget,
            gesture.IsActive) ==
            (downTarget == DesignerMouseTarget.ForeignChildWindow
                ? DesignerMouseAction.DesignerGesture
                : DesignerMouseAction.PassThrough), "down routed");
        Assert(gesture.BeginMove(100, 80, before), "click begins");
        session.BeginTransaction();
        session.Select(control);
        gesture.AnchorStartBounds(session.GetBounds(
            session.PrimarySelection!));
        Assert(CanvasMouseRouting.Decide(
            DesignerMouseMessage.LeftUp, moveTargets[0],
            gesture.IsActive) ==
            DesignerMouseAction.DesignerGesture, "click up routed");
        gesture.Finish();
        session.EndTransaction();
        Assert(session.GetBounds(control) == before,
            "click selects without moving");

        // Drag +40/+20 px, moves delivered to varying targets.
        Assert(gesture.BeginMove(100, 80, before), "drag begins");
        session.BeginTransaction();
        var points = new[] { (115, 88), (130, 95), (140, 100) };
        for (var i = 0; i < points.Length; i++)
        {
            Assert(CanvasMouseRouting.Decide(
                DesignerMouseMessage.Move, moveTargets[i],
                gesture.IsActive) ==
                DesignerMouseAction.DesignerGesture,
                $"move {i} to {moveTargets[i]} tracked");
            var (dx, dy) = CanvasGeometry.DragDeltaTwips(
                gesture.StartPx.X, gesture.StartPx.Y,
                points[i].Item1, points[i].Item2, zoom: 1.0);
            var target = CanvasGeometry.MovedBounds(
                gesture.StartBounds, dx, dy);
            var current = session.GetBounds(control);
            session.MoveSelection(target.Left - current.Left,
                target.Top - current.Top);
        }
        if (esc)
        {
            Assert(gesture.Cancel() == CanvasGestureKind.Move,
                "esc cancels");
            session.SetBounds(control, before.Left, before.Top,
                before.Width, before.Height, snap: false);
            session.CancelTransaction();
        }
        else
        {
            Assert(CanvasMouseRouting.Decide(
                DesignerMouseMessage.LeftUp, moveTargets[^1],
                gesture.IsActive) ==
                DesignerMouseAction.DesignerGesture, "drag up routed");
            gesture.Finish();
            session.EndTransaction();
        }
        return session.GetBounds(control);
    }

    var standard = RunScript(DesignerMouseTarget.DesignedVisual,
        new[]
        {
            DesignerMouseTarget.DesignedVisual,
            DesignerMouseTarget.DesignedVisual,
            DesignerMouseTarget.DesignedVisual,
        }, esc: false);
    var ocx = RunScript(DesignerMouseTarget.ForeignChildWindow,
        new[]
        {
            DesignerMouseTarget.ForeignChildWindow,
            DesignerMouseTarget.Adornment,
            DesignerMouseTarget.OutsideCanvas,
        }, esc: false);
    Assert(standard == ocx &&
           standard == new TwipRect(900, 540,
               standard.Width, standard.Height),
        $"standard and OCX drags land identically ({standard} vs {ocx})");
    var standardEsc = RunScript(DesignerMouseTarget.DesignedVisual,
        new[]
        {
            DesignerMouseTarget.DesignedVisual,
            DesignerMouseTarget.DesignedVisual,
            DesignerMouseTarget.DesignedVisual,
        }, esc: true);
    var ocxEsc = RunScript(DesignerMouseTarget.ForeignChildWindow,
        new[]
        {
            DesignerMouseTarget.ForeignChildWindow,
            DesignerMouseTarget.CanvasSurface,
            DesignerMouseTarget.ForeignChildWindow,
        }, esc: true);
    Assert(standardEsc == ocxEsc &&
           standardEsc.Left == 300 && standardEsc.Top == 240,
        "Esc restores both paths to the exact start");
});

Check("move affordance uniform: kind x shape x selection", () =>
{
    // 2026-12-14 Windows retest: some OCXs showed the move
    // cross and dragged, others did neither. The affordance
    // must depend only on movability + resize band — never on
    // control kind, window shape, or selection state.
    foreach (var kind in new[]
    {
        DesignerControlKind.Standard,
        DesignerControlKind.Custom,
        DesignerControlKind.Ocx,
        DesignerControlKind.NonVisual,
    })
    foreach (var shape in Enum.GetValues<DesignerWindowShape>())
    foreach (var selected in new[] { false, true })
    {
        Assert(CanvasMouseRouting.HoverCursor(kind, shape,
            selected, movable: true, resizeHandle: null) ==
            DesignerCursorKind.Move,
            $"{kind}/{shape}/selected={selected} interior is move");
        Assert(CanvasMouseRouting.HoverCursor(kind, shape,
            selected, movable: false, resizeHandle: null) ==
            DesignerCursorKind.Default,
            $"{kind}/{shape} locked/docked interior is default");
        Assert(CanvasMouseRouting.HoverCursor(kind, shape,
            selected, movable: true, resizeHandle: "se") ==
            DesignerCursorKind.ResizeNWSE,
            $"{kind}/{shape} resize band wins over move");
    }
    // Form/menu/layout-owned interiors never promise a move,
    // whatever the window shape.
    foreach (var kind in new[]
    {
        DesignerControlKind.Form,
        DesignerControlKind.Menu,
        DesignerControlKind.LayoutOwned,
    })
    foreach (var shape in Enum.GetValues<DesignerWindowShape>())
        Assert(CanvasMouseRouting.HoverCursor(kind, shape,
            selected: true, movable: true, resizeHandle: null) ==
            DesignerCursorKind.Default,
            $"{kind}/{shape} interior is not a move affordance");
    // Gesture cursor lock: move cross while moving, resize
    // shape while resizing, default for rubber-band/idle.
    Assert(CanvasMouseRouting.GestureCursor(
        CanvasGestureKind.Move, null) == DesignerCursorKind.Move,
        "move gesture locks the cross");
    Assert(CanvasMouseRouting.GestureCursor(
        CanvasGestureKind.Resize, "e") ==
        DesignerCursorKind.ResizeWE, "resize gesture locks shape");
    Assert(CanvasMouseRouting.GestureCursor(
        CanvasGestureKind.RubberBand, null) ==
        DesignerCursorKind.Default, "rubber-band cursor default");

    // Geometric owner choice: deepest wins (child in a Frame /
    // OCX in a container), then smallest, then front-most
    // z-order among overlapping siblings — point decides, not
    // HWND ancestry, so non-descendant/windowless OCX windows
    // route to the same owner as a foreign child window.
    Assert(CanvasMouseRouting.ChooseHitCandidate(
        Array.Empty<DesignerHitCandidate>()) == -1,
        "no hit candidate, no owner");
    Assert(CanvasMouseRouting.ChooseHitCandidate(new[]
    {
        new DesignerHitCandidate(Depth: 1, Area: 10000, ZOrder: 0),
        new DesignerHitCandidate(Depth: 2, Area: 4000, ZOrder: 5),
    }) == 1, "nested control beats its container");
    Assert(CanvasMouseRouting.ChooseHitCandidate(new[]
    {
        new DesignerHitCandidate(Depth: 1, Area: 10000, ZOrder: 0),
        new DesignerHitCandidate(Depth: 1, Area: 4000, ZOrder: 5),
    }) == 1, "smaller overlapping sibling wins");
    Assert(CanvasMouseRouting.ChooseHitCandidate(new[]
    {
        new DesignerHitCandidate(Depth: 1, Area: 4000, ZOrder: 3),
        new DesignerHitCandidate(Depth: 1, Area: 4000, ZOrder: 1),
    }) == 1, "front-most overlapping sibling wins");

    // Design-time vs run-time distinction, routing level:
    // click/drag = select/move, double-click = handler,
    // right-click = designer menu (verbs/property pages are
    // the only internal-designer entry), wheel/internal
    // interaction inert. Run time has no such routing: the
    // made program's OCX is fully interactive.
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.LeftDown,
        DesignerMouseTarget.DesignedControlArea, false) ==
        DesignerMouseAction.DesignerGesture,
        "design-time click selects/moves, never OCX-internal");
    Assert(CanvasMouseRouting.Decide(
        DesignerMouseMessage.LeftDoubleClick,
        DesignerMouseTarget.DesignedControlArea, false) ==
        DesignerMouseAction.DesignerDoubleClick,
        "design-time double-click opens handler");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.RightDown,
        DesignerMouseTarget.DesignedControlArea, false) ==
        DesignerMouseAction.DesignerContextMenu,
        "design-time right-click is designer menu + verbs");
    Assert(CanvasMouseRouting.Decide(DesignerMouseMessage.Wheel,
        DesignerMouseTarget.DesignedControlArea, false) ==
        DesignerMouseAction.Swallow,
        "design-time wheel does not reach OCX internals");
});

Check("context menu lifetime: click dispatch after close", () =>
{
    // WinForms raises Closed BEFORE the clicked item's Click.
    // Disposing in Closed (the old shell code) threw
    // ObjectDisposedException on every fpSpread popup pick.
    // The lifetime defers disposal past the click dispatch.
    var picked = new DesignerContextMenuLifetime();
    Assert(picked.Closed(), "close schedules deferred disposal");
    Assert(!picked.IsDisposed,
        "strip alive after Closed, before Click dispatch");
    Assert(picked.ItemClicked(),
        "item click after close still executes the command");
    Assert(!picked.ItemClicked(), "duplicate click ignored");
    Assert(picked.DeferredDispose() && picked.IsDisposed,
        "deferred tick disposes after the command ran");
    Assert(!picked.DeferredDispose(), "disposal happens once");
    Assert(!picked.ItemClicked(), "no execution after disposal");

    // Dismissed without a pick: close, tick, disposed.
    var dismissed = new DesignerContextMenuLifetime();
    Assert(dismissed.Closed() && dismissed.DeferredDispose() &&
           dismissed.IsDisposed && !dismissed.CommandExecuted,
        "dismissed menu disposed by the tick, nothing executed");

    // Click delivered before Closed (keyboard pick): executes
    // once, disposal still deferred to the tick.
    var keyboard = new DesignerContextMenuLifetime();
    Assert(keyboard.ItemClicked() && !keyboard.IsDisposed,
        "click before close executes, strip alive");
    Assert(keyboard.Closed() && keyboard.DeferredDispose(),
        "close then tick disposes");
    Assert(!keyboard.Closed(), "second close is a no-op");
});

Check("context menu model per control kind", () =>
{
    static List<DesignerMenuCommand> Commands(
        IReadOnlyList<DesignerMenuItem> items) =>
        items.Select(i => i.Command).ToList();

    // Standard/custom: edit + z-order + lock + properties.
    foreach (var kind in new[]
    {
        DesignerMenuTargetKind.Standard,
        DesignerMenuTargetKind.Custom,
    })
    {
        var menu = DesignerContextMenu.Build(kind, 1,
            canPaste: false, locked: true, hasPropertyPages: false);
        Assert(Commands(menu).SequenceEqual(new[]
        {
            DesignerMenuCommand.Cut, DesignerMenuCommand.Copy,
            DesignerMenuCommand.Paste, DesignerMenuCommand.Delete,
            DesignerMenuCommand.Separator,
            DesignerMenuCommand.BringToFront,
            DesignerMenuCommand.SendToBack,
            DesignerMenuCommand.Separator,
            DesignerMenuCommand.Lock,
            DesignerMenuCommand.Separator,
            DesignerMenuCommand.Properties,
        }), $"{kind} menu shape");
        Assert(!menu.First(i =>
            i.Command == DesignerMenuCommand.Paste).Enabled,
            "paste disabled without designer clipboard");
        Assert(menu.First(i =>
            i.Command == DesignerMenuCommand.Lock).Checked,
            "lock checked when locked");
    }

    // OCX single: property pages + verbs before Properties.
    var verbs = new[]
    {
        new OcxVerbInfo(1, "&About", true, false),
        new OcxVerbInfo(2, "Spread &Designer...", true, false),
    };
    var ocx = DesignerContextMenu.Build(
        DesignerMenuTargetKind.Ocx, 1, canPaste: true,
        locked: false, hasPropertyPages: true, verbs);
    var ocxCommands = Commands(ocx);
    Assert(ocxCommands.Contains(
        DesignerMenuCommand.OcxPropertyPages), "OCX Properties... entry");
    Assert(ocx.Count(i =>
        i.Command == DesignerMenuCommand.OcxVerb) == 2 &&
        ocx.First(i => i.Command == DesignerMenuCommand.OcxVerb)
            .VerbId == 1, "OCX verb entries carry verb ids");
    Assert(ocxCommands.IndexOf(DesignerMenuCommand.OcxPropertyPages) <
           ocxCommands.IndexOf(DesignerMenuCommand.Properties),
        "OCX entries before inspector Properties");
    Assert(ocx.First(i =>
        i.Command == DesignerMenuCommand.Paste).Enabled,
        "paste enabled with designer clipboard");

    // OCX multi-select: no per-control OCX entries.
    var multi = DesignerContextMenu.Build(
        DesignerMenuTargetKind.Ocx, 3, canPaste: true,
        locked: false, hasPropertyPages: true, verbs);
    Assert(!Commands(multi).Contains(
        DesignerMenuCommand.OcxPropertyPages) &&
        !Commands(multi).Contains(DesignerMenuCommand.OcxVerb),
        "multi-select hides OCX entries");

    // Form: paste + properties only. Menu: no z-order/lock.
    Assert(Commands(DesignerContextMenu.Build(
        DesignerMenuTargetKind.Form, 1, true, false, false))
        .SequenceEqual(new[]
        {
            DesignerMenuCommand.Paste, DesignerMenuCommand.Separator,
            DesignerMenuCommand.Properties,
        }), "form menu shape");
    var menuKind = Commands(DesignerContextMenu.Build(
        DesignerMenuTargetKind.Menu, 1, true, false, false));
    Assert(!menuKind.Contains(DesignerMenuCommand.BringToFront) &&
           !menuKind.Contains(DesignerMenuCommand.Lock) &&
           menuKind.Contains(DesignerMenuCommand.Cut),
        "menu control menu shape");
});

Check("OCX verb mapping: menu verbs kept, actions dropped", () =>
{
    var raw = new[]
    {
        new OcxVerbRaw(-1, "Show", 0, 0),
        new OcxVerbRaw(-4, "UIActivate", 0, 2),
        new OcxVerbRaw(-7, "Properties", 0, 2),
        new OcxVerbRaw(0, "Edit", 0, 2),
        new OcxVerbRaw(1, "&About", 0, 0), // no attrib: still shown
        new OcxVerbRaw(2, "Spread Designer...", 0x2, 2), // disabled
        new OcxVerbRaw(3, "Checked Verb", 0x8, 2),
        new OcxVerbRaw(3, "Duplicate", 0, 2),
        new OcxVerbRaw(4, "", 0, 2),
        new OcxVerbRaw(5, null, 0, 2),
        new OcxVerbRaw(-8, "Unknown Action", 0, 0),
    };
    var withPages = OcxVerbMapping.Map(raw, hasPropertyPages: true);
    // -7 (the control's own designer) is kept even when
    // ISpecifyPropertyPages pages exist: fpSpread's generic
    // frame only exposes a Font page, so dropping -7 left the
    // Spread designer unreachable (2026-12-14).
    Assert(withPages.Select(v => v.VerbId)
            .SequenceEqual(new[] { -7, 0, 1, 2, 3 }),
        "verbs with property pages: " +
        string.Join(",", withPages.Select(v => v.VerbId)));
    Assert(!withPages.First(v => v.VerbId == 2).Enabled &&
           withPages.First(v => v.VerbId == 3).Checked,
        "MF_DISABLED/MF_CHECKED mapped");
    var noPages = OcxVerbMapping.Map(raw, hasPropertyPages: false);
    Assert(noPages.Select(v => v.VerbId)
            .SequenceEqual(new[] { -7, 0, 1, 2, 3 }),
        "Properties verb kept when no property pages");
});

Check("clipboard cut/copy/paste + lock through session", () =>
{
    var session = DesignerSession.NewForm();
    session.SnapEnabled = false;
    var frame = session.AddControl(
        ControlCatalog.FindPaletteItem("VB.Frame")!,
        left: 240, top: 240);
    var button = session.AddControl(
        ControlCatalog.FindPaletteItem("CommandButton")!,
        parent: frame, left: 120, top: 120);
    session.Select(button);

    var text = session.CopySelectionToText();
    Assert(text is not null &&
           DesignerSession.IsClipboardText(text) &&
           !DesignerSession.IsClipboardText("hello") &&
           !DesignerSession.IsClipboardText(null),
        "copy produces marked clipboard text");
    Assert(session.PasteFromText("hello") == 0,
        "foreign clipboard text pastes nothing");
    Assert(session.PasteFromText(text) == 1, "paste one control");
    var pasted = session.PrimarySelection!;
    Assert(pasted != button && pasted.Parent == frame &&
           pasted.Name != button.Name,
        $"pasted into same parent with fresh name ({pasted.Name})");
    Assert(session.GetBounds(pasted).Left ==
           session.GetBounds(button).Left + session.GridTwips,
        "paste offset by one grid step");

    // Cut removes; paste brings it back (fresh name again).
    session.Select(button);
    var cut = session.CutSelectionToText();
    Assert(cut is not null &&
           session.Document.AllControls().All(c => c != button),
        "cut removes the control");
    Assert(session.PasteFromText(cut) == 1 &&
           session.PrimarySelection!.Parent == frame,
        "cut/paste round-trips into the frame");

    // Lock: selection toggles, MoveSelection skips locked.
    var target = session.PrimarySelection!;
    session.Select(target);
    Assert(session.ToggleLockSelection() && session.IsLocked(target),
        "lock toggles on");
    var lockedBounds = session.GetBounds(target);
    session.MoveSelection(300, 300);
    Assert(session.GetBounds(target) == lockedBounds,
        "locked control does not move");
    Assert(!session.ToggleLockSelection() &&
           !session.IsLocked(target), "lock toggles off");
    session.MoveSelection(300, 0);
    Assert(session.GetBounds(target).Left == lockedBounds.Left + 300,
        "unlocked control moves again");
    // Lock is IDE state: never in the saved .frm.
    session.SetLocked(target, true);
    Assert(!session.SaveToString().Contains("VB7Lock"),
        "lock not persisted to .frm");
});

// ---- OCX property-page read-back sync (2026-12-14) -------------------
//
// Property pages / verbs edit the live control; the designer reads
// the values back into the model (.frm lines, Font block, .frx
// blobs) so they survive save/reopen/Make. Fake property source
// here; DesignCanvas supplies the live IDispatch getter.

static AxTypeLibrary SyncFixtureLibrary() => new("SpreadLib",
    Bitness: AxBitness.X86,
    Enums: new[]
    {
        new AxEnum("ScrollBarsSettings", new[]
        {
            new AxEnumMember("ScrollBarsNone", 0),
            new AxEnumMember("ScrollBarsBoth", 3),
        }),
    },
    CoClasses: new[]
    {
        new AxCoClass("fpSpread",
            Guid.Parse("{DE52502E-F837-492B-AE14-A182531AFDF4}"),
            Properties: new[]
            {
                new AxProperty("MaxCols", 1, AxType.Long),
                new AxProperty("MaxRows", 2, AxType.Long),
                new AxProperty("ScrollBars", 3,
                    new AxType(AxVarType.Long,
                        EnumName: "ScrollBarsSettings")),
                new AxProperty("BackColor", -501,
                    new AxType(AxVarType.UInt32, "OLE_COLOR")),
                new AxProperty("AllowUserFormulas", 4,
                    AxType.Boolean),
                new AxProperty("Font", -512,
                    new AxType(AxVarType.Dispatch, "IFontDisp")),
                new AxProperty("Picture", 5,
                    new AxType(AxVarType.Dispatch,
                        "IPictureDisp")),
                new AxProperty("ColWidths", 6,
                    new AxType(AxVarType.Double, IsArray: true,
                        ElementType: new AxType(
                            AxVarType.Double))),
                new AxProperty("TextMatrix", 7, AxType.String,
                    IndexParameters: new[]
                    {
                        new AxParameter("Row", AxType.Long),
                        new AxParameter("Col", AxType.Long),
                    }),
                new AxProperty("hWnd", 8, AxType.Long,
                    CanPut: false),
                new AxProperty("Height", 9, AxType.Long),
                new AxProperty("Broken", 10, AxType.Long),
                new AxProperty("DataSource", 11,
                    new AxType(AxVarType.Dispatch, "IDataSource")),
            }),
    });

Check("ocx sync: property-page edits read back into .frm/.frx",
    () =>
{
    var library = SyncFixtureLibrary();
    var session = DesignerSession.NewForm();
    session.ActiveXTypeLibraries = new[] { library };
    var spread = session.AddControl(
        PaletteItem.ForOcx(library.Classes[0]),
        left: 240, top: 240);
    session.SetPropertyFromText(spread, "MaxCols", "5");
    var saved = session.SaveToString();
    Assert(!session.IsDirty || saved.Length > 0, "baseline");
    // Pretend the baseline was saved: fresh session from text.
    session = DesignerSession.FromSource(saved);
    session.ActiveXTypeLibraries = new[] { library };
    spread = session.Document.FindControl(spread.Name)!;
    Assert(!session.IsDirty, "clean before sync");

    var picture = new byte[] { 0x42, 0x4D, 1, 2, 3, 4 };
    var blob = new byte[] { 9, 8, 7, 6, 5 };
    var live = new Dictionary<string, object?>
    {
        ["MaxCols"] = 5,               // unchanged
        ["MaxRows"] = 100,             // changed
        ["ScrollBars"] = 3,            // enum, new
        ["BackColor"] = unchecked((int)0x80000005),
        ["AllowUserFormulas"] = true,
        ["Font"] = new AxFontValue("Consolas", 11, true, false,
            false, false, 700, 0),
        ["Picture"] = picture,
        ["ColWidths"] = new object?[] { 10.5, 20.25 },
        ["Broken"] = null,             // getter throws below
        ["DataSource"] = new object(), // dispatch: blob covers
    };
    var changedNotifications = 0;
    session.Changed += () => changedNotifications++;
    var result = session.SyncOcxProperties(spread,
        property => property.Name == "Broken"
            ? throw new InvalidOperationException(
                "control refuses")
            : live.TryGetValue(property.Name, out var value)
                ? value
                : null,
        () => blob);

    Assert(result.Changed.Contains("MaxRows") &&
           result.Changed.Contains("ScrollBars") &&
           result.Changed.Contains("Font") &&
           result.Changed.Contains("Picture") &&
           result.Changed.Contains("ColWidths") &&
           result.Changed.Contains("OleObjectBlob"),
        "changed set: " + string.Join(",", result.Changed));
    Assert(!result.Changed.Contains("MaxCols"),
        "unchanged value not rewritten");
    Assert(result.BlobChanged, "blob captured");
    Assert(result.Skipped.Any(s => s.Name == "TextMatrix") &&
           result.Skipped.Any(s => s.Name == "hWnd") &&
           result.Skipped.Any(s => s.Name == "Height") &&
           result.Skipped.Any(s => s.Name == "DataSource"),
        "indexed/read-only/extender/object skipped with reasons");
    Assert(result.Diagnostics.Any(d => d.Contains("Broken")),
        "failing get isolated into diagnostics");
    Assert(changedNotifications == 1,
        "one Changed notification for the whole sync");
    Assert(session.IsDirty, "sync marks document dirty");
    Assert(session.CanUndo, "sync is one undo step");

    var text = session.SaveToString();
    Assert(text.Contains("MaxRows") && text.Contains("100"),
        ".frm scalar line synced");
    Assert(text.Contains("ScrollBarsBoth"),
        "enum member name comment synced");
    Assert(text.Contains("&H80000005&"),
        "OLE color hex form synced");
    Assert(text.Contains("BeginProperty Font") &&
           text.Contains("Consolas"),
        "Font block synced");
    Assert(text.Contains("OleObjectBlob") &&
           text.Contains(".frx\":"),
        "OleObjectBlob .frx reference synced");
    Assert(session.ReadFrxBlob(
               spread.GetProperty("OleObjectBlob")!)!
               .SequenceEqual(blob),
        "blob bytes in .frx store");
    Assert(session.ReadFrxBlob(spread.GetProperty("Picture")!)!
               .SequenceEqual(picture),
        "picture bytes in .frx store");
    var bag = FrxPropertyBag.TryParse(
        session.ReadFrxBlob(spread.GetProperty("ColWidths")!)!);
    Assert(bag?.Find("ColWidths") is { IsArray: true },
        "array property stored as property-bag blob");

    // Inspector reflects synced values.
    var rows = session.GetPropertyRows(spread);
    Assert(rows.Any(r => r.Descriptor.Name == "MaxRows" &&
           r.Text.Contains("100") && r.IsSet),
        "inspector shows synced MaxRows");

    // Second sync with the same live values: no edits, no undo
    // step, no notification.
    var again = session.SyncOcxProperties(spread,
        property => property.Name == "Broken"
            ? throw new InvalidOperationException(
                "control refuses")
            : live.TryGetValue(property.Name, out var value)
                ? value
                : null,
        () => blob);
    Assert(!again.AnyChange,
        "idempotent sync: " + string.Join(",", again.Changed));
    Assert(changedNotifications == 1,
        "no notification when nothing changed");

    // Undo restores .frm lines AND .frx bytes together.
    Assert(session.Undo(), "undo sync");
    var restored = session.Document.FindControl(spread.Name)!;
    Assert(restored.GetProperty("MaxRows") is null &&
           restored.GetProperty("OleObjectBlob") is null,
        "undo removes synced lines");
    Assert(session.FrxBytes is null,
        "undo restores .frx bytes");
    Assert(session.Redo(), "redo sync");
    Assert(session.Document.FindControl(spread.Name)!
               .GetInt("MaxRows") == 100,
        "redo reapplies synced values");
});

Check("ocx sync: save/reopen round-trip keeps .frm + .frx", () =>
{
    var library = SyncFixtureLibrary();
    var dir = Directory.CreateDirectory(Path.Combine(
        Path.GetTempPath(), "vb7-sync-" + Guid.NewGuid()
            .ToString("N")));
    try
    {
        var frmPath = Path.Combine(dir.FullName, "Form1.frm");
        var session = DesignerSession.NewForm();
        session.ActiveXTypeLibraries = new[] { library };
        var spread = session.AddControl(
            PaletteItem.ForOcx(library.Classes[0]),
            left: 240, top: 240);
        var blob = new byte[] { 1, 3, 3, 7 };
        session.SyncOcxProperties(spread,
            property => property.Name switch
            {
                "MaxRows" => 42,
                "Font" => new AxFontValue("Arial", 10, false,
                    true, false, false),
                _ => null,
            },
            () => blob);
        session.Save(frmPath);
        Assert(!session.IsDirty, "clean after save");
        Assert(File.Exists(DesignerSession.FrxPathFor(frmPath)),
            ".frx written beside .frm");

        var reopened = DesignerSession.Open(frmPath);
        reopened.ActiveXTypeLibraries = new[] { library };
        var again = reopened.Document.FindControl(spread.Name)!;
        Assert(!reopened.IsDirty, "reopened clean");
        Assert(again.GetInt("MaxRows") == 42,
            "scalar survives reopen");
        Assert(again.GetProperty("Font") is { IsBlock: true },
            "font block survives reopen");
        Assert(reopened.ReadFrxBlob(
                   again.GetProperty("OleObjectBlob")!)!
                   .SequenceEqual(blob),
            "OleObjectBlob survives reopen");
    }
    finally
    {
        dir.Delete(recursive: true);
    }
});

Check("ocx sync: empty read-back removes stored line", () =>
{
    var library = SyncFixtureLibrary();
    var session = DesignerSession.NewForm();
    session.ActiveXTypeLibraries = new[] { library };
    var spread = session.AddControl(
        PaletteItem.ForOcx(library.Classes[0]),
        left: 240, top: 240);
    session.SetPropertyFromText(spread, "MaxRows", "50");
    var result = session.SyncOcxProperties(spread,
        _ => null, () => null);
    Assert(result.Changed.Contains("MaxRows") &&
           spread.GetProperty("MaxRows") is null,
        "Empty read-back resets to default");
    Assert(result.Skipped.Any(s => s.Name == "OleObjectBlob"),
        "no persistence reported, existing state untouched");
});

Check("ocx sync: snapshot diff persists only dialog edits",
    () =>
{
    // fpSpread regression (2026-12-14): comparing against the
    // .frm model wrote ~300 defaults + volatile state; the
    // snapshot diff must persist ONLY what the dialog changed.
    var library = new AxTypeLibrary("SpreadLib",
        Bitness: AxBitness.X86,
        CoClasses: new[]
        {
            new AxCoClass("fpSpread",
                Guid.Parse("{DE52502E-F837-492B-AE14-A182531AFDF4}"),
                Properties: new[]
                {
                    new AxProperty("MaxCols", 1, AxType.Long),
                    new AxProperty("MaxRows", 2, AxType.Long),
                    new AxProperty("Font", -512,
                        new AxType(AxVarType.Dispatch,
                            "IFontDisp")),
                    // Volatile runtime state: never persisted,
                    // even when it changes across the dialog.
                    new AxProperty("ActiveCol", 3, AxType.Long),
                    new AxProperty("hWnd", 4, AxType.Long),
                    // Write-only command: never read.
                    new AxProperty("Action", 5, AxType.Long,
                        CanGet: false),
                    // Write-only command (volatile list): never
                    // read, never persisted.
                    new AxProperty("InterfaceDesigner", 6,
                        AxType.Long),
                    // Getter throws (write-only in practice):
                    // snapshot failure -> never persisted.
                    new AxProperty("BrokenGet", 10, AxType.Long),
                    new AxProperty("HiddenProp", 7, AxType.Long,
                        Hidden: true),
                    new AxProperty("NonBrowsableProp", 8,
                        AxType.Long, NonBrowsable: true),
                    new AxProperty("RestrictedProp", 9,
                        AxType.Long, Restricted: true),
                }),
        });
    var session = DesignerSession.NewForm();
    session.ActiveXTypeLibraries = new[] { library };
    var spread = session.AddControl(
        PaletteItem.ForOcx(library.Classes[0]),
        left: 240, top: 240);
    var reads = new List<string>();
    var before = new Dictionary<string, object?>
    {
        ["MaxCols"] = 10, ["MaxRows"] = 100, ["ActiveCol"] = 1,
        ["hWnd"] = 1234, ["HiddenProp"] = 1,
        ["NonBrowsableProp"] = 1, ["RestrictedProp"] = 1,
        ["Font"] = new AxFontValue("Arial", 10, false, false,
            false, false),
    };
    object? Getter(Dictionary<string, object?> values,
        AxProperty property)
    {
        reads.Add(property.Name);
        if (property.Name == "BrokenGet")
            throw new InvalidOperationException(
                "write-only (0x80020009)");
        return values.TryGetValue(property.Name, out var v)
            ? v : null;
    }
    var snapshot = session.CaptureOcxSnapshot(spread,
        p => Getter(before, p),
        () => throw new InvalidOperationException(
            "blob capture failed (0x80004005)"))!;
    Assert(snapshot.Failures.ContainsKey("BrokenGet"),
        "snapshot records the failing read");
    Assert(!reads.Contains("Action") &&
           !reads.Contains("InterfaceDesigner") &&
           !reads.Contains("ActiveCol") &&
           !reads.Contains("HiddenProp"),
        "write-only/volatile/hidden never read: " +
        string.Join(",", reads));

    // Dialog changes MaxRows + Font only; volatile/hidden state
    // also moves, defaults stay. Blob capture fails again.
    var after = new Dictionary<string, object?>(before)
    {
        ["MaxRows"] = 200, ["ActiveCol"] = 7, ["hWnd"] = 9999,
        ["HiddenProp"] = 2,
        ["Font"] = new AxFontValue("Consolas", 11, true, false,
            false, false, 700, 0),
    };
    var result = session.SyncOcxProperties(spread,
        p => Getter(after, p),
        () => throw new InvalidOperationException(
            "blob capture failed (0x80004005)"),
        snapshot);
    Assert(result.Changed.OrderBy(n => n)
               .SequenceEqual(new[] { "Font", "MaxRows" }),
        "only dialog edits persist: " +
        string.Join(",", result.Changed));
    Assert(spread.GetInt("MaxRows") == 200 &&
           spread.GetProperty("MaxCols") is null &&
           spread.GetProperty("ActiveCol") is null &&
           spread.GetProperty("hWnd") is null &&
           spread.GetProperty("Action") is null &&
           spread.GetProperty("HiddenProp") is null,
        "defaults/volatile/write-only/hidden not in .frm");
    Assert(result.Diagnostics.Any(d =>
               d.Contains("BrokenGet")) &&
           result.Diagnostics.Any(d =>
               d.Contains("OleObjectBlob")),
        "read + blob failures are diagnostics, sync applied");
    Assert(session.IsDirty, "real edit marks dirty");

    // Open/close with no edits: nothing persists, no dirty,
    // even though the blob capture keeps failing.
    var clean = DesignerSession.FromSource(
        session.SaveToString());
    clean.ActiveXTypeLibraries = new[] { library };
    var cleanSpread = clean.Document.FindControl(spread.Name)!;
    var snapshot2 = clean.CaptureOcxSnapshot(cleanSpread,
        p => Getter(after, p), () => null)!;
    var noop = clean.SyncOcxProperties(cleanSpread,
        p => Getter(after, p),
        () => throw new InvalidOperationException(
            "blob capture failed (0x80004005)"),
        snapshot2);
    Assert(!noop.AnyChange && !clean.IsDirty,
        "unchanged dialog writes nothing: " +
        string.Join(",", noop.Changed));
});

Check("ocx sync: un-appliable property + blob failure idempotent",
    () =>
{
    // fpSpread 2026-12-14: TypeOwnerDrawStyle's stored value
    // fails to apply (0x8000FFFF) and OleObjectBlob capture
    // fails (0x80004005); every popup-menu action re-synced
    // TypeOwnerDrawStyle and re-dirtied the document.
    var library = new AxTypeLibrary("SpreadLib",
        Bitness: AxBitness.X86,
        CoClasses: new[]
        {
            new AxCoClass("fpSpread",
                Guid.Parse("{DE52502E-F837-492B-AE14-A182531AFDF4}"),
                Properties: new[]
                {
                    new AxProperty("MaxRows", 2, AxType.Long),
                    new AxProperty("TypeOwnerDrawStyle", 3,
                        AxType.Long),
                }),
        });
    var session = DesignerSession.NewForm();
    session.ActiveXTypeLibraries = new[] { library };
    var spread = session.AddControl(
        PaletteItem.ForOcx(library.Classes[0]),
        left: 240, top: 240);
    session.SetPropertyFromText(spread, "MaxRows", "100");
    session = DesignerSession.FromSource(session.SaveToString());
    session.ActiveXTypeLibraries = new[] { library };
    spread = session.Document.FindControl(spread.Name)!;
    Assert(!session.IsDirty, "clean baseline");

    // Design-time apply of the stored value failed once:
    // remembered, so sync excludes it entirely.
    session.NoteOcxApplyFailure(spread, "TypeOwnerDrawStyle");
    Assert(session.IsOcxUnappliable(spread,
        "TypeOwnerDrawStyle"), "apply failure remembered");

    var blobAttempts = 0;
    var reads = new List<string>();
    var liveValue = 0;
    for (var round = 0; round < 3; round++)
    {
        liveValue++; // live value keeps drifting
        var snapshot = session.CaptureOcxSnapshot(spread,
            property =>
            {
                reads.Add(property.Name);
                return property.Name == "TypeOwnerDrawStyle"
                    ? liveValue : 100;
            },
            () =>
            {
                blobAttempts++;
                throw new InvalidOperationException(
                    "saving the OleObjectBlob failed " +
                    "(HRESULT 0x80004005)");
            })!;
        var result = session.SyncOcxProperties(spread,
            property =>
            {
                reads.Add(property.Name);
                return property.Name == "TypeOwnerDrawStyle"
                    ? liveValue + 100 : 100;
            },
            () =>
            {
                blobAttempts++;
                throw new InvalidOperationException(
                    "saving the OleObjectBlob failed " +
                    "(HRESULT 0x80004005)");
            },
            snapshot);
        Assert(!result.AnyChange && !session.IsDirty,
            $"round {round}: no re-sync, no dirty: " +
            string.Join(",", result.Changed));
        Assert(result.Diagnostics.Count(d =>
                   d.Contains("OleObjectBlob")) == 1,
            "blob failure diagnosed once per sync");
    }
    Assert(!reads.Contains("TypeOwnerDrawStyle"),
        "un-appliable property never read: " +
        string.Join(",", reads));
    Assert(spread.GetProperty("TypeOwnerDrawStyle") is null,
        "un-appliable value never persisted");
    // One blob attempt per snapshot; sync does not retry a
    // capture the snapshot already proved failing.
    Assert(blobAttempts == 3,
        $"blob attempted once per dialog, not per sync ({blobAttempts})");

    // Explicit inspector edit clears the memory.
    session.SetPropertyFromText(spread, "TypeOwnerDrawStyle",
        "1");
    Assert(!session.IsOcxUnappliable(spread,
        "TypeOwnerDrawStyle"), "explicit edit clears failure");
});

// ---- OCX site contract: property-notify dispatch (2026-12-14) -----
// IPropertyNotifySink.OnChanged outside a dialog: known eligible
// dispid reads back into the model (dirty + inspector refresh),
// volatile/read-only/indexed/extender never dirties, unknown /
// hidden / DISPID_UNKNOWN marks live-dirty until save.

Check("ocx notify: classify dispids for document effect", () =>
{
    var library = new AxTypeLibrary("SpreadLib",
        Bitness: AxBitness.X86,
        CoClasses: new[]
        {
            new AxCoClass("fpSpread",
                Guid.Parse("{DE52502E-F837-492B-AE14-A182531AFDF4}"),
                Properties: new[]
                {
                    new AxProperty("MaxRows", 2, AxType.Long),
                    new AxProperty("ActiveCol", 3, AxType.Long),
                    new AxProperty("hWnd", 4, AxType.Long,
                        CanPut: false),
                    new AxProperty("Height", 9, AxType.Long),
                    new AxProperty("HiddenProp", 7, AxType.Long,
                        Hidden: true),
                    new AxProperty("TextMatrix", 8, AxType.String,
                        IndexParameters: new[]
                        {
                            new AxParameter("Row", AxType.Long),
                        }),
                }),
        });
    var session = DesignerSession.NewForm();
    session.ActiveXTypeLibraries = new[] { library };
    var spread = session.AddControl(
        PaletteItem.ForOcx(library.Classes[0]),
        left: 240, top: 240);
    Assert(session.ClassifyOcxNotify(spread, 2) ==
           DesignerSession.OcxNotifyDisposition.SyncProperty,
        "eligible property syncs");
    Assert(session.ClassifyOcxNotify(spread, 3) ==
           DesignerSession.OcxNotifyDisposition.Ignore,
        "volatile ActiveCol ignored");
    Assert(session.ClassifyOcxNotify(spread, 4) ==
           DesignerSession.OcxNotifyDisposition.Ignore,
        "read-only hWnd ignored");
    Assert(session.ClassifyOcxNotify(spread, 9) ==
           DesignerSession.OcxNotifyDisposition.Ignore,
        "extender Height ignored");
    Assert(session.ClassifyOcxNotify(spread, 8) ==
           DesignerSession.OcxNotifyDisposition.Ignore,
        "indexed property ignored");
    Assert(session.ClassifyOcxNotify(spread, 7) ==
           DesignerSession.OcxNotifyDisposition.MarkLiveDirty,
        "hidden property marks live-dirty (blob state)");
    Assert(session.ClassifyOcxNotify(spread, -1) ==
           DesignerSession.OcxNotifyDisposition.MarkLiveDirty,
        "DISPID_UNKNOWN marks live-dirty");
    Assert(session.ClassifyOcxNotify(spread, 999) ==
           DesignerSession.OcxNotifyDisposition.MarkLiveDirty,
        "unknown dispid marks live-dirty");
});

Check("ocx notify: single-property read-back syncs + dirties",
    () =>
{
    var library = SyncFixtureLibrary();
    var session = DesignerSession.NewForm();
    session.ActiveXTypeLibraries = new[] { library };
    var spread = session.AddControl(
        PaletteItem.ForOcx(library.Classes[0]),
        left: 240, top: 240);
    session.SetPropertyFromText(spread, "MaxRows", "100");
    session = DesignerSession.FromSource(session.SaveToString());
    session.ActiveXTypeLibraries = new[] { library };
    spread = session.Document.FindControl(spread.Name)!;
    Assert(!session.IsDirty, "clean baseline");

    var reads = new List<string>();
    var notifications = 0;
    session.Changed += () => notifications++;
    // MaxRows is dispid 2 in the fixture; live value moved.
    var result = session.SyncOcxPropertyByDispId(spread, 2,
        property =>
        {
            reads.Add(property.Name);
            return 250;
        });
    Assert(result.Changed.SequenceEqual(new[] { "MaxRows" }),
        "only MaxRows synced: " +
        string.Join(",", result.Changed));
    Assert(reads.SequenceEqual(new[] { "MaxRows" }),
        "only the notified property was read (no mass sync): " +
        string.Join(",", reads));
    Assert(spread.GetInt("MaxRows") == 250,
        "model carries the live value");
    Assert(session.IsDirty, "sync marks document dirty");
    Assert(notifications == 1,
        "one Changed (canvas + inspector refresh)");
    Assert(session.GetPropertyRows(spread).Any(r =>
               r.Descriptor.Name == "MaxRows" &&
               r.Text.Contains("250")),
        "inspector shows the synced value");
    Assert(session.CanUndo, "single sync is one undo step");

    // Same live value again: no edit, no notification, no
    // extra undo step.
    var again = session.SyncOcxPropertyByDispId(spread, 2,
        _ => 250);
    Assert(!again.AnyChange && notifications == 1,
        "unchanged live value does not re-dirty");

    // Failing get: isolated diagnostic, model untouched.
    var failed = session.SyncOcxPropertyByDispId(spread, 2,
        _ => throw new InvalidOperationException(
            "control refuses"));
    Assert(!failed.AnyChange &&
           failed.Diagnostics.Any(d => d.Contains("MaxRows")) &&
           spread.GetInt("MaxRows") == 250,
        "failing read-back isolated: " +
        string.Join(";", failed.Diagnostics));

    // Unknown dispid through the sync API: skipped, no read.
    var unknown = session.SyncOcxPropertyByDispId(spread, 999,
        _ => throw new InvalidOperationException(
            "must not be read"));
    Assert(!unknown.AnyChange && unknown.Skipped.Count == 1,
        "unknown dispid skipped without reading");
});

Check("ocx notify: live-dirty marks, coalesces, clears on save",
    () =>
{
    var dir = Directory.CreateDirectory(Path.Combine(
        Path.GetTempPath(), "vb7-notify-" + Guid.NewGuid()
            .ToString("N")));
    try
    {
        var session = DesignerSession.NewForm();
        var spread = session.Document.Root;
        Assert(!session.IsDirty, "clean baseline");
        var notifications = 0;
        session.Changed += () => notifications++;
        Assert(session.NoteOcxLiveChange(spread, -1),
            "first live change newly dirties");
        Assert(session.IsDirty && session.IsOcxLiveDirty(spread),
            "document dirty from live OCX state");
        Assert(notifications == 1, "inspector refresh raised");
        Assert(!session.NoteOcxLiveChange(spread, -1) &&
               notifications == 1,
            "repeat notification coalesced, no re-raise");
        session.Save(Path.Combine(dir.FullName, "Form1.frm"));
        Assert(!session.IsDirty &&
               !session.IsOcxLiveDirty(spread),
            "save clears live-dirty");
    }
    finally
    {
        dir.Delete(recursive: true);
    }
});

Console.WriteLine(failures == 0
    ? $"DesignerCheck: {checks}/{checks} passed"
    : $"DesignerCheck: {checks - failures}/{checks} passed, {failures} failed");
return failures;
