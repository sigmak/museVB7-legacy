using VB7.Compiler;
using VB7.Compiler.ActiveX;
using VB7.Ide;

// Roadmap phase 4A acceptance check (headless IDE core; the WinForms
// shell cannot run on Linux, so this verifies everything below the
// glass):
//  1. Sample .vbp parse/serialize round-trip (byte-identical) +
//     unknown-line preservation with known keys updated in place.
//  2. CreateNew Standard EXE template -> files on disk -> compiles
//     with VbCompiler in WinForms mode (what vb7c Make does).
//  3. Add/Remove/Rename items, startup/exe-name settings, dirty
//     tracking, SaveAll, reopen sees the changes.
//  4. Tokenizer (lossless + classification), procedure scanner,
//     find/replace.
//  5. Build output parser (parse-error block, single vb7c error,
//     generated-C# error, file resolution) incl. the real
//     module-prefixed parse error from VbCompiler.
//  6. Recent projects, build-command construction + run capture.
//  7. Deployment modes (phase 5): name parsing, publish arguments,
//     temp project xml, VB7Deploy= .vbp key round-trip, --deploy
//     build-command plumbing.
//  8. First Windows user test fixes (2026-12-13): startup cancel
//     starts empty, open-existing + missing-file message, new
//     project overwrite decision, output layout (generated C# and
//     publish intermediates under obj/, bin/ runtime files only,
//     VB7KeepGenerated opt-in) incl. a real vb7c Make run.
//  9. Source control v1: git status parsing, .gitignore, command
//     construction, temp-repo init/status/commit integration.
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

static string NewTempDir()
{
    var dir = Path.Combine(Path.GetTempPath(),
        "vb7-idecheck-" + Guid.NewGuid().ToString("N"));
    Directory.CreateDirectory(dir);
    return dir;
}

// ---- 1. .vbp round-trip ------------------------------------------------

foreach (var sample in new[] { "01-Calculator", "10-FormNavigation" })
{
    Check($"vbp round-trip byte-identical: {sample}", () =>
    {
        var vbp = Directory.GetFiles(
            Path.Combine(examplesDir, sample), "*.vbp").Single();
        var original = File.ReadAllText(vbp);
        var project = VbpProject.Parse(original);
        Assert(project.Serialize() == original,
            "parse->serialize reproduces the file byte-for-byte");
        Assert(project.Startup == "Form1", "Startup parsed");
        Assert(project.Items.Count >= 2, "items parsed");
        Assert(project.Items[0].Kind == ProjectItemKind.Form &&
               project.Items[0].Name == "Form1" &&
               project.Items[0].RelativePath == "Form1.frm", "form item");
        Assert(project.Items.Any(i => i.Kind == ProjectItemKind.Module),
            "module item present");
    });
}

Check("vbp unknown lines preserved, known keys updated in place", () =>
{
    var text = "Name=\"OldName\"\n" +
               "Type=EXE\n" +
               "Reference=*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#stdole2.tlb#OLE\n" +
               "Form=Form1.frm\n" +
               "Module=Nav; Nav.bas\n" +
               "CustomKey=Hello World\n" +
               "Startup=\"Form1\"\n" +
               "ExeName32=\"OldName.exe\"\n";
    var project = VbpProject.Parse(text);
    Assert(project.Name == "OldName", "quoted Name parsed");
    Assert(project.ExeName == "OldName.exe", "ExeName32 parsed");
    Assert(project.Serialize() == text, "unmodified round-trip identical");

    project.Name = "NewName";
    project.Startup = "Sub Main";
    project.ExeName = null;
    project.Items.Add(new ProjectItem(
        ProjectItemKind.Class, "Widget", "Widget.cls"));
    project.Items.RemoveAll(i => i.Name == "Nav");
    var saved = project.Serialize();
    Assert(saved.Contains("Name=\"NewName\""), "Name updated, quoting kept");
    Assert(saved.Contains("Startup=\"Sub Main\""), "Startup updated");
    Assert(!saved.Contains("ExeName32"), "cleared ExeName32 line dropped");
    Assert(saved.Contains("CustomKey=Hello World"), "unknown key preserved");
    Assert(saved.Contains("Reference=*\\G{"), "Reference line preserved");
    Assert(!saved.Contains("Module=Nav"), "removed item line dropped");
    Assert(saved.Contains("Class=Widget; Widget.cls"), "new item line added");
    // In place: Name still first, CustomKey still after the items.
    Assert(saved.IndexOf("Name=", StringComparison.Ordinal) <
           saved.IndexOf("CustomKey=", StringComparison.Ordinal),
        "line order preserved");
    var reparsed = VbpProject.Parse(saved);
    Assert(reparsed.Name == "NewName" && reparsed.Startup == "Sub Main" &&
           reparsed.Items.Count == 2, "reparse sees the edits");
});

// ---- 2. Standard EXE template -------------------------------------------

Check("CreateNew template: files exist and compile (WinForms mode)", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "MyApp");
        Assert(File.Exists(Path.Combine(dir, "MyApp.vbp")), ".vbp written");
        Assert(File.Exists(Path.Combine(dir, "Form1.frm")), "Form1.frm written");
        Assert(!session.IsDirty, "fresh template session is not dirty");
        Assert(session.Project.Name == "MyApp", "project name");
        Assert(session.Project.Startup == "Form1", "startup form");
        var form = session.Documents.Single();
        Assert(form.Designer is not null, "form document has designer");
        Assert(form.Designer!.Document.Root.GetString("Caption") == "MyApp",
            "form Caption = project name");
        Assert(form.GetCodeText().Contains("Command1_Click"),
            "button Click handler present");
        Assert(form.GetCodeText().Contains("MsgBox"), "handler shows MsgBox");

        // Compile exactly like vb7c Make: inputs from the .vbp,
        // WinForms mode, startup form from Startup=.
        var inputs = session.Documents.Select(d => new ModuleInput(
            d.GetFullText(), d.Item.Name,
            d.Item.Kind switch
            {
                ProjectItemKind.Form => ModuleKind.Form,
                ProjectItemKind.Class => ModuleKind.Class,
                _ => ModuleKind.Standard,
            })).ToList();
        var result = VbCompiler.CompileProject(inputs, "MyApp",
            new CompileOptions(WinForms: true, StartupForm: "Form1"));
        Assert(result.Dll.Length > 0, "template compiles to a dll payload");

        AssertThrows<IOException>(
            () => ProjectSession.CreateNew(dir, "MyApp"),
            "CreateNew refuses to overwrite");
        AssertThrows<ArgumentException>(
            () => ProjectTemplate.CreateStandardExe(dir, "9Bad"),
            "invalid project name rejected");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

// ---- 3. project editing ---------------------------------------------------

Check("AddForm/AddModule/AddClass, duplicates, templates compile", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "EditApp");
        var form2 = session.AddForm("Form2");
        var module = session.AddModule("Helpers");
        var cls = session.AddClass("Widget");
        Assert(File.Exists(form2.FullPath) && File.Exists(module.FullPath) &&
               File.Exists(cls.FullPath), "files created on disk");
        Assert(form2.Designer is not null, "added form has designer");
        Assert(module.GetCodeText().Contains("Attribute VB_Name = \"Helpers\""),
            "module Attribute template");
        Assert(cls.GetCodeText().StartsWith("VERSION 1.0 CLASS"),
            "class header template");
        Assert(session.IsDirty, "project dirty after adds");
        AssertThrows<ArgumentException>(
            () => session.AddModule("helpers"), "duplicate name (case-insens)");
        AssertThrows<ArgumentException>(
            () => session.AddForm("Form1"), "duplicate form name");
        AssertThrows<ArgumentException>(
            () => session.AddClass("9Bad"), "invalid name");

        // The module+class templates are valid VB6 for the compiler.
        var compiled = VbCompiler.CompileProject(new[]
        {
            new ModuleInput(module.GetFullText(), "Helpers", ModuleKind.Standard),
            new ModuleInput(cls.GetFullText(), "Widget", ModuleKind.Class),
        }, "EditApp");
        Assert(compiled.Dll.Length > 0, "module/class templates compile");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("RemoveItem / RenameItem / settings / SaveAll / reopen", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "EditApp");
        var form2 = session.AddForm("Form2");
        var module = session.AddModule("Helpers");
        var cls = session.AddClass("Widget");
        session.SaveAll();
        Assert(!session.IsDirty, "SaveAll clears dirty");

        // Rename module: file, .vbp on disk, Attribute all follow.
        session.RenameItem(module, "Utilities");
        Assert(!File.Exists(Path.Combine(dir, "Helpers.bas")), "old file gone");
        Assert(File.Exists(Path.Combine(dir, "Utilities.bas")), "new file present");
        Assert(File.ReadAllText(Path.Combine(dir, "Utilities.bas"))
            .Contains("Attribute VB_Name = \"Utilities\""), "Attribute updated");
        Assert(File.ReadAllText(session.ProjectPath)
            .Contains("Module=Utilities; Utilities.bas"),
            ".vbp on disk updated by rename");

        // Rename the startup form: root name, Attribute, Startup follow.
        var form1 = session.FindDocument("Form1")!;
        session.RenameItem(form1, "MainForm");
        Assert(File.Exists(Path.Combine(dir, "MainForm.frm")), "form file renamed");
        Assert(form1.Designer!.Document.Root.Name == "MainForm", "root renamed");
        Assert(form1.GetCodeText().Contains("Attribute VB_Name = \"MainForm\""),
            "form Attribute updated");
        Assert(session.Project.Startup == "MainForm", "Startup followed rename");
        Assert(session.FindDocument("MainForm") == form1, "FindDocument by name");
        Assert(session.FindDocument("Utilities") == module, "FindDocument module");
        AssertThrows<ArgumentException>(
            () => session.RenameItem(cls, "Form2"), "rename to duplicate throws");

        // Settings + code edit + dirty + SaveAll.
        session.SetStartup("Sub Main");
        session.SetExeName("Fancy.exe");
        session.SetProjectName("RenamedApp");
        Assert(session.ExpectedExePath(dir) == Path.Combine(dir, "Fancy.exe"),
            "ExpectedExePath honors ExeName");
        module.SetCodeText(module.GetCodeText() +
            "\nPublic Function Twice(n As Long) As Long\n    Twice = n * 2\nEnd Function\n");
        Assert(module.IsDirty && session.IsDirty, "dirty after code edit");
        session.SaveAll();
        Assert(!session.IsDirty, "SaveAll clears dirty again");

        // Remove (keep file, then delete file).
        session.RemoveItem(form2);
        Assert(session.FindDocument("Form2") is null, "removed from session");
        Assert(File.Exists(Path.Combine(dir, "Form2.frm")), "file kept by default");
        session.SaveAll();
        var stray = session.AddModule("Stray");
        session.SaveAll();
        session.RemoveItem(stray, deleteFile: true);
        Assert(!File.Exists(Path.Combine(dir, "Stray.bas")), "file deleted");
        Assert(!File.ReadAllText(session.ProjectPath).Contains("Stray"),
            ".vbp on disk updated by delete-remove");

        // Reopen: everything persisted.
        var reopened = ProjectSession.Open(session.ProjectPath);
        Assert(!reopened.IsDirty, "reopened session clean");
        Assert(reopened.Project.Name == "RenamedApp", "project name persisted");
        Assert(reopened.Project.Startup == "Sub Main", "startup persisted");
        Assert(reopened.Project.ExeName == "Fancy.exe", "exe name persisted");
        Assert(reopened.Documents.Count == 3, "3 documents after edits");
        Assert(reopened.FindDocument("Utilities")!.GetCodeText()
            .Contains("Twice"), "code edit persisted");
        Assert(reopened.FindDocument("MainForm")!.Designer is not null,
            "renamed form reopens with designer");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("open sample project session (Calculator) read-only sanity", () =>
{
    var vbp = Path.Combine(examplesDir, "01-Calculator", "Calculator.vbp");
    var session = ProjectSession.Open(vbp);
    Assert(!session.IsDirty, "sample opens clean");
    Assert(session.Documents.Count == 2, "form + module");
    var form = session.FindDocument("Form1")!;
    Assert(form.Designer is not null &&
           form.GetCodeText().Contains("cmdAdd_Click"), "form code via designer");
    var calc = session.FindDocument("Calc")!;
    Assert(calc.Designer is null &&
           calc.GetCodeText().Contains("CalcAdd"), "module code as text");
    Assert(session.DefaultOutputDirectory ==
           Path.Combine(session.ProjectDirectory, "bin"), "default bin/");
    Assert(session.ExpectedExePath("/tmp/out") == "/tmp/out/Calculator.exe",
        "expected exe from project name");
});

// ---- 4. tokenizer / procedures / find-replace ------------------------------

Check("tokenizer: lossless + classification", () =>
{
    var source =
        "Private Sub Command1_Click() ' greet \"hi\"\n" +
        "    Dim msg As String\n" +
        "    msg = \"say \"\"hello\"\" now\" & vbCrLf\n" +
        "    Dim n As Long: n = &HFF& + 42 + 1.5e3\n" +
        "    If n >= 10 Then MsgBox msg\n" +
        "Rem old-style comment\n" +
        "    Dim d As Date: d = #1/1/2026#\n" +
        "End Sub\n";
    var tokens = VbTokenizer.Tokenize(source);
    Assert(string.Concat(tokens.Select(t => t.Text)) == source,
        "lossless: token texts concatenate to the source");
    Assert(tokens.All(t => source.Substring(t.Start, t.Length) == t.Text),
        "spans line up with the source");
    VbTokenizer.TokenKind KindOf(string text) =>
        tokens.First(t => t.Text == text).Kind;
    Assert(KindOf("Private") == VbTokenizer.TokenKind.Keyword, "Private keyword");
    Assert(KindOf("Sub") == VbTokenizer.TokenKind.Keyword, "Sub keyword");
    Assert(KindOf("Command1_Click") == VbTokenizer.TokenKind.Identifier, "identifier");
    Assert(KindOf("' greet \"hi\"") == VbTokenizer.TokenKind.Comment, "' comment");
    Assert(KindOf("\"say \"\"hello\"\" now\"") == VbTokenizer.TokenKind.String,
        "doubled-quote string is one token");
    Assert(KindOf("&HFF&") == VbTokenizer.TokenKind.Number, "&H hex number");
    Assert(KindOf("42") == VbTokenizer.TokenKind.Number, "decimal number");
    Assert(KindOf("1.5e3") == VbTokenizer.TokenKind.Number, "exponent number");
    Assert(KindOf("#1/1/2026#") == VbTokenizer.TokenKind.Number, "date literal");
    Assert(KindOf(">=") == VbTokenizer.TokenKind.Operator, ">= operator");
    Assert(tokens.Any(t => t.Kind == VbTokenizer.TokenKind.Comment &&
                           t.Text.StartsWith("Rem ")), "Rem comment");
    Assert(VbTokenizer.IsKeyword("wItHeVeNtS"), "IsKeyword case-insensitive");
    Assert(!VbTokenizer.IsKeyword("Command1"), "IsKeyword rejects identifier");

    var continued = "x = 1 + _\n    2\n";
    var contTokens = VbTokenizer.Tokenize(continued);
    Assert(string.Concat(contTokens.Select(t => t.Text)) == continued,
        "line continuation lossless");
    Assert(contTokens.Any(t => t.Text == "_" &&
        t.Kind == VbTokenizer.TokenKind.Operator), "_ is operator");
});

Check("procedure scanner: handlers split, plain procs stay plain", () =>
{
    var frm = File.ReadAllText(Path.Combine(
        examplesDir, "01-Calculator", "Form1.frm"));
    var code = frm[(frm.IndexOf("Option Explicit", StringComparison.Ordinal))..];
    var procs = ProcedureScanner.Scan(code);
    var load = procs.First(p => p.Name == "Form_Load");
    Assert(load.ObjectName == "Form" && load.EventName == "Load",
        "Form_Load split");
    var add = procs.First(p => p.Name == "cmdAdd_Click");
    Assert(add.ObjectName == "cmdAdd" && add.EventName == "Click",
        "cmdAdd_Click split");
    Assert(!add.IsFunction, "handler is a Sub");
    var apply = procs.First(p => p.Name == "ApplyOp");
    Assert(apply.ObjectName is null && apply.EventName is null,
        "plain proc has no object/event");
    Assert(load.Line >= 1 && add.Line > load.Line, "1-based lines in order");
    Assert(add.Signature.Contains("cmdAdd_Click"), "signature captured");

    var bas = File.ReadAllText(Path.Combine(
        examplesDir, "01-Calculator", "Calc.bas"));
    var functions = ProcedureScanner.Scan(bas);
    Assert(functions.Count == 5 && functions.All(p => p.IsFunction),
        "Calc.bas functions found");
    Assert(functions.All(p => p.ObjectName is null), "functions are plain");

    var synthetic = ProcedureScanner.Scan(
        "Public Property Get Value() As Long\nEnd Property\n" +
        "Private Declare Function Sleep Lib \"kernel32\" (ByVal ms As Long) As Long\n" +
        "Static Function Calc_Add(a As Long) As Long\nEnd Function\n");
    Assert(synthetic.Count == 2, "Declare is not a procedure");
    Assert(synthetic[0].IsFunction, "Property Get counts as function");
    Assert(synthetic[1].ObjectName is null,
        "Calc_Add underscore does not split (Add is not an event)");
});

Check("find/replace: case, whole word, replace-all count", () =>
{
    var text = "cmdAdd cmdadd cmd Add cmdAdd";
    Assert(FindReplace.FindNext(text, "cmdAdd", 0, true, false) == 0,
        "match case finds first");
    Assert(FindReplace.FindNext(text, "cmdAdd", 1, true, false) == 22,
        "match case skips cmdadd");
    Assert(FindReplace.FindNext(text, "cmdadd", 1, false, false) == 7,
        "ignore case finds cmdadd");
    Assert(FindReplace.FindNext(text, "cmd", 0, true, true) == 14,
        "whole word skips cmdAdd/cmdadd");
    Assert(FindReplace.FindNext(text, "zzz", 0, false, false) == -1,
        "not found is -1 (no wrap)");
    Assert(FindReplace.FindNext(text, "", 0, false, false) == -1,
        "empty search never matches");

    var (replaced, count) = FindReplace.ReplaceAll(
        text, "cmdAdd", "btnAdd", matchCase: true, wholeWord: false);
    Assert(count == 2 && replaced == "btnAdd cmdadd cmd Add btnAdd",
        "replace-all count + text");
    var (whole, wholeCount) = FindReplace.ReplaceAll(
        "a aA a", "a", "b", matchCase: false, wholeWord: true);
    Assert(wholeCount == 2 && whole == "b aA b", "whole-word replace-all");
});

// ---- 5. build output parser -------------------------------------------------

Check("build parser: parse-error block + file resolution via project", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "ErrApp");
        var output = "vb7c: VB6 parse errors:\n" +
                     "Form1: line 3:5 mismatched input 'End' expecting ...\n" +
                     "Form1: line 7:0 extraneous input\n";
        var errors = BuildOutputParser.Parse(output, session);
        Assert(errors.Count == 2, "two parse errors");
        Assert(errors[0].File == Path.Combine(dir, "Form1.frm"),
            "module resolved to document full path");
        Assert(errors[0].Line == 3 && errors[0].Column == 5, "line/column");
        Assert(errors[0].Message.Contains("mismatched input"), "message");
        Assert(errors[0].Raw.StartsWith("Form1: line 3:5"), "raw kept");

        var unresolved = BuildOutputParser.Parse(output);
        Assert(unresolved[0].File == "Form1",
            "without project the module name is kept");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("build parser: single vb7c error, generated-C# error, bare line", () =>
{
    var single = BuildOutputParser.Parse(
        "vb7c: Project file not found: Missing.frm\n");
    Assert(single.Count == 1 && single[0].File is null &&
           single[0].Line is null &&
           single[0].Message == "Project file not found: Missing.frm",
        "single vb7c error");

    var cs = BuildOutputParser.Parse(
        "vb7c: Generated C# failed to compile:\n" +
        "Calculator.cs(12,5): error CS1002: ; expected\n" +
        "Calculator.cs(20,1): error CS1513: } expected\n" +
        "--- generated C# ---\n" +
        "vb7c: this is generated source, not an error\n" +
        "Form1: line 1:1 also generated source\n");
    Assert(cs.Count == 2, "generated source dump ignored");
    Assert(cs[0].File == "Calculator.cs" && cs[0].Line == 12 &&
           cs[0].Column == 5, "cs file/line/column");
    Assert(cs[0].Message.Contains("CS1002"), "cs code in message");

    var bare = BuildOutputParser.Parse("line 9: bad designer property 'X'\n");
    Assert(bare.Count == 1 && bare[0].Line == 9 && bare[0].Column is null,
        "bare line error");

    var success = BuildOutputParser.Parse(
        "generated: /tmp/bin/App.cs\n" +
        "compiled:  /tmp/bin/App.exe  160,768 bytes (apphost, win-x64)\n" +
        "runtime:   /tmp/bin/VB7.Runtime.dll  53,760 bytes\n");
    Assert(success.Count == 0, "success chatter is not errors");
});

Check("real compiler parse error is module-prefixed and parseable", () =>
{
    string message;
    try
    {
        VbCompiler.Compile(
            "Public Sub Broken(\nEnd Sub\n", "BrokenMod", "BrokenApp");
        throw new InvalidOperationException("compile should have failed");
    }
    catch (CompileException ex)
    {
        message = ex.Message;
    }
    Assert(message.Contains("BrokenMod: line "),
        "parse errors carry the module name: " + message.Split('\n')[0]);
    var errors = BuildOutputParser.Parse("vb7c: " + message);
    Assert(errors.Count >= 1 && errors[0].File == "BrokenMod" &&
           errors[0].Line is not null,
        "IDE parser reads the real vb7c error shape");
});

// ---- 6. recent projects + build service --------------------------------------

Check("recent projects: add/dedupe/cap/persist/reload", () =>
{
    var dir = NewTempDir();
    try
    {
        var file = Path.Combine(dir, "sub", "recent.json");
        var recent = new RecentProjects(file);
        Assert(recent.Items.Count == 0, "starts empty");
        recent.Add(Path.Combine(dir, "A.vbp"));
        recent.Add(Path.Combine(dir, "B.vbp"));
        recent.Add(Path.Combine(dir, "a.VBP")); // same file, other case
        Assert(recent.Items.Count == 2, "deduped case-insensitively");
        Assert(recent.Items[0].EndsWith("a.VBP"), "most recent first");
        for (var i = 0; i < 12; i++)
            recent.Add(Path.Combine(dir, $"P{i}.vbp"));
        Assert(recent.Items.Count == 10, "capped at 10");
        Assert(recent.Items[0].EndsWith("P11.vbp"), "newest kept");
        var reloaded = new RecentProjects(file);
        Assert(reloaded.Items.SequenceEqual(recent.Items),
            "persisted and reloaded");
        Assert(RecentProjects.DefaultPath().EndsWith(
            Path.Combine("VB7", "recent.json")), "default path shape");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("build command construction (vb7c.dll and vb7c.exe forms)", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "BuildApp");
        session.SetExeName("Fancy.exe");
        var service = new BuildService();

        var dllForm = service.BuildCommand(session, "/tools/vb7c.dll");
        Assert(dllForm.FileName == "dotnet", "dll form runs via dotnet");
        Assert(dllForm.Arguments.SequenceEqual(new[]
            { "/tools/vb7c.dll", session.ProjectPath,
              session.DefaultOutputDirectory }), "dll form arguments");
        Assert(dllForm.ExpectedExePath ==
               Path.Combine(session.DefaultOutputDirectory, "BuildApp.exe"),
            "vb7c produces Name.exe even when ExeName differs");

        var exeForm = service.BuildCommand(
            session, @"C:\tools\vb7c.exe", Path.Combine(dir, "out"));
        Assert(exeForm.FileName == @"C:\tools\vb7c.exe", "exe form direct");
        Assert(exeForm.Arguments.SequenceEqual(new[]
            { session.ProjectPath, Path.Combine(dir, "out") }),
            "exe form arguments");
        Assert(exeForm.ExpectedExePath ==
               Path.Combine(dir, "out", "BuildApp.exe"), "exe form output");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("build service RunAsync captures output and exit code", () =>
{
    var dir = NewTempDir();
    try
    {
        var service = new BuildService();
        var command = new VB7.Designer.CompileCommand(
            "dotnet", new[] { "--version" }, dir, dir, null);
        var (exitCode, output) = service.RunAsync(command)
            .GetAwaiter().GetResult();
        Assert(exitCode == 0, "dotnet --version exits 0");
        Assert(output.Trim().Length > 0, "output captured");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("deployment: mode names parse, publish args, project xml", () =>
{
    foreach (var mode in DeploymentModes.All)
    {
        Assert(DeploymentModes.TryParse(mode.CliName(), out var parsed) &&
               parsed == mode, $"round-trip {mode.CliName()}");
        Assert(mode.Label().Length > 0, "label present");
    }
    Assert(!DeploymentModes.TryParse("trimmed", out _),
        "trimmed is not a mode (NETSDK1175 for WinForms)");
    AssertThrows<CompileException>(
        () => DeploymentModes.Parse("aot"), "unknown mode rejected");

    var single = DeploymentPublish.PublishArguments(
        DeploymentMode.SingleFile, "App.csproj", "out");
    Assert(single.Contains("-p:PublishSingleFile=true") &&
           single.Contains("--self-contained") &&
           single.Contains("false"), "single-file stays framework-dependent");
    var compressed = DeploymentPublish.PublishArguments(
        DeploymentMode.SelfContainedCompressed, "App.csproj", "out");
    Assert(compressed.Contains("-p:EnableCompressionInSingleFile=true") &&
           compressed.Contains("true"), "compressed is self-contained");
    AssertThrows<CompileException>(() =>
        DeploymentPublish.PublishArguments(
            DeploymentMode.FrameworkDependent, "App.csproj", "out"),
        "framework mode never publishes");

    var xml = DeploymentPublish.ProjectXml(
        "My App", @"C:\libs\VB7.Runtime.dll", @"C:\libs\VB7.WinForms.dll");
    Assert(xml.Contains("<AssemblyName>My App</AssemblyName>") &&
           xml.Contains("VB7.WinForms.dll") &&
           xml.Contains("<WarningLevel>0</WarningLevel>"),
        "temp project shape");
});

Check("deployment: VB7Deploy .vbp key round-trip + build command", () =>
{
    // Default mode writes no key: plain VB6 .vbp stays byte-identical.
    var plain = "Type=Exe\nForm=Form1.frm\nName=\"Project1\"\n" +
                "Startup=\"Form1\"\n";
    var project = VbpProject.Parse(plain);
    Assert(project.Deployment == DeploymentMode.FrameworkDependent,
        "absent key = framework default");
    Assert(project.Serialize() == plain, "default round-trip identical");

    // Setting a mode appends the key; parsing it back restores it.
    project.Deployment = DeploymentMode.SelfContainedCompressed;
    var withKey = project.Serialize();
    Assert(withKey.Contains("VB7Deploy=self-contained-compressed"),
        "key written");
    var reparsed = VbpProject.Parse(withKey);
    Assert(reparsed.Deployment ==
           DeploymentMode.SelfContainedCompressed, "key parsed back");
    Assert(reparsed.Serialize() == withKey, "key round-trip identical");

    // Back to default drops the key again.
    reparsed.Deployment = DeploymentMode.FrameworkDependent;
    Assert(!reparsed.Serialize().Contains("VB7Deploy"),
        "default drops the key");

    // Unknown value: preserved verbatim, mode stays default, and a
    // later explicit choice still wins on reparse.
    var unknown = VbpProject.Parse(plain + "VB7Deploy=trimmed\n");
    Assert(unknown.Deployment == DeploymentMode.FrameworkDependent,
        "unknown value = default mode");
    Assert(unknown.Serialize().Contains("VB7Deploy=trimmed"),
        "unknown value preserved");
    unknown.Deployment = DeploymentMode.SingleFile;
    var reparsedUnknown = VbpProject.Parse(unknown.Serialize());
    Assert(reparsedUnknown.Deployment == DeploymentMode.SingleFile,
        "explicit choice wins over unknown line");

    // Build command: default passes no flag, other modes pass
    // --deploy <name> (both vb7c.dll and vb7c.exe forms).
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "DeployApp");
        var service = new BuildService();
        var plainCommand = service.BuildCommand(session, "/tools/vb7c.dll");
        Assert(!plainCommand.Arguments.Contains("--deploy"),
            "default Make command has no --deploy");
        session.SetDeployment(DeploymentMode.SingleFile);
        var deployCommand = service.BuildCommand(session, "/tools/vb7c.dll");
        Assert(deployCommand.Arguments.TakeLast(2).SequenceEqual(
                   new[] { "--deploy", "single-file" }),
            "dll form carries --deploy");
        var exeCommand = service.BuildCommand(session, @"C:\tools\vb7c.exe");
        Assert(exeCommand.Arguments.TakeLast(2).SequenceEqual(
                   new[] { "--deploy", "single-file" }),
            "exe form carries --deploy");
        session.SaveAll();
        var reopened = ProjectSession.Open(session.ProjectPath);
        Assert(reopened.Project.Deployment == DeploymentMode.SingleFile,
            "deployment persists through SaveAll/reopen");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

// ---- 8. first Windows user test fixes --------------------------------------

Check("startup: cancel starts empty, open/create give a session", () =>
{
    var cancelled = StartupFlow.Cancelled();
    Assert(cancelled.IsEmpty && cancelled.Session is null,
        "cancelled startup dialog = empty IDE, not exit");

    var dir = NewTempDir();
    try
    {
        var created = StartupFlow.Create(dir, "StartApp");
        Assert(!created.IsEmpty &&
               created.Session!.Project.Name == "StartApp",
            "create at startup");
        var opened = StartupFlow.Open(created.Session!.ProjectPath);
        Assert(!opened.IsEmpty &&
               opened.Session!.Documents.Count == 1,
            "open existing at startup");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("open existing: missing .vbp / missing item files are clear", () =>
{
    var dir = NewTempDir();
    try
    {
        try
        {
            ProjectSession.Open(Path.Combine(dir, "Nope.vbp"));
            throw new InvalidOperationException("open should have failed");
        }
        catch (FileNotFoundException ex)
        {
            Assert(ex.Message.Contains("Project file not found"),
                "missing .vbp message: " + ex.Message.Split('\n')[0]);
        }

        var session = ProjectSession.CreateNew(dir, "BrokenApp");
        File.Delete(Path.Combine(dir, "Form1.frm"));
        try
        {
            ProjectSession.Open(session.ProjectPath);
            throw new InvalidOperationException("open should have failed");
        }
        catch (FileNotFoundException ex)
        {
            Assert(ex.Message.Contains("Form1.frm") &&
                   ex.Message.Contains("missing"),
                "missing item listed: " + ex.Message.Replace("\n", " / "));
        }
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("new project overwrite: conflicts named, cancel keeps, overwrite replaces", () =>
{
    var dir = NewTempDir();
    try
    {
        var first = ProjectSession.CreateNew(dir, "SameApp");
        var vbpPath = first.ProjectPath;
        var frmPath = Path.Combine(dir, "Form1.frm");
        File.AppendAllText(vbpPath, "' user edit marker\n");
        var vbpBefore = File.ReadAllText(vbpPath);
        var frmBefore = File.ReadAllText(frmPath);

        var conflicts = ProjectTemplate.FindConflicts(dir, "SameApp");
        Assert(conflicts.Count == 2 &&
               conflicts.Any(c => c.EndsWith("SameApp.vbp")) &&
               conflicts.Any(c => c.EndsWith("Form1.frm")),
            "both template files reported as conflicts");
        Assert(ProjectTemplate.FindConflicts(
                   Path.Combine(dir, "elsewhere"), "SameApp").Count == 0,
            "empty folder has no conflicts");

        // Cancel path: no overwrite flag -> throws, files untouched.
        AssertThrows<IOException>(
            () => ProjectSession.CreateNew(dir, "SameApp"),
            "create over existing without confirmation throws");
        Assert(File.ReadAllText(vbpPath) == vbpBefore &&
               File.ReadAllText(frmPath) == frmBefore,
            "cancel leaves existing project untouched");

        // Overwrite path: template replaces both files.
        var second = ProjectSession.CreateNew(
            dir, "SameApp", overwrite: true);
        Assert(!File.ReadAllText(vbpPath).Contains("user edit marker"),
            "overwrite replaces the .vbp");
        Assert(second.Project.Name == "SameApp" && !second.IsDirty,
            "overwritten project opens clean");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("output layout: intermediates under obj/, bin/ runtime only", () =>
{
    var input = Path.Combine("proj", "Project1.vbp");
    var bin = Path.Combine("proj", "bin");
    Assert(BuildOutputLayout.IntermediateDirectory(input) ==
           Path.Combine(Path.GetFullPath("proj"), "obj"),
        "obj/ next to the project");
    Assert(BuildOutputLayout.GeneratedSourcePath(
               input, bin, "Project1") ==
           Path.Combine(Path.GetFullPath("proj"), "obj", "Project1.cs"),
        "generated C# defaults to obj/");
    Assert(BuildOutputLayout.GeneratedSourcePath(
               input, bin, "Project1", keepInOutput: true) ==
           Path.Combine(bin, "Project1.cs"),
        "keep-generated opt-in puts the .cs in the output folder");
    Assert(BuildOutputLayout.PublishTempDirectory(input, "abc")
               .StartsWith(Path.Combine(
                   Path.GetFullPath("proj"), "obj") +
                   Path.DirectorySeparatorChar),
        "publish temp project/staging under obj/");

    var framework = BuildOutputLayout.FrameworkOutputFiles(
        "Project1", winForms: true);
    Assert(framework.SequenceEqual(new[]
    {
        "Project1.exe", "Project1.dll",
        "Project1.runtimeconfig.json", "Project1.deps.json",
        "VB7.Runtime.dll", "VB7.WinForms.dll",
    }), "framework bin/ is exactly the runnable files");
    Assert(!framework.Any(f => f.EndsWith(".cs")),
        "no generated source in bin/");

    // Stale cleanup only removes vb7c-generated files.
    var dir = NewTempDir();
    try
    {
        var stale = Path.Combine(dir, "Project1.cs");
        File.WriteAllText(stale,
            BuildOutputLayout.GeneratedHeader + "\n// stale\n");
        Assert(BuildOutputLayout.RemoveStaleGeneratedSource(
                   dir, "Project1") && !File.Exists(stale),
            "stale generated .cs removed from bin/");
        File.WriteAllText(stale, "// hand-written\n");
        Assert(!BuildOutputLayout.RemoveStaleGeneratedSource(
                   dir, "Project1") && File.Exists(stale),
            "hand-written .cs is never deleted");
    }
    finally { Directory.Delete(dir, recursive: true); }

    // VB7KeepGenerated .vbp key: default writes nothing, opt-in
    // round-trips, build command carries --keep-generated.
    var plain = "Type=Exe\nForm=Form1.frm\nName=\"Project1\"\n" +
                "Startup=\"Form1\"\n";
    var project = VbpProject.Parse(plain);
    Assert(!project.KeepGenerated &&
           project.Serialize() == plain,
        "default: no VB7KeepGenerated key, byte-identical");
    project.KeepGenerated = true;
    var withKey = project.Serialize();
    Assert(withKey.Contains("VB7KeepGenerated=1"), "key written");
    Assert(VbpProject.Parse(withKey).KeepGenerated,
        "key parsed back");
    var reparsed = VbpProject.Parse(withKey);
    reparsed.KeepGenerated = false;
    Assert(!reparsed.Serialize().Contains("VB7KeepGenerated"),
        "back to default drops the key");

    var sessionDir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(sessionDir, "KeepApp");
        var service = new BuildService();
        Assert(!service.BuildCommand(session, "/tools/vb7c.dll")
                   .Arguments.Contains("--keep-generated"),
            "default Make command has no --keep-generated");
        session.SetKeepGenerated(true);
        Assert(service.BuildCommand(session, "/tools/vb7c.dll")
                   .Arguments.Contains("--keep-generated"),
            "opt-in Make command carries --keep-generated");
        session.SaveAll();
        Assert(ProjectSession.Open(session.ProjectPath)
                   .Project.KeepGenerated,
            "keep-generated persists through SaveAll/reopen");
    }
    finally { Directory.Delete(sessionDir, recursive: true); }
});

Check("Make output contents: bin/ runtime only, generated in obj/", () =>
{
    var vb7c = FindVb7c();
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "MakeApp");
        var bin = session.DefaultOutputDirectory;
        Directory.CreateDirectory(bin);
        // A stale generated .cs from an older vb7c sits in bin/.
        File.WriteAllText(Path.Combine(bin, "MakeApp.cs"),
            BuildOutputLayout.GeneratedHeader + "\n// stale\n");

        var service = new BuildService();
        var (exitCode, output) = service.RunAsync(
                service.BuildCommand(session, vb7c))
            .GetAwaiter().GetResult();
        Assert(exitCode == 0, "vb7c Make succeeds: " +
               output.Replace("\n", " / "));
        var binFiles = Directory.GetFiles(bin)
            .Select(Path.GetFileName).OrderBy(f => f).ToArray();
        var expected = BuildOutputLayout
            .FrameworkOutputFiles("MakeApp", winForms: true)
            .OrderBy(f => f).ToArray();
        Assert(binFiles.SequenceEqual(expected),
            "bin/ holds exactly the runnable files, got: " +
            string.Join(", ", binFiles));
        var generated = Path.Combine(dir, "obj", "MakeApp.cs");
        Assert(File.Exists(generated) &&
               File.ReadAllText(generated).StartsWith(
                   BuildOutputLayout.GeneratedHeader),
            "generated C# is in obj/ next to the project");
        Assert(output.Contains("generated: " + generated),
            "vb7c reports the obj/ generated path");

        // Opt-in: --keep-generated keeps the .cs in bin/.
        session.SetKeepGenerated(true);
        var (keepExit, keepOutput) = service.RunAsync(
                service.BuildCommand(session, vb7c))
            .GetAwaiter().GetResult();
        Assert(keepExit == 0, "keep-generated Make succeeds: " +
               keepOutput.Replace("\n", " / "));
        Assert(File.Exists(Path.Combine(bin, "MakeApp.cs")),
            "opt-in keeps generated C# in bin/");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

// ---- 9. source control (Git v1) ---------------------------------------------

Check("git status parsing: branch/ahead/behind/entries/rename/quoted", () =>
{
    var (branch, ahead, behind, entries) = GitService.ParsePorcelain(
        "## main...origin/main [ahead 1, behind 2]\n" +
        " M Form1.frm\n" +
        "M  Project1.vbp\n" +
        "?? NewModule.bas\n" +
        "A  Added.cls\n" +
        " D Deleted.bas\n" +
        "R  Old.frm -> New.frm\n" +
        "?? \"with space.bas\"\n");
    Assert(branch == "main" && ahead == 1 && behind == 2,
        "branch header parsed");
    Assert(entries.Count == 7, "all entries parsed");
    Assert(entries[0].Marker == "M" && entries[0].Path == "Form1.frm",
        "worktree-modified marker");
    Assert(entries[2].IsUntracked && entries[2].Marker == "?",
        "untracked marker");
    Assert(entries[3].Marker == "A", "added marker");
    Assert(entries[4].Marker == "D", "deleted marker");
    Assert(entries[5].Marker == "R" &&
           entries[5].OriginalPath == "Old.frm" &&
           entries[5].Path == "New.frm", "rename parsed");
    Assert(entries[6].Path == "with space.bas", "quoted path unquoted");

    var (freshBranch, _, _, freshEntries) = GitService.ParsePorcelain(
        "## No commits yet on main\n?? Form1.frm\n");
    Assert(freshBranch == "main" && freshEntries.Count == 1,
        "fresh repository header");
    var (detached, _, _, _) = GitService.ParsePorcelain(
        "## HEAD (no branch)\n");
    Assert(detached is null, "detached HEAD has no branch");
    var (clean, cleanAhead, _, cleanEntries) =
        GitService.ParsePorcelain("## feature/x\n");
    Assert(clean == "feature/x" && cleanAhead == 0 &&
           cleanEntries.Count == 0, "clean branch, no upstream");

    var status = new GitRepoStatus(true, "/repo", "main", 1, 0,
        entries, HasRemote: true);
    Assert(status.IsDirty && status.StatusText.Contains("main") &&
           status.StatusText.Contains("↑1"), "status-bar text");
    Assert(status.MarkerFor("Form1.frm", "/repo") == "M",
        "marker lookup by project-relative path");
    Assert(status.MarkerFor("Unchanged.bas", "/repo") is null,
        "unchanged file has no marker");
    Assert(!GitRepoStatus.NotARepository.IsRepository &&
           GitRepoStatus.NotARepository.StatusText == "",
        "not-a-repository status is empty");
});

Check("git .gitignore: content, create, append-missing, idempotent", () =>
{
    Assert(GitService.GitIgnoreContent.Contains("bin/\n") &&
           GitService.GitIgnoreContent.Contains("obj/\n"),
        "bin/ and obj/ excluded");
    var dir = NewTempDir();
    try
    {
        Assert(GitService.EnsureGitIgnore(dir), "created when absent");
        var created = File.ReadAllText(Path.Combine(dir, ".gitignore"));
        Assert(created == GitService.GitIgnoreContent, "exact content");
        Assert(!GitService.EnsureGitIgnore(dir),
            "second call changes nothing");

        File.WriteAllText(Path.Combine(dir, ".gitignore"),
            "*.tmp\nbin/\n");
        Assert(GitService.EnsureGitIgnore(dir),
            "missing entries appended");
        var appended = File.ReadAllText(Path.Combine(dir, ".gitignore"));
        Assert(appended.Contains("*.tmp") && appended.Contains("obj/"),
            "user lines kept, obj/ added");
        Assert(appended.Split("bin/").Length == 2,
            "existing bin/ not duplicated");
        Assert(!GitService.EnsureGitIgnore(dir), "append is idempotent");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("git command construction", () =>
{
    Assert(GitService.StatusArguments().SequenceEqual(
        new[] { "status", "--porcelain=v1", "--branch" }), "status");
    Assert(GitService.InitArguments().SequenceEqual(
        new[] { "init" }), "init");
    Assert(GitService.StageAllArguments().SequenceEqual(
        new[] { "add", "-A", "--", "." }), "stage project folder");
    Assert(GitService.CommitArguments("msg with spaces").SequenceEqual(
        new[] { "commit", "-m", "msg with spaces" }),
        "commit message is one argument");
    Assert(GitService.PushArguments().SequenceEqual(
        new[] { "push" }), "push");
    Assert(GitService.PullArguments().SequenceEqual(
        new[] { "pull", "--ff-only" }), "pull is fast-forward only");
});

Check("git temp repo: init/status/commit/push-without-remote", () =>
{
    var git = new GitService();
    if (!git.IsGitAvailableAsync().GetAwaiter().GetResult())
    {
        Console.WriteLine("  (git CLI not available; " +
                          "integration part skipped)");
        return;
    }
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "GitApp");
        Assert(GitService.FindRepositoryRoot(dir) is null,
            "not a repository before init");
        var before = git.GetStatusAsync(dir).GetAwaiter().GetResult();
        Assert(!before.IsRepository, "status before init");

        git.InitializeRepositoryAsync(dir).GetAwaiter().GetResult();
        Assert(GitService.FindRepositoryRoot(dir) == dir,
            "repository root found after init");
        Assert(File.Exists(Path.Combine(dir, ".gitignore")),
            ".gitignore written by init");
        // Local identity for the temp repo only.
        git.RunGitAsync(dir, new[] { "config", "user.email",
            "vb7-test@example.invalid" }).GetAwaiter().GetResult();
        git.RunGitAsync(dir, new[] { "config", "user.name",
            "VB7 Test" }).GetAwaiter().GetResult();

        // Build output must not show up as changes.
        Directory.CreateDirectory(Path.Combine(dir, "bin"));
        File.WriteAllText(Path.Combine(dir, "bin", "GitApp.exe"), "x");
        Directory.CreateDirectory(Path.Combine(dir, "obj"));
        File.WriteAllText(Path.Combine(dir, "obj", "GitApp.cs"), "x");

        var dirty = git.GetStatusAsync(dir).GetAwaiter().GetResult();
        Assert(dirty.IsRepository && dirty.IsDirty,
            "dirty after init");
        Assert(dirty.Entries.All(e =>
                   !e.Path.StartsWith("bin/") &&
                   !e.Path.StartsWith("obj/")),
            "bin/obj excluded by .gitignore");
        Assert(dirty.MarkerFor("Form1.frm", dir) == "?",
            "new form marked untracked");
        Assert(!dirty.HasRemote, "no remote in temp repo");

        git.CommitAllAsync(dir, "Initial commit")
            .GetAwaiter().GetResult();
        var clean = git.GetStatusAsync(dir).GetAwaiter().GetResult();
        Assert(clean.IsRepository && !clean.IsDirty &&
               clean.Branch is not null,
            "clean after commit, branch known: " + clean.StatusText);

        // Modify a tracked file: marker becomes M.
        File.AppendAllText(Path.Combine(dir, "Form1.frm"), "\n");
        var modified = git.GetStatusAsync(dir).GetAwaiter().GetResult();
        Assert(modified.MarkerFor("Form1.frm", dir) == "M",
            "modified marker after edit");

        // Push without a remote: clear message, no crash.
        try
        {
            git.PushAsync(dir).GetAwaiter().GetResult();
            throw new InvalidOperationException("push should fail");
        }
        catch (InvalidOperationException ex)
        {
            Assert(ex.Message.Contains("No Git remote"),
                "push without remote explains itself");
        }
        _ = session;
    }
    finally { Directory.Delete(dir, recursive: true); }
});

static string FindVb7c()
{
    var dir = new DirectoryInfo(AppContext.BaseDirectory);
    while (dir is not null)
    {
        foreach (var config in new[] { "Release", "Debug" })
        {
            var candidate = Path.Combine(dir.FullName, "src", "vb7c",
                "bin", config, "net10.0", "vb7c.dll");
            if (File.Exists(candidate)) return candidate;
        }
        dir = dir.Parent;
    }
    throw new FileNotFoundException(
        "vb7c.dll not found above " + AppContext.BaseDirectory +
        " (build VB7.slnx first)");
}

// ---- 10. right-panel activation (2026-12-13 Windows test) -------------
// "Toolbox visible but unusable, Object Inspector unusable": the
// active view was learned only from TabControl.SelectedIndexChanged,
// which does not fire for the first tab (startup form). Opening a
// document must activate it explicitly, and the palette/inspector
// state must follow every transition.
Check("right panel: palette/inspector follow active view kind", () =>
{
    var design = RightPanelState.Resolve(true, ActiveViewKind.FormDesign);
    Assert(design is { PanelVisible: true, PaletteEnabled: true,
                       InspectorBound: true, HintVisible: false },
        "form Design tab: palette enabled, inspector bound, no hint");
    foreach (var kind in new[]
             {
                 ActiveViewKind.None, ActiveViewKind.FormCode,
                 ActiveViewKind.CodeOnly,
             })
    {
        var state = RightPanelState.Resolve(true, kind);
        Assert(state is { PanelVisible: true, PaletteEnabled: false,
                          InspectorBound: false, HintVisible: true },
            $"{kind}: visible but disabled with hint");
    }
    var hidden = RightPanelState.Resolve(false, ActiveViewKind.FormDesign);
    Assert(!hidden.PanelVisible && hidden.PaletteEnabled,
        "View > Toolbox off hides panel, state still resolves");
});

Check("active document tracker: open activates without tab event", () =>
{
    var tracker = new ActiveDocumentTracker<string>();
    Assert(tracker.Active is null, "empty IDE: nothing active");
    // Startup form opened from the constructor: no
    // SelectedIndexChanged ever fires for this first tab.
    tracker.Opened("Form1-design");
    Assert(tracker.Active == "Form1-design",
        "opened document is active immediately");
    tracker.Opened("Module1");
    Assert(tracker.Active == "Module1", "opening another activates it");
    tracker.Selected("Form1-design"); // tab switch back
    Assert(tracker.Active == "Form1-design", "tab switch follows");
    tracker.Selected("Form1-design"); // re-open already-selected tab
    Assert(tracker.Active == "Form1-design", "re-select is stable");
    tracker.Closed("Module1", "Form1-design"); // closing inactive doc
    Assert(tracker.Active == "Form1-design",
        "closing inactive document keeps active");
    tracker.Closed("Form1-design", "Module1"); // closing active doc
    Assert(tracker.Active == "Module1", "close falls back to selected tab");
    tracker.Closed("Module1", null);
    Assert(tracker.Active is null, "last close empties");
    tracker.Opened("Form2-design");
    tracker.Cleared(); // project switch
    Assert(tracker.Active is null, "cleared on project switch");
});


// ---- version information (VB6 Make tab) ---------------------------------
Check("version info: .vbp VB6 keys round-trip + defaults write none", () =>
{
    var plain = VbpProject.Parse(
        "Type=Exe\nForm=Form1.frm\nName=\"Project1\"\n");
    Assert(plain.Version.FileVersionText == "1.0.0" &&
           !plain.AutoIncrementVersion, "defaults 1.0.0, no auto-inc");
    Assert(!plain.Serialize().Contains("MajorVer"),
        "default version writes no keys (plain VB6 .vbp)");

    var vb6 = VbpProject.Parse(
        "Type=Exe\nForm=Form1.frm\nName=\"Project1\"\n" +
        "MajorVer=2\nMinorVer=3\nRevisionVer=4\n" +
        "VersionCompanyName=\"Acme\"\n" +
        "VersionFileDescription=\"My App\"\n" +
        "VersionLegalCopyright=\"Copyright 2026 Acme\"\n" +
        "VersionProductName=\"MyApp\"\n" +
        "VB7ProductVersion=\"2.3.4-beta\"\n" +
        "VB7AutoIncrementVersion=1\n");
    Assert(vb6.Version.FileVersionText == "2.3.4", "VB6 version parsed");
    Assert(vb6.Version.Company == "Acme" &&
           vb6.Version.FileDescription == "My App" &&
           vb6.Version.EffectiveProductVersion == "2.3.4-beta",
        "VB6 Version* strings parsed");
    Assert(vb6.AutoIncrementVersion, "auto-increment flag parsed");
    var roundTrip = VbpProject.Parse(vb6.Serialize());
    Assert(roundTrip.Version == vb6.Version &&
           roundTrip.AutoIncrementVersion,
        "version keys round-trip");

    vb6.SetVersion(vb6.Version with { Company = "NewCo" },
        autoIncrement: false);
    var edited = vb6.Serialize();
    Assert(edited.Contains("VersionCompanyName=\"NewCo\"") &&
           !edited.Contains("VB7AutoIncrementVersion"),
        "edited company written, auto-inc key removed when off");

    Assert(VersionInfo.ParseVersionText("1.0.0") == (1, 0, 0),
        "parse 1.0.0");
    Assert(VersionInfo.ParseVersionText("2.3") == (2, 3, 0),
        "parse 2.3");
    Assert(VersionInfo.ParseVersionText("x.y") is null,
        "bad version rejected");
});

Check("version info: auto-increment logic", () =>
{
    var project = VbpProject.Parse(
        "Name=\"P\"\nMajorVer=1\nMinorVer=0\nRevisionVer=0\n" +
        "VB7AutoIncrementVersion=1\n");
    project.IncrementRevision();
    Assert(project.Version.FileVersionText == "1.0.1",
        "revision increments 1.0.0 -> 1.0.1");
    Assert(project.Serialize().Contains("RevisionVer=1"),
        "incremented revision serialized");
    project.IncrementRevision();
    Assert(project.Version.FileVersionText == "1.0.2",
        "and again -> 1.0.2");
});

Check("version info: embedded in compiled dll metadata", () =>
{
    var version = new VersionInfo(2, 3, 4,
        Company: "Acme", FileDescription: "My App",
        Copyright: "Copyright 2026 Acme", ProductName: "MyApp",
        ProductVersion: "2.3.4-beta");
    var result = VbCompiler.CompileProject(
        new[]
        {
            new ModuleInput(
                "Public Function Answer() As Long\n    Answer = 42\nEnd Function\n", "Mod1",
                ModuleKind.Standard),
        },
        "VersionCheck", new CompileOptions(Version: version));
    Assert(result.GeneratedCSharp.Contains("AssemblyFileVersion(\"2.3.4.0\")"),
        "generated C# carries version attributes (publish path too)");
    var dllPath = Path.Combine(Path.GetTempPath(),
        "vb7-versioncheck-" + Guid.NewGuid().ToString("N") + ".dll");
    try
    {
        File.WriteAllBytes(dllPath, result.Dll);
        var info = System.Diagnostics.FileVersionInfo
            .GetVersionInfo(dllPath);
        Assert(info.FileVersion == "2.3.4.0",
            $"FileVersion in PE version resource (got '{info.FileVersion}')");
        Assert(info.CompanyName == "Acme",
            $"CompanyName (got '{info.CompanyName}')");
        Assert(info.ProductName == "MyApp",
            $"ProductName (got '{info.ProductName}')");
        Assert(info.FileDescription == "My App",
            $"FileDescription (got '{info.FileDescription}')");
        Assert(info.LegalCopyright == "Copyright 2026 Acme",
            $"LegalCopyright (got '{info.LegalCopyright}')");
    }
    finally
    {
        try { File.Delete(dllPath); } catch { /* best effort */ }
    }
    // Publish project must not duplicate the attributes.
    Assert(DeploymentPublish.ProjectXml("X", "r.dll", "w.dll")
            .Contains("<GenerateAssemblyInfo>false</GenerateAssemblyInfo>"),
        "publish project disables SDK assembly-info generation");
});

// Regression (2026-12-13 Windows test): version info entered in
// Project Properties did not show in Project1.exe file properties,
// because the framework apphost template has no resource directory
// and assembly attributes alone create no Win32 version resource.
// The exe itself must carry VERSIONINFO in every deployment mode.
static string VersionString(PeVersionInfo? info, string key) =>
    info is not null && info.Strings.TryGetValue(key, out var value)
        ? value : "<missing>";

static VersionInfo SampleVersion() => new(2, 3, 4,
    Comments: "A comment", Company: "Acme Corp",
    FileDescription: "My App", Copyright: "Copyright 2026 Acme",
    Trademark: "AcmeTM", ProductName: "MyApp",
    ProductVersion: "2.3.4-beta");

static void AssertSampleVersion(PeVersionInfo? info, string fileName)
{
    Assert(info is not null, "PE carries a VERSIONINFO resource");
    Assert(VersionString(info, "FileDescription") == "My App",
        "FileDescription in exe");
    Assert(VersionString(info, "CompanyName") == "Acme Corp",
        "CompanyName in exe");
    Assert(VersionString(info, "ProductName") == "MyApp",
        "ProductName in exe");
    Assert(VersionString(info, "LegalCopyright") ==
           "Copyright 2026 Acme", "LegalCopyright in exe");
    Assert(VersionString(info, "LegalTrademarks") == "AcmeTM",
        "LegalTrademarks in exe");
    Assert(VersionString(info, "Comments") == "A comment",
        "Comments in exe");
    Assert(VersionString(info, "FileVersion") == "2.3.4.0",
        "FileVersion string in exe");
    Assert(VersionString(info, "ProductVersion") == "2.3.4-beta",
        "ProductVersion string in exe");
    Assert(VersionString(info, "InternalName") == fileName,
        "InternalName is the final exe name");
    Assert(VersionString(info, "OriginalFilename") == fileName,
        "OriginalFilename is the final exe name");
    Assert(info!.FixedFileVersion == "2.3.4.0",
        "fixed FileVersion in exe");
    Assert(info.FixedProductVersion == "2.3.4.0",
        "fixed ProductVersion in exe");
}

Check("version info: stamped into framework apphost exe", () =>
{
    var plain = VbCompiler.CreateAppHost("Project1.dll");
    Assert(PeVersionResource.TryRead(plain) is null,
        "bare apphost template has no version resource (the bug)");
    var stamped = VbCompiler.CreateAppHost(
        "Project1.dll", SampleVersion(), "Fancy.exe");
    var info = PeVersionResource.TryRead(stamped);
    AssertSampleVersion(info, "Fancy.exe");
    Assert(info!.Sections.Contains(".rsrc"), ".rsrc section added");
    Assert(info.Subsystem == 2, "GUI subsystem kept");
    var plainInfo = PeVersionResource.TryRead(
        PeVersionResource.Stamp(plain, new VersionInfo(),
            "Project1.exe", "Project1"));
    Assert(info.EntryPointRva == plainInfo!.EntryPointRva &&
           info.EntryPointRva != 0, "entry point unchanged");
    Assert(System.Text.Encoding.UTF8.GetString(stamped)
               .Contains("Project1.dll\0"),
        "embedded dll name intact (apphost still launches the dll)");
    Assert(VersionString(plainInfo, "FileVersion") == "1.0.0.0" &&
           VersionString(plainInfo, "FileDescription") == "Project1",
        "default version stamps 1.0.0 + project name");
});

Check("version info: re-stamp keeps bundle overlay in place", () =>
{
    // Single-file shape: .rsrc section + bundle overlay after the
    // sections. A bigger version tree must append a new section
    // without moving the overlay (its offset is embedded in the
    // host), and existing resources must survive.
    var stamped = VbCompiler.CreateAppHost(
        "Project1.dll", SampleVersion(), "Project1.exe");
    var overlay = new byte[100_000];
    for (var i = 0; i < overlay.Length; i++)
        overlay[i] = (byte)(i % 251);
    var withOverlay = stamped.Concat(overlay).ToArray();
    var longVersion = SampleVersion() with
    {
        Company = new string('C', 600),
        FileDescription = new string('D', 600),
    };
    var restamped = PeVersionResource.Stamp(
        withOverlay, longVersion, "Project1.exe", "Project1");
    Assert(restamped.Length > withOverlay.Length,
        "oversized tree appended a section");
    Assert(restamped.AsSpan(stamped.Length, overlay.Length)
               .SequenceEqual(overlay),
        "bundle overlay bytes unmoved");
    var info = PeVersionResource.TryRead(restamped);
    Assert(VersionString(info, "CompanyName") == new string('C', 600),
        "re-stamped fields read back");
    Assert(info!.EntryPointRva ==
           PeVersionResource.TryRead(stamped)!.EntryPointRva,
        "entry point unchanged after append");
});

Check("version info: vb7c Make stamps exe + dll (ExeName, auto-inc)", () =>
{
    var vb7c = FindVb7c();
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "MakeApp");
        session.SetExeName("Fancy.exe");
        session.SetVersionInfo(SampleVersion(), autoIncrement: true);
        session.SaveAll();
        var service = new BuildService();
        var (exitCode, output) = service.RunAsync(
                service.BuildCommand(session, vb7c))
            .GetAwaiter().GetResult();
        Assert(exitCode == 0, "vb7c Make succeeds: " +
               output.Replace("\n", " / "));
        var bin = session.DefaultOutputDirectory;
        // vb7c writes MakeApp.exe; the IDE renames to Fancy.exe.
        // The stamped InternalName must already be the final name,
        // and auto-increment must be reflected (2.3.4 -> 2.3.5).
        var exeInfo = PeVersionResource.TryRead(
            File.ReadAllBytes(Path.Combine(bin, "MakeApp.exe")));
        Assert(VersionString(exeInfo, "InternalName") == "Fancy.exe" &&
               VersionString(exeInfo, "OriginalFilename") == "Fancy.exe",
            "exe carries final ExeName");
        Assert(VersionString(exeInfo, "FileVersion") == "2.3.5.0" &&
               VersionString(exeInfo, "CompanyName") == "Acme Corp" &&
               VersionString(exeInfo, "FileDescription") == "My App" &&
               VersionString(exeInfo, "ProductName") == "MyApp" &&
               VersionString(exeInfo, "LegalCopyright") ==
                   "Copyright 2026 Acme",
            "exe carries auto-incremented version info");
        var dllInfo = PeVersionResource.TryRead(
            File.ReadAllBytes(Path.Combine(bin, "MakeApp.dll")));
        Assert(VersionString(dllInfo, "InternalName") == "MakeApp.dll" &&
               VersionString(dllInfo, "FileVersion") == "2.3.5.0",
            "dll beside the exe carries it too");
        Assert(File.ReadAllText(session.ProjectPath)
                   .Contains("RevisionVer=5"),
            ".vbp revision auto-incremented after successful Make");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("version info: single-file publish exe stamped, manifest kept", () =>
{
    var vb7c = FindVb7c();
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "SingleApp");
        session.SetVersionInfo(SampleVersion(), autoIncrement: false);
        session.SetDeployment(DeploymentMode.SingleFile);
        session.SaveAll();
        var service = new BuildService();
        var (exitCode, output) = service.RunAsync(
                service.BuildCommand(session, vb7c))
            .GetAwaiter().GetResult();
        Assert(exitCode == 0, "single-file Make succeeds: " +
               output.Replace("\n", " / "));
        var exe = Path.Combine(
            session.DefaultOutputDirectory, "SingleApp.exe");
        var info = PeVersionResource.TryRead(File.ReadAllBytes(exe));
        AssertSampleVersion(info, "SingleApp.exe");
        Assert(info!.ResourceTypes.Contains(24),
            "manifest resource preserved through stamping");
    }
    finally { Directory.Delete(dir, recursive: true); }
});


// ---- external references (DLL/OCX, 2026-12-13) ---------------------------

static string BuildTestControlAssembly(string directory)
{
    // A real external .NET control assembly, built in-test with
    // Roslyn against the WindowsDesktop targeting pack: one WinForms
    // control (enum/string/int properties + custom event) and one
    // plain type for DotNet.Call.
    var source = """
        using System;
        using System.Windows.Forms;
        namespace Acme.Controls
        {
            public enum GaugeStyle { Flat, Round }
            public class Gauge : Control
            {
                public int Value { get; set; }
                public string Label { get; set; } = "";
                public GaugeStyle Style { get; set; }
                public event EventHandler? ValueChanged;
                public void RaiseValueChanged() =>
                    ValueChanged?.Invoke(this, EventArgs.Empty);
            }
            public class Calculator
            {
                public static int Add(int a, int b) => a + b;
                public int Multiply(int a, int b) => a * b;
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
            "WindowsDesktop ref pack not found for test assembly");
    foreach (var dll in Directory.GetFiles(refDir, "*.dll"))
        references.Add(Microsoft.CodeAnalysis.MetadataReference
            .CreateFromFile(dll));
    var compilation = Microsoft.CodeAnalysis.CSharp.CSharpCompilation.Create(
        "AcmeControls",
        new[] { Microsoft.CodeAnalysis.CSharp.CSharpSyntaxTree
            .ParseText(source) },
        references,
        new Microsoft.CodeAnalysis.CSharp.CSharpCompilationOptions(
            Microsoft.CodeAnalysis.OutputKind.DynamicallyLinkedLibrary));
    var path = Path.Combine(directory, "AcmeControls.dll");
    using (var stream = File.Create(path))
    {
        var emit = compilation.Emit(stream);
        if (!emit.Success)
            throw new InvalidOperationException(
                "test assembly failed: " + string.Join("; ",
                    emit.Diagnostics
                        .Where(d => d.Severity ==
                            Microsoft.CodeAnalysis.DiagnosticSeverity.Error)
                        .Select(d => d.ToString())));
    }
    return path;
}

var refTempDir = Directory.CreateDirectory(Path.Combine(
    Path.GetTempPath(), "vb7-refs-" + Guid.NewGuid().ToString("N"))).FullName;
var acmeDll = BuildTestControlAssembly(refTempDir);

Check("references: VB6 Reference/Object + VB7 lines round-trip", () =>
{
    var text =
        "Type=Exe\n" +
        "Reference=*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#" +
            "C:\\WINDOWS\\system32\\stdole2.tlb#OLE Automation\n" +
        "Object={831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0; MSCOMCTL.OCX\n" +
        "VB7Reference=libs\\AcmeControls.dll\n" +
        "VB7Ocx=libs\\MSFLXGRD.OCX;MSFlexGrid\n" +
        "VB7Toolbox=libs\\AcmeControls.dll;Acme.Controls.Gauge\n" +
        "Form=Form1.frm\n" +
        "Name=\"Project1\"\n" +
        "Startup=\"Form1\"\n";
    var project = VbpProject.Parse(text);
    Assert(project.References.Count == 4,
        $"4 references parsed (got {project.References.Count})");
    var com = project.References[0];
    Assert(com.Kind == ReferenceKind.ComTypeLibrary &&
           com.Guid == "{00020430-0000-0000-C000-000000000046}" &&
           com.Version == "2.0" && com.Name == "OLE Automation",
        "VB6 Reference= parsed (guid/version/description)");
    var ocx = project.References[1];
    Assert(ocx.Kind == ReferenceKind.OcxControl &&
           ocx.Name == "MSCOMCTL" && ocx.Path == "MSCOMCTL.OCX",
        "VB6 Object= parsed as OCX reference");
    Assert(project.References[2].Kind == ReferenceKind.DotNetAssembly,
        "VB7Reference= parsed as .NET assembly");
    Assert(project.References[3].Kind == ReferenceKind.OcxControl &&
           project.References[3].Name == "MSFlexGrid",
        "VB7Ocx= parsed with control name");
    Assert(project.ToolboxControls.Count == 1 &&
           project.ToolboxControls[0].FullTypeName == "Acme.Controls.Gauge" &&
           project.ToolboxControls[0].FrmTypeName ==
               "VB7Ext.AcmeControls.Acme.Controls.Gauge",
        "VB7Toolbox= parsed, .frm type name formed");
    Assert(project.Serialize() == text,
        "unmodified references round-trip byte-for-byte");
    project.References.Remove(com);
    project.ToolboxControls.Clear();
    var edited = project.Serialize();
    Assert(!edited.Contains("stdole2") && !edited.Contains("VB7Toolbox"),
        "removed reference/toolbox lines disappear");
    project.References.Add(new ProjectReference(
        ReferenceKind.DotNetAssembly, "Other", "Other.dll"));
    Assert(project.Serialize().Contains("VB7Reference=Other.dll"),
        "added reference serialized");
});

Check("references: assembly catalog from metadata (no loading)", () =>
{
    var catalog = AssemblyCatalog.Read(acmeDll);
    Assert(catalog.AssemblyName == "AcmeControls", "assembly name");
    var gauge = catalog.FindType("Acme.Controls.Gauge");
    Assert(gauge is not null && gauge.IsControl && gauge.IsDesignable,
        "Gauge detected as designable WinForms control");
    Assert(gauge!.Properties.Any(p => p.Name == "Value" &&
           p.TypeName == "System.Int32"), "Value property from metadata");
    var style = gauge.Properties.First(p => p.Name == "Style");
    Assert(style.EnumChoices is ["Flat", "Round"],
        "enum property choices from metadata");
    Assert(gauge.Events.Contains("ValueChanged") &&
           gauge.Events.Contains("Click"),
        "custom + inherited WinForms events listed");
    Assert(gauge.Properties.Any(p => p.Name == "Text"),
        "inherited WinForms Text property listed");
    var calculator = catalog.FindType("Acme.Controls.Calculator");
    Assert(calculator is not null && !calculator.IsControl &&
           !calculator.IsDesignable, "plain type is not a control");
    var native = Path.Combine(refTempDir, "native.dll");
    File.WriteAllText(native, "not a PE file");
    AssertThrows<InvalidDataException>(
        () => AssemblyCatalog.Read(native),
        "native/corrupt dll rejected with clear error");
});

Check("references: session add/remove + toolbox + persistence", () =>
{
    var dir = Directory.CreateDirectory(Path.Combine(
        refTempDir, "proj")).FullName;
    var session = ProjectSession.CreateNew(dir, "RefProj");
    File.Copy(acmeDll, Path.Combine(dir, "AcmeControls.dll"));
    var reference = session.AddDotNetReference(
        Path.Combine(dir, "AcmeControls.dll"));
    Assert(reference.Path == "AcmeControls.dll",
        $"stored relative (got {reference.Path})");
    session.SetToolboxControl(new ToolboxControlEntry(
        reference.Path, "Acme.Controls.Gauge"), chosen: true);
    session.AddOcxReference(Path.Combine(dir, "MSFLXGRD.OCX"),
        "MSFlexGrid");
    var palette = session.CustomPaletteItems();
    Assert(palette.Any(i => i.IsCustom &&
           i.DisplayName == "Gauge" && i.Group == "Custom"),
        "chosen .NET control in Custom palette group");
    Assert(palette.Any(i => i.IsOcx && i.DisplayName == "MSFlexGrid"),
        "OCX entry in Custom palette group");
    var form = session.Documents.First(
        d => d.Designer is not null).Designer!;
    Assert(form.CustomControls.Any(i =>
           i.FullTypeName == "Acme.Controls.Gauge"),
        "descriptors synced into designer session");
    session.SaveAll();
    var reopened = ProjectSession.Open(
        Path.Combine(dir, "RefProj.vbp"));
    Assert(reopened.Project.References.Count == 2 &&
           reopened.Project.ToolboxControls.Count == 1,
        "references + toolbox choice persisted in .vbp");
    Assert(reopened.CustomPaletteItems().Count == 2,
        "palette rebuilt after reopen");
    var dotNet = reopened.Project.References.First(r =>
        r.Kind == ReferenceKind.DotNetAssembly);
    Assert(reopened.RemoveReference(dotNet),
        "remove .NET reference");
    Assert(reopened.Project.ToolboxControls.Count == 0,
        "toolbox entries of removed assembly go with it");
    Assert(reopened.CustomPaletteItems().Count == 1,
        "only the OCX entry remains");
});

Check("references: custom + OCX controls compile (WinForms)", () =>
{
    var formSource =
        "VERSION 5.00\n" +
        "Begin VB.Form Form1\n" +
        "   Caption         =   \"Form1\"\n" +
        "   ClientHeight    =   3600\n" +
        "   ClientWidth     =   4800\n" +
        "   Begin VB7Ext.AcmeControls.Acme.Controls.Gauge Gauge1\n" +
        "      Height          =   1215\n" +
        "      Left            =   240\n" +
        "      Top             =   240\n" +
        "      Width           =   2415\n" +
        "      Value           =   7\n" +
        "      Label           =   \"Speed\"\n" +
        "      Style           =   1\n" +
        "      NoSuchProp      =   3\n" +
        "   End\n" +
        "   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1\n" +
        "      Height          =   1215\n" +
        "      Left            =   240\n" +
        "      Top             =   1680\n" +
        "      Width           =   3615\n" +
        "      Caption         =   \"Grid\"\n" +
        "      Rows            =   5\n" +
        "   End\n" +
        "End\n" +
        "Attribute VB_Name = \"Form1\"\n" +
        "Option Explicit\n" +
        "Private Sub Gauge1_ValueChanged()\n" +
        "    Gauge1.Value = Gauge1.Value + 1\n" +
        "End Sub\n" +
        "Private Sub MSFlexGrid1_Click()\n" +
        "End Sub\n" +
        "Private Sub MSFlexGrid1_RowColChange()\n" +
        "End Sub\n";
    // .frm round-trip of the custom/OCX blocks.
    var doc = FrmParser.Parse(formSource);
    Assert(FrmSerializer.Serialize(doc).Contains(
               "Begin VB7Ext.AcmeControls.Acme.Controls.Gauge Gauge1"),
        "custom control block round-trips");
    var result = VbCompiler.CompileProject(
        new[] { new ModuleInput(formSource, "Form1", ModuleKind.Form) },
        "RefForm",
        new CompileOptions(WinForms: true, StartupForm: "Form1",
            ReferenceAssemblies: new[] { acmeDll }));
    var cs = result.GeneratedCSharp;
    Assert(cs.Contains("public Acme.Controls.Gauge Gauge1"),
        "field is the real custom type");
    Assert(cs.Contains("Gauge1.Value = 7"), "custom int property applied");
    Assert(cs.Contains("Gauge1.Label = \"Speed\""),
        "custom string property applied");
    Assert(cs.Contains("Gauge1.Style =") &&
           cs.Contains("GaugeStyle"),
        "custom enum property applied (named value)");
    Assert(cs.Contains("Gauge1.Left = 16"),
        "geometry converted twips -> px for custom control");
    Assert(cs.Contains("SetPropertyByName") &&
           cs.Contains("\"NoSuchProp\""),
        "unknown custom property set late-bound, not dropped");
    Assert(cs.Contains("VbOcxPlaceholder MSFlexGrid1") &&
           cs.Contains("OcxTypeName = \"MSFlexGridLib.MSFlexGrid\""),
        "OCX control compiles to placeholder");
    Assert(cs.Contains("MSFlexGrid1.Caption = \"Grid\""),
        "OCX common property applied");
    Assert(cs.Contains("Gauge1.ValueChanged +="),
        "custom event wired");
    Assert(cs.Contains("MSFlexGrid1.Click +="),
        "OCX common event wired");
    Assert(cs.Contains("RowColChange") && cs.Contains("not wired"),
        "OCX-specific event reported unwired, not faked");
    Assert(result.Dll.Length > 0, "compiled dll produced");
    // Missing reference = clear compile error, not a crash.
    AssertThrows<CompileException>(() => VbCompiler.CompileProject(
        new[] { new ModuleInput(formSource, "Form1", ModuleKind.Form) },
        "RefForm2",
        new CompileOptions(WinForms: true, StartupForm: "Form1")),
        "custom control without reference is a clear error");
});

Check("references: DotNet.Call/New on referenced assembly types", () =>
{
    var source =
        "Sub Main()\n" +
        "    Debug.Print DotNet.Call(\"Acme.Controls.Calculator\", \"Add\", 20, 22)\n" +
        "    Dim calc As Object\n" +
        "    Set calc = DotNet.New(\"Acme.Controls.Calculator\")\n" +
        "    Debug.Print calc.Multiply(6, 7)\n" +
        "End Sub\n";
    var result = VbCompiler.CompileProject(
        new[] { new ModuleInput(source, "Mod1", ModuleKind.Standard) },
        "RefCall",
        new CompileOptions(ReferenceAssemblies: new[] { acmeDll }));
    Assert(result.GeneratedCSharp.Contains(
               "Acme.Controls.Calculator.Add"),
        "lowered to a direct call, no reflection");
    var context = new System.Runtime.Loader.AssemblyLoadContext(
        "vb7-refcall", isCollectible: true);
    context.Resolving += (ctx, name) =>
    {
        var candidate = Path.Combine(refTempDir, name.Name + ".dll");
        if (!File.Exists(candidate)) return null;
        using var stream = File.OpenRead(candidate);
        return ctx.LoadFromStream(stream);
    };
    var assembly = context.LoadFromStream(
        new MemoryStream(result.Dll));
    var main = assembly.GetType("Program")!.GetMethod("Main")!;
    var oldOut = Console.Out;
    var capture = new StringWriter();
    try
    {
        Console.SetOut(capture);
        main.Invoke(null, null);
    }
    finally
    {
        Console.SetOut(oldOut);
    }
    var output = capture.ToString();
    Assert(output.Contains("42"),
        $"referenced static + instance calls ran (got: {output.Trim()})");
});


// ---- icons (2026-12-13) -------------------------------------------------
//
// Project icon (VB7Icon= in .vbp), form icon (VB7Icon property in
// .frm), exe RT_ICON/RT_GROUP_ICON stamping in every deployment
// mode, shipped default icon, IDE ApplicationIcon. Verified by
// parsing PE resources headlessly.

static byte[] MakeTestIco(int size, byte r, byte g, byte b)
{
    // One BMP/DIB entry: BITMAPINFOHEADER (height doubled) +
    // BGRA XOR mask (bottom-up) + zero AND mask.
    var xor = new byte[size * size * 4];
    for (var i = 0; i < size * size; i++)
    {
        xor[i * 4] = b; xor[i * 4 + 1] = g;
        xor[i * 4 + 2] = r; xor[i * 4 + 3] = 255;
    }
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
    ico[6] = (byte)(size == 256 ? 0 : size);
    ico[7] = (byte)(size == 256 ? 0 : size);
    BitConverter.GetBytes((ushort)1).CopyTo(ico, 10);
    BitConverter.GetBytes((ushort)32).CopyTo(ico, 12);
    BitConverter.GetBytes((uint)dib.Length).CopyTo(ico, 14);
    BitConverter.GetBytes(22u).CopyTo(ico, 18);
    dib.CopyTo(ico, 22);
    return ico;
}

Check("icon: .ico parse/validate, default icon sizes", () =>
{
    var parsed = IcoFile.Parse(DefaultIcon.Bytes, "default");
    Assert(parsed.SizeList ==
           "16x16, 24x24, 32x32, 48x48, 64x64, 128x128, 256x256",
        "default icon is multi-size incl. 256 PNG: " + parsed.SizeList);
    Assert(parsed.Entries.All(e => e.IsPng), "default entries are PNG");
    var custom = IcoFile.Parse(MakeTestIco(32, 255, 0, 0), "custom");
    Assert(custom.SizeList == "32x32" && !custom.Entries[0].IsPng,
        "BMP/DIB entry parses");
    AssertThrows<CompileException>(
        () => IcoFile.Parse(new byte[] { 1, 2, 3 }, "tiny"),
        "tiny file rejected");
    AssertThrows<CompileException>(
        () => IcoFile.Parse(
            System.Text.Encoding.ASCII.GetBytes("not an icon at all"),
            "text"),
        "non-icon rejected");
    var cursor = MakeTestIco(32, 0, 0, 0);
    BitConverter.GetBytes((ushort)2).CopyTo(cursor, 2);
    AssertThrows<CompileException>(
        () => IcoFile.Parse(cursor, "cursor"), "cursor rejected");
    var truncated = DefaultIcon.Bytes[..100];
    AssertThrows<CompileException>(
        () => IcoFile.Parse(truncated, "truncated"),
        "truncated icon rejected");
    try
    {
        IcoFile.Load("/nonexistent/nope.ico", "Project icon");
        throw new InvalidOperationException("missing icon accepted");
    }
    catch (CompileException ex)
    {
        Assert(ex.Message.Contains("Project icon not found"),
            "missing icon message is clear: " + ex.Message);
    }
});

Check("icon: stamped into framework apphost, version preserved", () =>
{
    var plain = VbCompiler.CreateAppHost("Project1.dll");
    Assert(PeVersionResource.TryReadIcon(plain) is null,
        "bare apphost has no icon (the generic-icon bug)");
    var stamped = VbCompiler.CreateAppHost(
        "Project1.dll", SampleVersion(), "Project1.exe",
        DefaultIcon.Bytes);
    var icon = PeVersionResource.TryReadIcon(stamped);
    Assert(icon is not null && icon.ImageCount == 7,
        "7 RT_ICON entries stamped");
    Assert(icon!.Sizes.Contains("16x16") &&
           icon.Sizes.Contains("256x256"),
        "group directory lists sizes: " + string.Join(",", icon.Sizes));
    Assert(icon.ResourceTypes.Contains(3) &&
           icon.ResourceTypes.Contains(14) &&
           icon.ResourceTypes.Contains(16),
        "icon + group + version resources coexist");
    AssertSampleVersion(PeVersionResource.TryRead(stamped),
        "Project1.exe");
    Assert(System.Text.Encoding.UTF8.GetString(stamped)
               .Contains("Project1.dll\0"),
        "embedded dll name intact");
    // Re-stamp with a different icon replaces, never duplicates,
    // and a bundle overlay after the sections does not move.
    var overlay = new byte[50_000];
    for (var i = 0; i < overlay.Length; i++)
        overlay[i] = (byte)(i % 241);
    var withOverlay = stamped.Concat(overlay).ToArray();
    var restamped = PeVersionResource.Stamp(withOverlay,
        SampleVersion(), "Project1.exe", "Project1",
        MakeTestIco(48, 0, 255, 0));
    var reIcon = PeVersionResource.TryReadIcon(restamped);
    Assert(reIcon is { ImageCount: 1 } &&
           reIcon.Sizes.SequenceEqual(new[] { "48x48" }),
        "re-stamp replaces the icon");
    Assert(restamped.AsSpan(stamped.Length, overlay.Length)
               .SequenceEqual(overlay),
        "bundle overlay bytes unmoved by icon stamp");
    AssertSampleVersion(PeVersionResource.TryRead(restamped),
        "Project1.exe");
});

Check("icon: VB7Icon .vbp key round-trip + session import", () =>
{
    var text = "Type=Exe\nForm=Form1.frm\n" +
               "VB7Icon=app.ico\nName=\"Project1\"\n" +
               "Startup=\"Form1\"\n";
    var project = VbpProject.Parse(text);
    Assert(project.Icon == "app.ico", "VB7Icon parsed");
    Assert(project.Serialize() == text,
        "unmodified .vbp with VB7Icon round-trips byte-identical");
    project.Icon = null;
    Assert(!project.Serialize().Contains("VB7Icon"),
        "clearing the icon drops the key");
    project.Icon = "other.ico";
    Assert(project.Serialize().Contains("VB7Icon=other.ico"),
        "setting the icon writes the key");
    Assert(!new VbpProject().Serialize().Contains("VB7Icon"),
        "default project writes no icon key (plain VB6)");

    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "IconApp");
        var sourceDir = NewTempDir();
        try
        {
            var source = Path.Combine(sourceDir, "mine.ico");
            File.WriteAllBytes(source, MakeTestIco(32, 255, 0, 0));
            var name = session.ImportProjectIcon(source);
            Assert(name == "mine.ico" &&
                   File.Exists(Path.Combine(dir, "mine.ico")) &&
                   session.Project.Icon == "mine.ico",
                "icon copied into project folder, relative name kept");
            // Same name, different content: conflict, then overwrite.
            File.WriteAllBytes(source, MakeTestIco(48, 0, 0, 255));
            AssertThrows<IOException>(
                () => session.ImportProjectIcon(source),
                "same-name different icon conflicts");
            session.ImportProjectIcon(source, overwrite: true);
            Assert(IcoFile.Parse(
                       File.ReadAllBytes(Path.Combine(dir, "mine.ico")),
                       "mine").SizeList == "48x48",
                "overwrite replaces the copied icon");
            // Invalid icon never enters the project.
            var bad = Path.Combine(sourceDir, "bad.ico");
            File.WriteAllText(bad, "hello");
            AssertThrows<CompileException>(
                () => session.ImportProjectIcon(bad),
                "invalid .ico rejected at import");
            Assert(!File.Exists(Path.Combine(dir, "bad.ico")),
                "invalid .ico not copied");
            session.SaveAll();
            Assert(File.ReadAllText(session.ProjectPath)
                       .Contains("VB7Icon=mine.ico"),
                "VB7Icon persisted in .vbp");
            var reopened = ProjectSession.Open(session.ProjectPath);
            Assert(reopened.Project.Icon == "mine.ico",
                "icon survives reopen");
        }
        finally { Directory.Delete(sourceDir, recursive: true); }
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("icon: vb7c Make stamps project/startup-form/default icon", () =>
{
    var vb7c = FindVb7c();
    // 1. Project icon wins.
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "IconMake");
        var source = Path.Combine(dir, "src.ico");
        File.WriteAllBytes(source, MakeTestIco(48, 255, 0, 0));
        session.ImportProjectIcon(source);
        session.SetVersionInfo(SampleVersion(), autoIncrement: false);
        session.SaveAll();
        var service = new BuildService();
        var (exitCode, output) = service.RunAsync(
                service.BuildCommand(session, vb7c))
            .GetAwaiter().GetResult();
        Assert(exitCode == 0, "Make with project icon: " +
               output.Replace("\n", " / "));
        var exe = File.ReadAllBytes(Path.Combine(
            session.DefaultOutputDirectory, "IconMake.exe"));
        var icon = PeVersionResource.TryReadIcon(exe);
        Assert(icon is { ImageCount: 1 } &&
               icon.Sizes.SequenceEqual(new[] { "48x48" }),
            "exe carries the project icon");
        AssertSampleVersion(PeVersionResource.TryRead(exe),
            "IconMake.exe");
        Assert(output.Contains("icon:"), "vb7c reports the icon");
    }
    finally { Directory.Delete(dir, recursive: true); }

    // 2. No project icon: startup form icon, else VB7 default.
    dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "FormIconMake");
        var form = session.Documents.First(
            d => d.Item.Kind == ProjectItemKind.Form);
        var source = Path.Combine(dir, "form.ico");
        File.WriteAllBytes(source, MakeTestIco(32, 0, 255, 0));
        form.Designer!.ImportFormIcon(
            form.Designer.Document.Root, source);
        session.SaveAll();
        var service = new BuildService();
        var (exitCode, output) = service.RunAsync(
                service.BuildCommand(session, vb7c))
            .GetAwaiter().GetResult();
        Assert(exitCode == 0, "Make with form icon: " +
               output.Replace("\n", " / "));
        var exe = File.ReadAllBytes(Path.Combine(
            session.DefaultOutputDirectory, "FormIconMake.exe"));
        var icon = PeVersionResource.TryReadIcon(exe);
        Assert(icon is { ImageCount: 1 } &&
               icon.Sizes.SequenceEqual(new[] { "32x32" }),
            "exe carries the startup form icon (IconForm behavior)");
        var dll = File.ReadAllBytes(Path.Combine(
            session.DefaultOutputDirectory, "FormIconMake.dll"));
        Assert(System.Text.Encoding.UTF8.GetString(dll)
                   .Contains("VB7.FormIcon.Form1.ico"),
            "form icon embedded as manifest resource in dll");
    }
    finally { Directory.Delete(dir, recursive: true); }

    // 3. No icon anywhere: shipped default, never generic.
    dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "DefaultIconMake");
        session.SaveAll();
        var service = new BuildService();
        var (exitCode, output) = service.RunAsync(
                service.BuildCommand(session, vb7c))
            .GetAwaiter().GetResult();
        Assert(exitCode == 0, "Make with default icon: " +
               output.Replace("\n", " / "));
        var exe = File.ReadAllBytes(Path.Combine(
            session.DefaultOutputDirectory, "DefaultIconMake.exe"));
        var icon = PeVersionResource.TryReadIcon(exe);
        Assert(icon is { ImageCount: 7 } &&
               icon.Sizes.Contains("256x256"),
            "exe carries the VB7 default icon");
    }
    finally { Directory.Delete(dir, recursive: true); }

    // 4. Missing project icon: clear failure, no silent wrong icon.
    dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "MissingIconMake");
        session.SetProjectIcon("gone.ico");
        session.SaveAll();
        var service = new BuildService();
        var (exitCode, output) = service.RunAsync(
                service.BuildCommand(session, vb7c))
            .GetAwaiter().GetResult();
        Assert(exitCode != 0 && output.Contains("gone.ico"),
            "missing project icon fails clearly: " +
            output.Replace("\n", " / "));
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("icon: single-file publish exe icon + version + manifest", () =>
{
    var vb7c = FindVb7c();
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "SingleIcon");
        var source = Path.Combine(dir, "app.ico");
        File.WriteAllBytes(source, MakeTestIco(64, 0, 0, 255));
        session.ImportProjectIcon(source);
        var form = session.Documents.First(
            d => d.Item.Kind == ProjectItemKind.Form);
        var formSource = Path.Combine(dir, "form.ico");
        File.WriteAllBytes(formSource, MakeTestIco(32, 255, 255, 0));
        form.Designer!.ImportFormIcon(
            form.Designer.Document.Root, formSource);
        session.SetVersionInfo(SampleVersion(), autoIncrement: false);
        session.SetDeployment(DeploymentMode.SingleFile);
        session.SaveAll();
        var service = new BuildService();
        var (exitCode, output) = service.RunAsync(
                service.BuildCommand(session, vb7c))
            .GetAwaiter().GetResult();
        Assert(exitCode == 0, "single-file Make with icons: " +
               output.Replace("\n", " / "));
        var exe = File.ReadAllBytes(Path.Combine(
            session.DefaultOutputDirectory, "SingleIcon.exe"));
        var icon = PeVersionResource.TryReadIcon(exe);
        Assert(icon is { ImageCount: 1 } &&
               icon.Sizes.SequenceEqual(new[] { "64x64" }),
            "single-file exe carries the project icon");
        Assert(icon!.ResourceTypes.Contains(24),
            "manifest preserved through icon stamp");
        Assert(exe.Length < 2_000_000,
            "icon stamp does not duplicate the publish .rsrc " +
            $"({exe.Length:N0} bytes)");
        AssertSampleVersion(PeVersionResource.TryRead(exe),
            "SingleIcon.exe");
        var exeText = System.Text.Encoding.UTF8.GetString(exe);
        Assert(exeText.Contains("VB7.ProjectIcon.ico") &&
               exeText.Contains("VB7.FormIcon.Form1.ico"),
            "icon manifest resources embedded in publish dll");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("icon: VB7.IDE publish exe carries the default icon", () =>
{
    // ApplicationIcon generated at build time from the base64
    // bytes in DefaultIcon.cs (src/DefaultIcon.targets, no
    // binary .ico in the repo): the published IDE exe
    // (framework-dependent, the release form) must show the VB7
    // icon in Explorer/taskbar.
    var ideProject = FindCompilerFile(
        "src/VB7.IDE/VB7.IDE.csproj");
    var dir = NewTempDir();
    try
    {
        var publishDir = Path.Combine(dir, "publish");
        var dotnet = FindDotnetForTest();
        var start = new System.Diagnostics.ProcessStartInfo(dotnet)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
        };
        foreach (var arg in new[]
                 {
                     "publish", ideProject, "-c", "Release",
                     "-r", "win-x64", "--self-contained", "false",
                     "-o", publishDir,
                 })
            start.ArgumentList.Add(arg);
        using var process = System.Diagnostics.Process.Start(start)!;
        var output = process.StandardOutput.ReadToEnd() +
                     process.StandardError.ReadToEnd();
        process.WaitForExit();
        Assert(process.ExitCode == 0,
            "IDE publish succeeds: " +
            string.Join(" / ", output.Split('\n').TakeLast(5)));
        var exe = File.ReadAllBytes(
            Path.Combine(publishDir, "VB7.IDE.exe"));
        var icon = PeVersionResource.TryReadIcon(exe);
        Assert(icon is { ImageCount: 7 } &&
               icon.Sizes.Contains("256x256"),
            "VB7.IDE.exe carries the VB7 default icon");
    }
    finally { Directory.Delete(dir, recursive: true); }
});


// ---- status bar: encoding / line endings / caret (2026-12-13) ------

Check("encoding detection: UTF-8 BOM / UTF-8 / CP949 / UTF-16", () =>
{
    var korean = "한글 버튼";
    var bom = SourceText.Decode(new byte[] { 0xEF, 0xBB, 0xBF }
        .Concat(System.Text.Encoding.UTF8.GetBytes(korean)).ToArray());
    Assert(bom.Format.Encoding == SourceEncodingKind.Utf8Bom &&
           bom.Text == korean &&
           bom.Format.EncodingLabel == "UTF-8 BOM", "UTF-8 BOM");
    var utf8 = SourceText.Decode(
        System.Text.Encoding.UTF8.GetBytes(korean));
    Assert(utf8.Format.Encoding == SourceEncodingKind.Utf8 &&
           utf8.Text == korean, "plain UTF-8");
    // Known CP949 bytes: 한글 = C7 D1 B1 DB.
    var cp949 = SourceText.Decode(new byte[]
        { 0xC7, 0xD1, 0xB1, 0xDB, 0x20, 0xC6, 0xFB });
    Assert(cp949.Format.Encoding == SourceEncodingKind.Cp949 &&
           cp949.Text == "한글 폼" &&
           cp949.Format.EncodingLabel == "ANSI (CP949)", "CP949");
    var ascii = SourceText.Decode(
        System.Text.Encoding.ASCII.GetBytes("Option Explicit\n"));
    Assert(ascii.Format.Encoding == SourceEncodingKind.Utf8,
        "ASCII reads as UTF-8 (byte-identical either way)");
    var utf16 = SourceText.Decode(new byte[] { 0xFF, 0xFE }
        .Concat(System.Text.Encoding.Unicode.GetBytes(korean))
        .ToArray());
    Assert(utf16.Format.Encoding == SourceEncodingKind.Utf16Le &&
           utf16.Text == korean, "UTF-16 LE");
});

Check("CP949 round-trip byte-stable; unmappable reported", () =>
{
    var text = "버튼을 클릭하세요\n누룽지탕\n";
    var format = new SourceFormat(
        SourceEncodingKind.Cp949, LineEndingKind.Crlf);
    var bytes = SourceText.Encode(text, format);
    // 버튼을 = B9 F6 C6 B0 C0 BB, CRLF after the line.
    Assert(bytes.Take(6).SequenceEqual(
               new byte[] { 0xB9, 0xF6, 0xC6, 0xB0, 0xC0, 0xBB }),
        "known CP949 byte sequence");
    Assert(bytes.Contains((byte)'\r'), "CRLF applied");
    var back = SourceText.Decode(bytes);
    Assert(back.Text == text && back.Format == format,
        "decode(encode) identity incl. format");
    Assert(SourceText.Encode(back.Text, back.Format)
               .SequenceEqual(bytes),
        "re-encode byte-identical");
    Assert(SourceText.UnmappableInCp949("한글 abc").Count == 0,
        "Korean + ASCII mappable");
    Assert(SourceText.UnmappableInCp949("가격 ₩100").Contains('₩'),
        "won sign reported unmappable (no silent loss)");
});

Check("line endings: detect dominant, preserve, convert", () =>
{
    Assert(SourceText.DetectLineEnding("a\r\nb\r\n") ==
           LineEndingKind.Crlf, "CRLF");
    Assert(SourceText.DetectLineEnding("a\nb\n") ==
           LineEndingKind.Lf, "LF");
    Assert(SourceText.DetectLineEnding("a\r\nb\nc\r\n") ==
           LineEndingKind.Crlf, "mixed -> dominant CRLF");
    Assert(SourceText.DetectLineEnding("no breaks") ==
           LineEndingKind.Crlf, "no breaks -> CRLF default");
    var decoded = SourceText.Decode(
        System.Text.Encoding.UTF8.GetBytes("a\r\nb\r\n"));
    Assert(decoded.Text == "a\nb\n" &&
           decoded.Format.LineEnding == LineEndingKind.Crlf &&
           decoded.Format.LineEndingLabel == "CRLF",
        "normalized in memory, CRLF remembered");
    var lfBytes = SourceText.Encode("a\nb\n", new SourceFormat(
        SourceEncodingKind.Utf8, LineEndingKind.Lf));
    Assert(!lfBytes.Contains((byte)'\r'), "LF encode has no CR");
});

Check("project save preserves CP949/CRLF; conversion is explicit", () =>
{
    var dir = NewTempDir();
    try
    {
        var cp949Crlf = new SourceFormat(
            SourceEncodingKind.Cp949, LineEndingKind.Crlf);
        SourceText.WriteFile(Path.Combine(dir, "Legacy.vbp"),
            "Name=Legacy\nType=EXE\nForm=Form1.frm\n" +
            "Module=Mod1; Mod1.bas\nStartup=Form1\n", cp949Crlf);
        SourceText.WriteFile(Path.Combine(dir, "Form1.frm"),
            "VERSION 5.00\nBegin VB.Form Form1\n" +
            "   Caption         =   \"폼 제목\"\nEnd\n" +
            "Attribute VB_Name = \"Form1\"\nOption Explicit\n",
            cp949Crlf);
        SourceText.WriteFile(Path.Combine(dir, "Mod1.bas"),
            "Attribute VB_Name = \"Mod1\"\nOption Explicit\n\n" +
            "Public Sub 인사()\n    MsgBox \"안녕하세요\"\nEnd Sub\n",
            cp949Crlf);

        var session = ProjectSession.Open(
            Path.Combine(dir, "Legacy.vbp"));
        var form = session.Documents.First(d => d.Name == "Form1");
        var module = session.Documents.First(d => d.Name == "Mod1");
        Assert(form.Format == cp949Crlf &&
               module.Format == cp949Crlf,
            "formats detected on open");
        Assert(module.GetCodeText().Contains("안녕하세요") &&
               !module.GetCodeText().Contains('\r'),
            "Korean decoded, endings normalized in memory");
        Assert(!session.IsDirty, "clean after open");

        module.SetCodeText(module.GetCodeText() +
                           "' 주석 추가\n");
        session.SaveAll();
        var moduleBytes = File.ReadAllBytes(
            Path.Combine(dir, "Mod1.bas"));
        Assert(moduleBytes.Contains((byte)'\r') &&
               SourceText.Decode(moduleBytes).Format == cp949Crlf,
            "save preserved CP949 + CRLF (no silent conversion)");
        var reopened = ProjectSession.Open(
            Path.Combine(dir, "Legacy.vbp"));
        Assert(reopened.Documents.First(d => d.Name == "Mod1")
                   .GetCodeText().Contains("주석 추가"),
            "edited Korean survives reopen");

        // Explicit conversion: dirty until saved, then BOM + LF.
        var doc = reopened.Documents.First(d => d.Name == "Mod1");
        doc.SetFormat(new SourceFormat(
            SourceEncodingKind.Utf8Bom, LineEndingKind.Lf));
        Assert(doc.IsDirty, "conversion marks dirty");
        doc.Save();
        var converted = File.ReadAllBytes(
            Path.Combine(dir, "Mod1.bas"));
        Assert(converted.Take(3).SequenceEqual(
                   new byte[] { 0xEF, 0xBB, 0xBF }) &&
               !converted.Contains((byte)'\r') &&
               !doc.IsDirty,
            "converted file is UTF-8 BOM + LF, clean after save");

        // New projects: UTF-8 + CRLF default.
        var fresh = ProjectSession.CreateNew(
            Path.Combine(dir, "Fresh"), "Fresh");
        Assert(fresh.Documents.All(d =>
                   d.Format == SourceFormat.Default),
            "new documents default UTF-8/CRLF");
        Assert(File.ReadAllBytes(Path.Combine(
                   dir, "Fresh", "Form1.frm")).Contains((byte)'\r'),
            "new .frm written CRLF");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("caret math incl. tabs; status segments", () =>
{
    Assert(EditorStatus.CaretPosition("abc", 0) == (1, 1), "start");
    Assert(EditorStatus.CaretPosition("abc", 3) == (1, 4), "end");
    Assert(EditorStatus.CaretPosition("ab\ncd", 4) == (2, 2),
        "second line");
    Assert(EditorStatus.CaretPosition("ab\r\ncd", 5) == (2, 2),
        "CRLF text");
    Assert(EditorStatus.CaretPosition("ab\r\ncd", 3) == (1, 3),
        "caret inside CRLF stays at line end");
    // Tab stops of 4: "\tx" -> x at visual column 5, caret after
    // it at 6; "ab\t" -> tab advances col 3 -> 5.
    Assert(EditorStatus.CaretPosition("\tx", 2) == (1, 6),
        "tab to next stop");
    Assert(EditorStatus.CaretPosition("ab\tc", 4) == (1, 6),
        "tab mid-line");
    Assert(EditorStatus.CaretPosition("abcd\tc", 6) == (1, 10),
        "tab on a stop advances a full width");
    Assert(EditorStatus.SelectedCharCount("ab\r\ncd") == 5,
        "selection counts CRLF once");
    Assert(EditorStatus.CaretSegment(12, 5, 0) == "Ln 12, Col 5",
        "caret segment");
    Assert(EditorStatus.CaretSegment(12, 5, 10) ==
           "Ln 12, Col 5 (10 selected)", "selection segment");
    var format = new SourceFormat(
        SourceEncodingKind.Cp949, LineEndingKind.Crlf);
    Assert(EditorStatus.Segments(false, 3, 7, 0, false, format)
               .SequenceEqual(new[]
                   { "Ln 3, Col 7", "Insert", "CRLF",
                     "ANSI (CP949)", "VB6" }),
        "code-tab segments");
    Assert(EditorStatus.Segments(true, 3, 7, 0, true, format)
               .SequenceEqual(new[] { "CRLF", "ANSI (CP949)" }),
        "design tab keeps file segments only");
    Assert(EditorStatus.InsertSegment(true) == "Overwrite",
        "overwrite label");
});


Check("registered COM catalog: controls, bitness merge, filter", () =>
{
    var controlCategory =
        RegisteredComCatalogBuilder.ControlCategoryGuid;
    var snapshot = new RegisteredComSnapshot(
        new RawClsidEntry[]
        {
            // 32-bit OCX control with type library (MSCOMCTL-like).
            new("{7988AC26-EC85-101C-9E65-00AA0044170B}",
                "Microsoft Windows Common Controls 6.0",
                "MSComctlLib.TreeView",
                @"C:\Windows\SysWOW64\MSCOMCTL.OCX",
                "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}",
                null, false, new[] { controlCategory }, true),
            // Same CLSID also in the 64-bit view: one merged row.
            new("{7988AC26-EC85-101C-9E65-00AA0044170B}",
                "Microsoft Windows Common Controls 6.0",
                "MSComctlLib.TreeView",
                @"C:\Windows\System32\MSCOMCTL.OCX",
                "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}",
                null, false, new[] { controlCategory }, false),
            // Control subkey, no category, env-var path.
            new("{11111111-1111-1111-1111-111111111111}",
                "Acme Gauge Control", "Acme.Gauge",
                @"%SystemRoot%\SysWOW64\ACME.OCX",
                null, "1.0", true, Array.Empty<string>(), true),
            // Plain coclass: not listed.
            new("{22222222-2222-2222-2222-222222222222}",
                "Some COM Class", "Some.Class",
                @"C:\Windows\System32\some.dll",
                null, null, false, Array.Empty<string>(), false),
            // .NET COM-visible control: skipped (use .NET tab).
            new("{33333333-3333-3333-3333-333333333333}",
                "DotNet Control", "DotNet.Control",
                @"C:\Windows\Microsoft.NET\Framework\mscoree.dll",
                null, null, true, Array.Empty<string>(), true),
            // Control with no server file: skipped.
            new("{44444444-4444-4444-4444-444444444444}",
                "Broken Control", "Broken.Control",
                null, null, null, true, Array.Empty<string>(), true),
        },
        new RawTypeLibEntry[]
        {
            new("{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}", "2.0",
                "Microsoft Windows Common Controls 6.0",
                @"C:\Windows\SysWOW64\MSCOMCTL.OCX", null, true),
            // Standalone type library (References-dialog material).
            new("{00020430-0000-0000-C000-000000000046}", "2.0",
                "OLE Automation", null,
                @"C:\Windows\System32\stdole2.tlb", false),
            new("{00020430-0000-0000-C000-000000000046}", "1.0",
                "OLE Automation (old)", null,
                @"C:\Windows\System32\stdole.tlb", false),
        });
    var catalog = RegisteredComCatalogBuilder.Build(snapshot,
        v => v.Replace("%SystemRoot%", @"C:\Windows"));
    Assert(catalog.Components.Count == 3,
        "3 listable (2 controls + 1 library), got " +
        catalog.Components.Count + ": " +
        string.Join(" | ", catalog.Components.Select(
            c => c.Name + "/" + c.FilePath)));
    Assert(catalog.SkippedCount == 2,
        "mscoree + broken skipped");
    var mscomctl = catalog.Components.First(
        c => c.Name.Contains("Common Controls"));
    Assert(mscomctl.IsControl && mscomctl.Is32Bit &&
           mscomctl.Is64Bit &&
           mscomctl.BitnessLabel == "32/64-bit",
        "both views merged into one row");
    Assert(mscomctl.Version == "2.0" &&
           mscomctl.TypeLibGuid ==
               "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}",
        "version/GUID from type library");
    var acme = catalog.Components.First(c => c.Name.Contains("Acme"));
    Assert(acme.FilePath == @"C:\Windows\SysWOW64\ACME.OCX" &&
           acme.BitnessLabel == "32-bit",
        "env var expanded, 32-bit noted");
    var ole = catalog.Components.First(
        c => c.Name.Contains("OLE Automation"));
    Assert(!ole.IsControl && ole.Version == "2.0" &&
           ole.FilePath.EndsWith("stdole2.tlb"),
        "standalone library, highest version wins");
    Assert(catalog.Filter(null, controlsOnly: true).Count == 2,
        "controls-only filter");
    Assert(catalog.Filter("treeview", false).Count == 1,
        "search by ProgID");
    Assert(catalog.Filter("acme gauge", false).Count == 1,
        "multi-term search");
    Assert(catalog.Filter("nonexistent", false).Count == 0,
        "no match");
    Assert(catalog.Components[0].Name.StartsWith("Acme"),
        "sorted by name");
});

Check("registered COM add: Object=/Reference= lines, dedup", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "RegTest");
        var control = new RegisteredComComponent(
            "Microsoft Windows Common Controls 6.0",
            "{7988AC26-EC85-101C-9E65-00AA0044170B}",
            "MSComctlLib.TreeView",
            "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}", "2.0",
            @"C:\Windows\SysWOW64\MSCOMCTL.OCX",
            IsControl: true, Is32Bit: true, Is64Bit: false);
        Assert(!session.IsRegisteredComAdded(control),
            "not added yet");
        var reference = session.AddRegisteredCom(control);
        Assert(reference.Kind == ReferenceKind.OcxControl &&
               reference.ToVbpLine() ==
                   "Object={831FDD16-0C5C-11D2-A9FC-0000F8754DA1}" +
                   @"#2.0#0; C:\Windows\SysWOW64\MSCOMCTL.OCX",
            "VB6 Object= line with full path");
        Assert(session.IsRegisteredComAdded(control),
            "pre-check sees it");
        session.AddRegisteredCom(control);
        Assert(session.Project.References.Count(
                   r => r.Kind == ReferenceKind.OcxControl) == 1,
            "duplicate add ignored");
        Assert(session.CustomPaletteItems().Any(
                   i => i.DisplayName.Contains("MSCOMCTL")),
            "toolbox Custom entry without browsing");

        var library = new RegisteredComComponent(
            "OLE Automation", null, null,
            "{00020430-0000-0000-C000-000000000046}", "2.0",
            @"C:\Windows\System32\stdole2.tlb",
            IsControl: false, Is32Bit: false, Is64Bit: true);
        var libRef = session.AddRegisteredCom(library);
        Assert(libRef.Kind == ReferenceKind.ComTypeLibrary &&
               libRef.ToVbpLine().StartsWith(
                   @"Reference=*\G{00020430-"),
            "VB6 Reference= line");
        session.SaveAll();
        var reopened = ProjectSession.Open(
            Path.Combine(dir, "RegTest.vbp"));
        Assert(reopened.Project.References.Count == 2 &&
               reopened.IsRegisteredComAdded(control),
            "round-trips through .vbp");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

static string FindCompilerFile(string relative)
{
    var dir = new DirectoryInfo(AppContext.BaseDirectory);
    while (dir is not null)
    {
        foreach (var candidate in new[]
                 {
                     Path.Combine(dir.FullName, "compiler", relative),
                     Path.Combine(dir.FullName, relative),
                 })
            if (File.Exists(candidate)) return candidate;
        dir = dir.Parent;
    }
    throw new FileNotFoundException(
        relative + " not found above " + AppContext.BaseDirectory);
}

static string FindDotnetForTest()
{
    var home = Environment.GetFolderPath(
        Environment.SpecialFolder.UserProfile);
    var candidate = Path.Combine(home, ".dotnet", "dotnet");
    if (File.Exists(candidate)) return candidate;
    return "dotnet";
}


// ---- Add Reference dialog stabilization (2026-12-13) -------------------
// Staged dialog state: open -> check -> switch tabs / filter ->
// reopen -> verify; OK applies atomically, Cancel discards; added
// controls land in the toolbox Custom group and persist.

Check("reference dialog: .NET+OCX staged, cancel discards, OK applies, reopen shows setup", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "DlgTest");
        File.Copy(acmeDll, Path.Combine(dir, "AcmeControls.dll"));

        // Open, browse .NET (controls pre-checked), browse OCX,
        // switch tabs: staged state is the source of truth.
        var state = new ReferenceDialogState(session);
        state.StageDotNetAssembly(Path.Combine(dir, "AcmeControls.dll"));
        Assert(state.IsDotNetControlChecked("Acme.Controls.Gauge"),
            "new assembly pre-checks its controls");
        state.SelectedTabIndex = 1; // COM / OCX tab
        state.SetBrowsedOcx(Path.Combine(dir, "MSFLXGRD.OCX"));
        state.OcxName = "MSFlexGrid";
        Assert(state.StageBrowsedOcx(), "OCX staged");
        state.SelectedTabIndex = 2; // Current
        Assert(state.References.Count == 2 &&
               state.IsDotNetControlChecked("Acme.Controls.Gauge"),
            "checks survive tab switches");
        Assert(session.Project.References.Count == 0 &&
               session.CustomPaletteItems().Count == 0,
            "project untouched before OK (Cancel discards)");

        // OK: apply; toolbox Custom group gains both entries.
        state.Apply();
        var palette = session.CustomPaletteItems();
        Assert(palette.Any(i => i.IsCustom &&
                   i.DisplayName == "Gauge") &&
               palette.Any(i => i.IsOcx &&
                   i.DisplayName == "MSFlexGrid"),
            "applied controls in toolbox Custom group");

        // Persist + restart: palette rebuilt from .vbp alone.
        session.SaveAll();
        var reopened = ProjectSession.Open(
            Path.Combine(dir, "DlgTest.vbp"));
        Assert(reopened.CustomPaletteItems().Count == 2,
            "toolbox entries persist across restart");

        // Reopen dialog: fields pre-filled, checks reflect reality.
        var again = new ReferenceDialogState(reopened);
        Assert(again.NetCatalog is not null &&
               again.IsDotNetControlChecked("Acme.Controls.Gauge"),
            "reopen shows configured .NET assembly + checked control");
        Assert(again.OcxName == "MSFlexGrid" &&
               again.OcxPath is not null &&
               again.OcxPath.Contains("MSFLXGRD"),
            "reopen shows configured OCX, not blank fields");
        Assert(!again.IsDirty, "fresh dialog state is clean");

        // Uncheck + remove staged, then Cancel (drop the model):
        again.SetDotNetControlChecked("Acme.Controls.Gauge", false);
        var ocxIndex = again.References
            .Select((r, i) => (r, i))
            .First(x => x.r.Kind == ReferenceKind.OcxControl).i;
        Assert(again.RemoveReferenceAt(ocxIndex), "OCX removal staged");
        Assert(again.IsDirty &&
               reopened.CustomPaletteItems().Count == 2,
            "staged removal does not touch project before OK");

        // Same edits applied: toolbox entries disappear.
        again.Apply();
        Assert(reopened.CustomPaletteItems().Count == 0,
            "applied uncheck/removal empties Custom group");
        Assert(reopened.Project.References.Count == 1,
            ".NET reference itself remains (only control unchecked)");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("reference dialog: registered COM check/filter/reopen/remove loop", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "RegDlg");
        var control = new RegisteredComComponent(
            "Microsoft Windows Common Controls 6.0",
            "{7988AC26-EC85-101C-9E65-00AA0044170B}",
            "MSComctlLib.TreeView",
            "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}", "2.0",
            @"C:\Windows\SysWOW64\MSCOMCTL.OCX",
            IsControl: true, Is32Bit: true, Is64Bit: false);
        var library = new RegisteredComComponent(
            "OLE Automation", null, null,
            "{00020430-0000-0000-C000-000000000046}", "2.0",
            @"C:\Windows\System32\stdole2.tlb",
            IsControl: false, Is32Bit: false, Is64Bit: true);

        var state = new ReferenceDialogState(session);
        Assert(!state.IsRegisteredComChecked(control),
            "not checked initially");
        state.SetRegisteredComChecked(control, true);
        state.SetRegisteredComChecked(library, true);
        // Search/filter rebuilds and tab switches keep the checks.
        state.ComSearch = "common";
        state.ComControlsOnly = true;
        state.SelectedTabIndex = 0;
        state.SelectedTabIndex = 1;
        Assert(state.IsRegisteredComChecked(control) &&
               state.IsRegisteredComChecked(library),
            "checks survive filter + tab switches");
        Assert(session.Project.References.Count == 0,
            "nothing applied before OK");
        state.Apply();
        Assert(session.CustomPaletteItems().Any(
                   i => i.IsOcx && i.DisplayName.Contains("MSCOMCTL")),
            "registered OCX in toolbox Custom group after OK");
        Assert(session.Project.References.Count == 2,
            "control + library references applied");

        session.SaveAll();
        var reopened = ProjectSession.Open(
            Path.Combine(dir, "RegDlg.vbp"));
        var again = new ReferenceDialogState(reopened);
        Assert(again.IsRegisteredComChecked(control) &&
               again.IsRegisteredComChecked(library),
            "reopen pre-checks configured OCX/library");
        Assert(again.OcxPath is not null &&
               again.OcxPath.Contains("MSCOMCTL"),
            "reopen OCX fields show configured control");

        // Uncheck the OCX and apply: reference + toolbox entry go.
        again.SetRegisteredComChecked(control, false);
        Assert(!again.IsRegisteredComChecked(control),
            "uncheck sticks in staged state (no reset)");
        again.Apply();
        Assert(reopened.Project.References.Count == 1 &&
               reopened.CustomPaletteItems().Count == 0,
            "applied uncheck removes reference and toolbox entry");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("reference dialog: apply validates before mutating (atomic)", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "AtomicTest");
        var dllCopy = Path.Combine(dir, "AcmeControls.dll");
        File.Copy(acmeDll, dllCopy);
        var state = new ReferenceDialogState(session);
        state.StageDotNetAssembly(dllCopy);
        state.SetBrowsedOcx(Path.Combine(dir, "MSFLXGRD.OCX"));
        state.StageBrowsedOcx();
        File.Delete(dllCopy); // assembly vanishes before OK
        AssertThrows<InvalidDataException>(() => state.Apply(),
            "apply rejects vanished assembly");
        Assert(session.Project.References.Count == 0 &&
               session.Project.ToolboxControls.Count == 0,
            "failed apply leaves project completely untouched");
    }
    finally { Directory.Delete(dir, recursive: true); }
});



// ---- Registered COM/OCX list stability (2026-12-13) --------------------
// Items appeared/disappeared in the Add Reference COM/OCX list:
// name-only unstable sort over duplicate display names, catalog
// merge order following unspecified registry enumeration, list
// rebuilt (clear + re-add, no BeginUpdate) on every tab switch
// and search keystroke, and an unguarded async completion that
// could land after close / before the handle existed. The model
// fixes are tested here; the dialog render skip/debounce is
// WinForms-only and verified by build + Windows check.

static RegisteredComSnapshot ComStabilitySnapshot(bool reversed)
{
    var clsids = new RawClsidEntry[]
    {
        // Duplicate display names, deliberately not in CLSID order.
        new("{BBBBBBBB-BBBB-BBBB-BBBB-BBBBBBBBBBBB}",
            "Acme Gauge", "Acme.Gauge2", @"C:\B\gauge2.ocx",
            null, "1.0", true, Array.Empty<string>(), true),
        new("{AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}",
            "Acme Gauge", "Acme.Gauge1", @"C:\A\gauge1.ocx",
            "{11111111-1111-1111-1111-111111111111}",
            null, true, Array.Empty<string>(), true),
        // Same CLSID, 64-bit view: merges, 32-bit row wins path.
        new("{AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}",
            "Acme Gauge", "Acme.Gauge1", @"C:\A64\gauge1.ocx",
            "{11111111-1111-1111-1111-111111111111}",
            null, true, Array.Empty<string>(), false),
        new("{CCCCCCCC-CCCC-CCCC-CCCC-CCCCCCCCCCCC}",
            "acme gauge", "Acme.Gauge3", @"C:\C\gauge3.ocx",
            null, null, true, Array.Empty<string>(), true),
        new("{DDDDDDDD-DDDD-DDDD-DDDD-DDDDDDDDDDDD}",
            "Zeta Control", "Zeta.Control", @"C:\Z\Zeta.ocx",
            null, "3.0", true, Array.Empty<string>(), false),
    };
    var typeLibs = new RawTypeLibEntry[]
    {
        new("{11111111-1111-1111-1111-111111111111}", "1.0",
            "Acme Gauge Type Library", @"C:\A\gauge1.ocx",
            null, true),
        // Standalone library, same GUID+version in both views
        // with different name/path: 32-bit row must win either
        // way round (equal-version overwrite flipped it before).
        new("{22222222-2222-2222-2222-222222222222}", "2.0",
            "Shared Library (64-bit)", null,
            @"C:\Lib64\shared.tlb", false),
        new("{22222222-2222-2222-2222-222222222222}", "2.0",
            "Shared Library", @"C:\Lib32\shared.tlb",
            null, true),
        // Another standalone library with the same display name.
        new("{33333333-3333-3333-3333-333333333333}", "1.0",
            "Shared Library", @"C:\Lib\shared1.tlb", null, true),
    };
    if (reversed)
    {
        Array.Reverse(clsids);
        Array.Reverse(typeLibs);
    }
    return new RegisteredComSnapshot(clsids, typeLibs);
}

Check("registered COM stability: deterministic total order, input-order independent", () =>
{
    var catalog = RegisteredComCatalogBuilder.Build(
        ComStabilitySnapshot(reversed: false));
    var reversedCatalog = RegisteredComCatalogBuilder.Build(
        ComStabilitySnapshot(reversed: true));
    Assert(catalog.Components.Count == 6,
        "4 controls (one CLSID merged) + 2 libraries, got " +
        catalog.Components.Count);
    // Exact expected order: name, then CLSID/GUID, then path.
    var expectedPaths = new[]
    {
        @"C:\A\gauge1.ocx",   // Acme Gauge {AAAA...}, 32-bit row
        @"C:\B\gauge2.ocx",   // Acme Gauge {BBBB...}
        @"C:\C\gauge3.ocx",   // acme gauge {CCCC...}
        @"C:\Lib32\shared.tlb", // Shared Library {2222...}
        @"C:\Lib\shared1.tlb",  // Shared Library {3333...}
        @"C:\Z\Zeta.ocx",       // Zeta Control
    };
    Assert(catalog.Components.Select(c => c.FilePath)
               .SequenceEqual(expectedPaths),
        "duplicate names ordered by CLSID/GUID then path: " +
        string.Join(" | ", catalog.Components.Select(
            c => c.Name + "/" + c.FilePath)));
    Assert(reversedCatalog.Components.Select(c => c.StableKey)
               .SequenceEqual(catalog.Components.Select(
                   c => c.StableKey)) &&
           reversedCatalog.Components.Select(c => c.DisplayText)
               .SequenceEqual(catalog.Components.Select(
                   c => c.DisplayText)),
        "reversed registry enumeration gives identical catalog");
    var merged = catalog.Components[0];
    Assert(merged.Is32Bit && merged.Is64Bit &&
           merged.Version == "1.0",
        "both views merged, version from type library");
    Assert(catalog.Components[3].Name == "Shared Library" &&
           catalog.Components[3].Is32Bit &&
           catalog.Components[3].Is64Bit,
        "equal-version type library: 32-bit name/path wins, " +
        "both bitnesses kept");
    // Filter stability: same input -> same rows, same order,
    // catalog order preserved.
    var first = catalog.Filter("acme gauge", controlsOnly: true);
    var second = catalog.Filter("acme gauge", controlsOnly: true);
    Assert(first.Count == 3 &&
           first.Select(c => c.StableKey).SequenceEqual(
               second.Select(c => c.StableKey)) &&
           first.Select(c => c.FilePath).SequenceEqual(
               expectedPaths.Take(3)),
        "filter is stable and keeps catalog order");
    Assert(catalog.Filter("", controlsOnly: false)
               .Select(c => c.StableKey).SequenceEqual(
                   catalog.Components.Select(c => c.StableKey)),
        "unfiltered view is the catalog order");
    Assert(catalog.Filter("shared", controlsOnly: true).Count == 0 &&
           catalog.Filter("shared", controlsOnly: false).Count == 2,
        "controls-only filter unchanged");
});

Check("registered COM stability: load once, checked survives tab/search refreshes", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "ComStable");
        var state = new ReferenceDialogState(session);
        var source = new FixtureComSource(
            () => ComStabilitySnapshot(reversed: false));
        var loader = new RegisteredComLoader();
        Assert(loader.LoadAsync(source).GetAwaiter().GetResult(),
            "first load publishes");
        Assert(source.ReadCount == 1 && loader.Catalog is not null,
            "catalog loaded from fixture source");
        Assert(!loader.LoadAsync(source).GetAwaiter().GetResult() &&
               source.ReadCount == 1,
            "load once per dialog: no re-enumeration");

        var shown = loader.Shown("", controlsOnly: true);
        Assert(shown.Count == 4, "controls-only rows");
        Assert(ReferenceEquals(shown,
                   loader.Shown("  ", controlsOnly: true)),
            "equivalent refresh returns same rows instance " +
            "(dialog skips re-render: no flicker/scroll reset)");

        // Check two controls, then simulate tab switches and
        // search/filter refreshes at model level.
        state.SetRegisteredComChecked(shown[0], true);
        state.SetRegisteredComChecked(shown[3], true);
        var checkedKeys = new HashSet<string>
            { shown[0].StableKey, shown[3].StableKey };
        foreach (var (tab, search, controlsOnly) in new[]
                 {
                     (0, "", true), (1, "acme", true),
                     (2, "", true), (1, "zeta", true),
                     (1, "", false), (1, "shared", false),
                     (0, "", true), (1, "", true),
                 })
        {
            state.SelectedTabIndex = tab;
            state.ComSearch = search;
            state.ComControlsOnly = controlsOnly;
            var rows = loader.Shown(
                state.ComSearch, state.ComControlsOnly);
            // Checked state always comes from the dialog state,
            // never from the rendered rows.
            foreach (var row in rows)
                Assert(state.IsRegisteredComChecked(row) ==
                       checkedKeys.Contains(row.StableKey),
                    $"checked preserved on tab {tab} " +
                    $"search '{search}' controlsOnly={controlsOnly}");
            Assert(loader.Catalog!.Components
                       .Where(state.IsRegisteredComChecked)
                       .Select(c => c.StableKey)
                       .ToHashSet().SetEquals(checkedKeys),
                "staged checks unchanged by refreshes");
        }
        Assert(ReferenceEquals(shown,
                   loader.Shown("", controlsOnly: true)),
            "returning to the same view gives the same rows");

        // Uncheck sticks across refreshes too (no re-check reset).
        state.SetRegisteredComChecked(shown[0], false);
        Assert(!state.IsRegisteredComChecked(
                   loader.Shown("", true)[0]),
            "uncheck survives refresh");
        Assert(session.Project.References.Count == 0,
            "nothing applied before OK");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("registered COM stability: async completion ordering (stale/closed/error)", () =>
{
    RegisteredComSnapshot OneControl(string name) =>
        new(new RawClsidEntry[]
            {
                new("{EEEEEEEE-EEEE-EEEE-EEEE-EEEEEEEEEEEE}",
                    name, "X.Control", @"C:\X\x.ocx",
                    null, "1.0", true, Array.Empty<string>(), true),
            },
            Array.Empty<RawTypeLibEntry>());

    // Slow load superseded by a newer one: slow finishing last
    // must not overwrite the newer catalog.
    var slowGate = new ManualResetEventSlim(false);
    var slow = new FixtureComSource(
        () => OneControl("Slow Control"), gate: slowGate);
    var fast = new FixtureComSource(() => OneControl("Fast Control"));
    var loader = new RegisteredComLoader();
    var slowTask = loader.LoadAsync(slow);
    Assert(!loader.LoadAsync(fast).GetAwaiter().GetResult(),
        "second load while loading is a no-op (load once)");
    var fastTask = loader.LoadAsync(fast, forceRestart: true);
    Assert(fastTask.GetAwaiter().GetResult() &&
           loader.Catalog!.Components[0].Name == "Fast Control",
        "newer load publishes");
    slowGate.Set();
    Assert(!slowTask.GetAwaiter().GetResult() &&
           loader.Catalog!.Components[0].Name == "Fast Control" &&
           loader.Error is null,
        "stale slow completion dropped, catalog untouched");

    // Completion after close: dropped, no catalog, no error,
    // and no new load starts on a closed loader.
    var closeGate = new ManualResetEventSlim(false);
    var closedLoader = new RegisteredComLoader();
    var closedTask = closedLoader.LoadAsync(new FixtureComSource(
        () => OneControl("Late Control"), gate: closeGate));
    closedLoader.Close();
    closeGate.Set();
    Assert(!closedTask.GetAwaiter().GetResult() &&
           closedLoader.Catalog is null &&
           closedLoader.Error is null &&
           !closedLoader.LoadAsync(fast).GetAwaiter().GetResult(),
        "completion after close dropped");

    // Stale error after a newer success: dropped.
    var failGate = new ManualResetEventSlim(false);
    var slowFail = new FixtureComSource(
        () => throw new IOException("registry gone"),
        gate: failGate);
    var errorLoader = new RegisteredComLoader();
    var failTask = errorLoader.LoadAsync(slowFail);
    Assert(errorLoader.LoadAsync(fast, forceRestart: true)
               .GetAwaiter().GetResult(),
        "newer load publishes over pending failure");
    failGate.Set();
    Assert(!failTask.GetAwaiter().GetResult() &&
           errorLoader.Error is null &&
           errorLoader.Catalog is not null,
        "stale error dropped");

    // Current-generation failure publishes, then retry works;
    // unavailable source reports its reason.
    var retryLoader = new RegisteredComLoader();
    Assert(retryLoader.LoadAsync(new FixtureComSource(
                   () => throw new IOException("boom")))
               .GetAwaiter().GetResult() &&
           retryLoader.Error is { } error &&
           error.Contains("boom") &&
           retryLoader.Catalog is null,
        "failure publishes as error, no catalog");
    Assert(retryLoader.LoadAsync(fast).GetAwaiter().GetResult() &&
           retryLoader.Catalog is not null &&
           retryLoader.Error is null,
        "retry after failure loads");
    var unavailableLoader = new RegisteredComLoader();
    Assert(unavailableLoader.LoadAsync(new FixtureComSource(
                   () => OneControl("Never"),
                   available: false,
                   reason: "registry unavailable here"))
               .GetAwaiter().GetResult() &&
           unavailableLoader.Error == "registry unavailable here",
        "unavailable reason published");
});


// ---- StackOverflow on Add Reference OK (2026-12-13) --------------------
// Selecting a DLL/OCX and clicking OK overflowed the stack on
// Windows. The OK path walks external type graphs (type-library
// alias/interface chains, assembly base chains through sibling
// dlls) and raises Changed into refresh handlers. Every walk is
// now bounded by construction; these checks reproduce the cycle
// shapes headlessly and prove termination.

Check("stackoverflow: bounded chain + change guard terminate on cycles", () =>
{
    // Alias chain A -> B -> A -> ... (type-library shape).
    var chain = new BoundedChain();
    var hops = 0;
    var current = "alias:A";
    while (chain.TryEnter(current))
    {
        hops++;
        current = current == "alias:A" ? "alias:B" : "alias:A";
        Assert(hops < 100, "alias cycle walk terminates");
    }
    Assert(hops == 2, $"cycle stops at revisit (hops={hops})");

    // Self-referential pointer chain: same key every hop.
    var ptrChain = new BoundedChain();
    Assert(ptrChain.TryEnter("ptr:1234") &&
           !ptrChain.TryEnter("ptr:1234"),
        "self-pointer hop rejected on second entry");

    // Deep acyclic chain: hard depth cap.
    var deep = new BoundedChain();
    var entered = 0;
    while (deep.TryEnter("hop:" + entered)) entered++;
    Assert(entered == BoundedChain.MaxDepth,
        $"depth cap enforced (entered={entered})");

    // Change handler that unconditionally re-raises: bounded.
    var guard = new ChangeGuard();
    var rounds = 0;
    Action? handler = null;
    handler = () => { rounds++; guard.Raise(handler); };
    guard.Raise(handler);
    Assert(rounds == ChangeGuard.MaxRounds,
        $"unconditional re-raise bounded (rounds={rounds})");

    // Handler that re-raises once still gets both notifications.
    var guard2 = new ChangeGuard();
    var seen = 0;
    Action? once = null;
    once = () => { seen++; if (seen == 1) guard2.Raise(once); };
    guard2.Raise(once);
    Assert(seen == 2, $"single re-raise delivered (seen={seen})");
});

Check("stackoverflow: dialog apply with re-entrant Changed handler terminates", () =>
{
    var dir = NewTempDir();
    try
    {
        var session = ProjectSession.CreateNew(dir, "ReenterTest");
        File.Copy(acmeDll, Path.Combine(dir, "AcmeControls.dll"));
        var state = new ReferenceDialogState(session);
        state.StageDotNetAssembly(
            Path.Combine(dir, "AcmeControls.dll"));
        // Simulate a refresh handler that applies/mutates again on
        // every Changed (the OK -> Changed -> refresh -> apply
        // loop shape): must coalesce and terminate, with the
        // reference applied exactly once.
        var handlerCalls = 0;
        session.Changed += () =>
        {
            handlerCalls++;
            Assert(handlerCalls < 100,
                "Changed handler loop terminates");
            state.Apply();
        };
        state.Apply();
        Assert(handlerCalls <= ChangeGuard.MaxRounds,
            $"apply re-entry bounded (calls={handlerCalls})");
        Assert(session.Project.References.Count == 1 &&
               session.CustomPaletteItems().Any(i =>
                   i.DisplayName == "Gauge"),
            "reference applied once, toolbox entry present");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

Check("stackoverflow: cyclic base chain through sibling dlls terminates", () =>
{
    var dir = NewTempDir();
    try
    {
        // CycleA.ControlA : CycleB.ControlB and
        // CycleB.ControlB : CycleA.ControlA, plus a type whose
        // base is itself. No C# compiler emits this; craft the
        // metadata directly (a hostile/corrupt browsed DLL can).
        WriteCyclicAssembly(dir, "CycleA", "CycleB",
            "ControlA", selfBaseType: "SelfBase");
        WriteCyclicAssembly(dir, "CycleB", "CycleA",
            "ControlB", selfBaseType: null);
        var catalog = AssemblyCatalog.Read(
            Path.Combine(dir, "CycleA.dll"));
        var controlA = catalog.FindType("Cycle.ControlA");
        Assert(controlA is not null && !controlA.IsControl &&
               !controlA.IsDesignable,
            "cyclic base chain resolves to not-a-control");
        var selfBase = catalog.FindType("Cycle.SelfBase");
        Assert(selfBase is not null && !selfBase.IsControl,
            "self-base type resolves without recursion");
    }
    finally { Directory.Delete(dir, recursive: true); }
});

static void WriteCyclicAssembly(string dir, string assemblyName,
    string otherAssembly, string typeName, string? selfBaseType)
{
    var builder = new System.Reflection.Metadata.Ecma335.MetadataBuilder();
    builder.AddModule(0,
        builder.GetOrAddString(assemblyName + ".dll"),
        builder.GetOrAddGuid(Guid.NewGuid()),
        default, default);
    builder.AddAssembly(
        builder.GetOrAddString(assemblyName),
        new Version(1, 0, 0, 0), default, default, default,
        System.Reflection.AssemblyHashAlgorithm.None);
    var otherRef = builder.AddAssemblyReference(
        builder.GetOrAddString(otherAssembly),
        new Version(1, 0, 0, 0), default, default, default, default);
    var otherType = builder.AddTypeReference(otherRef,
        builder.GetOrAddString("Cycle"),
        builder.GetOrAddString(
            typeName == "ControlA" ? "ControlB" : "ControlA"));
    // Row 1 must be <Module>.
    builder.AddTypeDefinition(default, default,
        builder.GetOrAddString("<Module>"), default,
        System.Reflection.Metadata.Ecma335.MetadataTokens.FieldDefinitionHandle(1),
        System.Reflection.Metadata.Ecma335.MetadataTokens.MethodDefinitionHandle(1));
    builder.AddTypeDefinition(
        System.Reflection.TypeAttributes.Public |
        System.Reflection.TypeAttributes.Class,
        builder.GetOrAddString("Cycle"),
        builder.GetOrAddString(typeName), otherType,
        System.Reflection.Metadata.Ecma335.MetadataTokens.FieldDefinitionHandle(1),
        System.Reflection.Metadata.Ecma335.MetadataTokens.MethodDefinitionHandle(1));
    if (selfBaseType is not null)
    {
        // Row 3: base type is itself.
        var selfHandle = System.Reflection.Metadata.Ecma335.MetadataTokens
            .TypeDefinitionHandle(3);
        builder.AddTypeDefinition(
            System.Reflection.TypeAttributes.Public |
            System.Reflection.TypeAttributes.Class,
            builder.GetOrAddString("Cycle"),
            builder.GetOrAddString(selfBaseType), selfHandle,
            System.Reflection.Metadata.Ecma335.MetadataTokens.FieldDefinitionHandle(1),
            System.Reflection.Metadata.Ecma335.MetadataTokens.MethodDefinitionHandle(1));
    }
    var peBuilder = new System.Reflection.PortableExecutable
        .ManagedPEBuilder(
            System.Reflection.PortableExecutable.PEHeaderBuilder
                .CreateLibraryHeader(),
            new System.Reflection.Metadata.Ecma335
                .MetadataRootBuilder(builder),
            new System.Reflection.Metadata.BlobBuilder());
    var blob = new System.Reflection.Metadata.BlobBuilder();
    peBuilder.Serialize(blob);
    File.WriteAllBytes(Path.Combine(dir, assemblyName + ".dll"),
        blob.ToArray());
}


// ---- OCX crash prevention + 32-bit first-class path (2026-12-13) ----
// Farpoint Spread 8.0 (OLEDB) 32-bit OCX killed the 64-bit IDE
// with ExecutionEngineException when its type library was read
// in-process. Now: PE bitness gate before any COM, typelib always
// read in the VB7.TypeLibHelper child at the OCX's bitness, model
// back as JSON; x64 IDE offers one-click relaunch as win-x86.

Check("ocx: bitness gate routes helper by OCX bitness", () =>
{
    // Full matrix: helper follows the OCX, never the host.
    Assert(AxTypeLibRoute.Decide(AxBitness.X86) is
        { HelperBitness: AxBitness.X86, RuntimeId: "win-x86",
          AssumedLegacy32Bit: false }, "32-bit OCX -> win-x86 helper");
    Assert(AxTypeLibRoute.Decide(AxBitness.X64) is
        { HelperBitness: AxBitness.X64, RuntimeId: "win-x64" },
        "64-bit OCX -> win-x64 helper");
    Assert(AxTypeLibRoute.Decide(AxBitness.Unknown) is
        { HelperBitness: AxBitness.X86, AssumedLegacy32Bit: true },
        "unknown -> assumed legacy 32-bit helper");
    Assert(AxTypeLibRoute.Decide(AxBitness.Arm64) is null,
        "ARM64 OCX has no helper route (clear error, no load)");
    // Designer hosting gate unchanged: mismatch = placeholder.
    Assert(AxProjectBitness.DesignerPlaceholderReason(
        AxBitness.X86, AxBitness.X64) is not null,
        "32-bit OCX in x64 IDE is a placeholder, never hosted");
    Assert(AxProjectBitness.DesignerPlaceholderReason(
        AxBitness.X86, AxBitness.X86) is null,
        "32-bit OCX in x86 IDE hosts for real");
    Assert(AxProjectBitness.DesignerPlaceholderReason(
        AxBitness.X64, AxBitness.X86) is not null,
        "64-bit OCX in x86 IDE is a placeholder");
});

Check("ocx: designer hosting decision matrix + specific reasons", () =>
{
    // 2026-12-13 user test: x86 IDE still showed a generic
    // "ocx placeholder" rectangle for a 32-bit OCX. The decision
    // must host when bitness matches and otherwise name the exact
    // reason (both bitness values / CLSID / load error).
    static AxHostingFacts Facts(
        bool model = true, AxBitness ocx = AxBitness.X86,
        AxBitness process = AxBitness.X86, bool registered = true,
        string? diagnostic = null) => new(
        "Spread1", "FPSpreadADO.fpSpread", model, diagnostic,
        ocx, process, registered,
        "{6C19B7A1-0B7B-11D2-B8E8-00A0C90F26F4}",
        @"C:\Windows\SysWOW64\SPR32X80.OCX");

    var host = AxHosting.Decide(Facts());
    Assert(host.CanHost && host.Reason is null,
        "32-bit OCX + x86 IDE + registered + model hosts for real");
    Assert(host.LogLine.Contains("hosting real control") &&
           host.LogLine.Contains("32-bit"),
        "hosting attempt is logged with bitness");

    var mismatch = AxHosting.Decide(Facts(process: AxBitness.X64));
    Assert(!mismatch.CanHost &&
           mismatch.Reason!.Contains("32-bit (x86)") &&
           mismatch.Reason.Contains("64-bit (x64)") &&
           mismatch.Reason.Contains("win-x86"),
        "mismatch reason names both bitness values + fix");

    var unregistered = AxHosting.Decide(Facts(registered: false));
    Assert(!unregistered.CanHost &&
           unregistered.Reason!.Contains("not registered") &&
           unregistered.Reason.Contains("6C19B7A1") &&
           unregistered.Reason.Contains(@"SysWOW64\regsvr32"),
        "unregistered reason names CLSID + 32-bit regsvr32");

    var noModel = AxHosting.Decide(Facts(model: false,
        diagnostic: "FPSpreadADO: type-library helper (win-x86) " +
                    "crashed reading the OCX (exit code -1)"));
    Assert(!noModel.CanHost &&
           noModel.Reason!.Contains("helper (win-x86) crashed"),
        "missing model reason carries the load diagnostic");

    var unknown = AxHosting.Decide(Facts(ocx: AxBitness.Unknown));
    Assert(unknown.CanHost,
        "unknown bitness + registered still attempts hosting");

    var (reason, log) = AxHosting.ActivationFailure(
        "Spread1", "FPSpreadADO.fpSpread",
        "{6C19B7A1-0B7B-11D2-B8E8-00A0C90F26F4}",
        new InvalidOperationException("license required",
            new System.Runtime.InteropServices.COMException(
                "class not licensed", unchecked((int)0x80040112))));
    Assert(reason.Contains("activation failed") &&
           reason.Contains("0x80040112") &&
           log.Contains("Spread1"),
        "activation failure reason names HRESULT, never generic");
});

Check("ocx: activation diagnosis probes process registry view first", () =>
{
    // A CLSID registered in both views must resolve to the view
    // this process can activate; the other view is diagnostic.
    Assert(AxActivation.ViewsToProbe(AxBitness.X86)[0] ==
           AxRegistryView.Registry32,
        "x86 process probes WOW6432Node view first");
    Assert(AxActivation.ViewsToProbe(AxBitness.X64)[0] ==
           AxRegistryView.Registry64,
        "x64 process probes native view first");
    // Real InprocServer32 shapes: quoted and env-var paths must
    // normalize before File.Exists / PE bitness checks.
    Environment.SetEnvironmentVariable("VB7_TEST_OCX_DIR",
        @"C:\Windows\SysWOW64");
    Assert(AxActivation.NormalizeServerPath(
               @"""%VB7_TEST_OCX_DIR%\SPR32X80.OCX""") ==
           @"C:\Windows\SysWOW64\SPR32X80.OCX",
        "quoted env-var server path normalizes");
    Assert(AxActivation.NormalizeServerPath(
               @"  C:\OCX\a.ocx ") == @"C:\OCX\a.ocx",
        "plain server path trims");
    // Synthetic PE headers: server bitness from Machine field.
    static byte[] Pe(ushort machine)
    {
        var bytes = new byte[0x100];
        bytes[0] = (byte)'M'; bytes[1] = (byte)'Z';
        BitConverter.GetBytes(0x80).CopyTo(bytes, 0x3C);
        bytes[0x80] = (byte)'P'; bytes[0x81] = (byte)'E';
        BitConverter.GetBytes(machine).CopyTo(bytes, 0x84);
        return bytes;
    }
    Assert(PeBitness.Read(Pe(0x014c)) == AxBitness.X86 &&
           PeBitness.Read(Pe(0x8664)) == AxBitness.X64,
        "PE machine type gives server bitness");
});

Check("ocx: activation HRESULT extraction and mapping", () =>
{
    var wrapped = new InvalidOperationException("outer",
        new System.Reflection.TargetInvocationException(
            new System.Runtime.InteropServices.COMException(
                "not licensed", unchecked((int)0x80040112))));
    Assert(AxActivation.ExtractHResult(wrapped) ==
           unchecked((int)0x80040112),
        "deepest COM HRESULT extracted through wrappers");
    Assert(AxActivation.ExtractHResult(
               new InvalidOperationException("plain")) is null,
        "no COM exception means no HRESULT");
    Assert(AxActivation.DescribeHResult(
               unchecked((int)0x80040154)).Name ==
           "REGDB_E_CLASSNOTREG" &&
           AxActivation.DescribeHResult(
               unchecked((int)0x8007007E)).Guidance
               .Contains("dependency"),
        "known HRESULTs map to name + guidance");
    Assert(AxActivation.DescribeHResult(
               unchecked((int)0x80049999)).Name == "",
        "unknown HRESULT gets no invented explanation");
});

Check("ocx: activation failure message states both bitnesses + HRESULT", () =>
{
    // 2026-12-13 user test: fpSpread in the x86 IDE failed and
    // the message guessed bitness without naming the OCX's own.
    var spread = new AxRegisteredServer(
        @"C:\Windows\SysWOW64\FPSPRU80.OCX",
        AxRegistryView.Registry32, "Apartment",
        FileExists: true, AxBitness.X86);
    var licensed = AxActivation.ComposeCreationFailure(
        "FPUSpreadADO.fpSpread",
        "{de52502e-f837-492b-ae14-a182531afaf4}",
        AxBitness.X86, spread,
        unchecked((int)0x80040112));
    Assert(licensed.Contains("server is 32-bit (x86)") &&
           licensed.Contains("this process is 32-bit (x86)") &&
           licensed.Contains("WOW6432Node") &&
           licensed.Contains("FPSPRU80.OCX") &&
           licensed.Contains("0x80040112") &&
           licensed.Contains("CLASS_E_NOTLICENSED") &&
           licensed.Contains("license"),
        "matching bitness + NOTLICENSED: both bitnesses, path, " +
        "HRESULT, license guidance");
    Assert(!licensed.Contains("bitnesses differ"),
        "no bitness-mismatch advice when bitnesses match");

    var mismatch = AxActivation.ComposeCreationFailure(
        "FPUSpreadADO.fpSpread", "{de52502e}",
        AxBitness.X64, spread,
        unchecked((int)0x80040154));
    Assert(mismatch.Contains("server is 32-bit (x86)") &&
           mismatch.Contains("this process is 64-bit (x64)") &&
           mismatch.Contains("bitnesses differ") &&
           mismatch.Contains("win-x86") &&
           mismatch.Contains("REGDB_E_CLASSNOTREG"),
        "real mismatch: both bitnesses + win-x86 advice + HRESULT");

    var stale = AxActivation.ComposeCreationFailure(
        "Acme.Grid", "{11111111}", AxBitness.X86,
        spread with { FileExists = false,
                      ServerBitness = AxBitness.Unknown },
        unchecked((int)0x80070002));
    Assert(stale.Contains("does not exist") &&
           stale.Contains("stale"),
        "missing server file is called stale registration");

    var unregistered = AxActivation.ComposeCreationFailure(
        "Acme.Grid", "{11111111}", AxBitness.X86, null,
        unchecked((int)0x80040154));
    Assert(unregistered.Contains("no InprocServer32") &&
           unregistered.Contains(@"SysWOW64\regsvr32"),
        "unregistered names the missing registration + fix");
});

Check("ocx: same-bitness helper uses matching dotnet host", () =>
{
    // Bare "dotnet" resolves via PATH (usually the 64-bit install):
    // an x86 IDE launched a 64-bit helper that died on the 32-bit
    // OCX, the model never loaded, placeholder forever.
    Assert(AxTypeLibHelperClient.ChooseSameBitnessDotnet(
               @"C:\Program Files (x86)\dotnet\dotnet.exe",
               @"C:\Program Files (x86)\dotnet\dotnet.exe") ==
           @"C:\Program Files (x86)\dotnet\dotnet.exe",
        "x86 IDE (launched via x86 dotnet) reuses that host");
    Assert(AxTypeLibHelperClient.ChooseSameBitnessDotnet(
               @"C:\vb7\VB7.IDE.exe",
               @"C:\Program Files (x86)\dotnet\dotnet.exe") ==
           @"C:\Program Files (x86)\dotnet\dotnet.exe",
        "apphost IDE uses the Program Files host for its bitness");
    Assert(AxTypeLibHelperClient.ChooseSameBitnessDotnet(
               null, null) == "dotnet",
        "bare dotnet only as last resort");
});

Check("ocx: model load failure surfaces as diagnostic", () =>
{
    // The placeholder reason must carry WHY the model is missing;
    // ActiveXTypeLibraries used to discard the error (out _).
    var dir = Directory.CreateDirectory(Path.Combine(
        Path.GetTempPath(),
        "vb7-ocx-diag-" + Guid.NewGuid().ToString("N"))).FullName;
    try
    {
        var session = ProjectSession.CreateNew(dir, "DiagProj");
        session.AddOcxReference(Path.Combine(dir, "MISSING.OCX"),
            "MissingGrid");
        Assert(session.ActiveXTypeLibraries().Count == 0,
            "missing OCX contributes no model");
        Assert(session.ActiveXDiagnostics.Any(d =>
                   d.Contains("MissingGrid")),
            "diagnostic names the reference and the failure: " +
            string.Join(" | ", session.ActiveXDiagnostics));
        var form = session.Documents.First(
            d => d.Designer is not null).Designer!;
        Assert(form.ActiveXDiagnostics.Count > 0,
            "diagnostics synced into designer session");
        var added = session.AddForm("Form2").Designer!;
        Assert(added.ActiveXDiagnostics.Count > 0,
            "form added later still gets models/diagnostics");
    }
    finally
    {
        Directory.Delete(dir, recursive: true);
    }
});

Check("ocx: synthetic PE bitness detection", () =>
{
    static byte[] Pe(ushort machine)
    {
        var bytes = new byte[0x100];
        bytes[0] = (byte)'M'; bytes[1] = (byte)'Z';
        BitConverter.GetBytes(0x80).CopyTo(bytes, 0x3C);
        bytes[0x80] = (byte)'P'; bytes[0x81] = (byte)'E';
        BitConverter.GetBytes(machine).CopyTo(bytes, 0x84);
        return bytes;
    }
    Assert(PeBitness.Read(Pe(0x014c)) == AxBitness.X86, "I386");
    Assert(PeBitness.Read(Pe(0x8664)) == AxBitness.X64, "AMD64");
    Assert(PeBitness.Read(Pe(0xAA64)) == AxBitness.Arm64, "ARM64");
    Assert(PeBitness.Read(Pe(0x1234)) == AxBitness.Unknown,
        "unknown machine");
    Assert(PeBitness.Read(new byte[10]) == AxBitness.Unknown,
        "truncated");
    Assert(PeBitness.Read("not a pe file at all......"u8) ==
        AxBitness.Unknown, "non-PE");
});

Check("ocx: helper JSON model round-trip (Farpoint-like)", () =>
{
    var library = new AxTypeLibrary(
        "FPSpreadADO", Guid.Parse("{6C19B7A0-0B7B-11D2-B8E8-00A0C90F26F4}"),
        "8.0", @"C:\Windows\SysWOW64\SPR32X80.OCX", AxBitness.X86,
        new[]
        {
            new AxCoClass("fpSpread",
                Guid.Parse("{6C19B7A1-0B7B-11D2-B8E8-00A0C90F26F4}"),
                "FPSpreadADO.fpSpread", "_DSpreadSheet", "_DSpreadSheetEvents",
                Guid.Parse("{6C19B7A2-0B7B-11D2-B8E8-00A0C90F26F4}"),
                new[]
                {
                    new AxProperty("MaxCols", 1, AxType.Long),
                    new AxProperty("Text", 2, AxType.String,
                        IndexParameters: new[]
                        {
                            new AxParameter("Col", AxType.Long),
                            new AxParameter("Row", AxType.Long,
                                Optional: true, DefaultValue: 1,
                                HasDefault: true),
                        }),
                    new AxProperty("BackColor", 3,
                        new AxType(AxVarType.UInt32, "OLE_COLOR")),
                },
                new[]
                {
                    new AxMethod("SetText", 4, AxType.Boolean,
                        new[]
                        {
                            new AxParameter("Col", AxType.Long),
                            new AxParameter("Value",
                                new AxType(AxVarType.Variant,
                                    ByRef: true)),
                        }),
                },
                new[]
                {
                    new AxEvent("LeaveCell", 5, new[]
                    {
                        new AxParameter("Col", AxType.Long),
                        new AxParameter("Cancel",
                            new AxType(AxVarType.Short, ByRef: true)),
                    }, IsDefault: false),
                }),
        });
    var json = AxTypeLibraryJson.SerializeResult(library);
    Assert(AxTypeLibraryJson.TryParseResult(json,
        out var parsed, out var error) && parsed is not null,
        "round-trip parses: " + error);
    Assert(parsed!.Name == "FPSpreadADO" &&
           parsed.Bitness == AxBitness.X86 &&
           parsed.Version == "8.0" &&
           parsed.Classes.Count == 1, "library fields");
    var cls = parsed.Classes[0];
    Assert(cls.Name == "fpSpread" && cls.IsControl &&
           cls.Props.Count == 3 && cls.Meths.Count == 1 &&
           cls.Evts.Count == 1, "coclass members");
    var text = cls.FindProperty("Text")!;
    Assert(text.IsIndexed && text.Index.Count == 2 &&
           text.Index[1].HasDefault &&
           Equals(text.Index[1].DefaultValue, 1),
        "indexed property + default");
    Assert(cls.FindProperty("BackColor")!.Type.IsColor,
        "OLE_COLOR survives");
    Assert(cls.Meths[0].Params[1].Type.ByRef, "ByRef survives");
    Assert(cls.Evts[0].Params[1].Type.ByRef, "event ByRef survives");
});

Check("ocx: helper protocol errors are clean, never throw", () =>
{
    Assert(!AxTypeLibraryJson.TryParseResult(
        AxTypeLibraryJson.SerializeError("boom"),
        out var lib, out var err) && lib is null && err == "boom",
        "ok:false envelope");
    Assert(!AxTypeLibraryJson.TryParseResult("",
        out _, out err) && err is not null, "empty output");
    Assert(!AxTypeLibraryJson.TryParseResult("not json {",
        out _, out err) && err is not null, "malformed JSON");
    Assert(!AxTypeLibraryJson.TryParseResult(
        "{\"ok\":true}", out _, out err) && err is not null,
        "missing library");
    Assert(!AxTypeLibraryJson.TryParseResult(
        "{\"ok\":true,\"library\":{\"classes\":[42]}}",
        out _, out err) && err is not null, "malformed model");
});

Check("ocx: x86 IDE relaunch plan matrix", () =>
{
    var x64Ide = @"C:\VB7\win-x64";
    bool SiblingExists(string path) =>
        path.Replace('\\', '/').EndsWith(
            "win-x86/VB7.IDE.exe", StringComparison.Ordinal);
    // 32-bit OCX in x64 IDE + sibling x86 build -> relaunch.
    var plan = OcxIdeRelaunch.Plan(
        new[] { AxBitness.X86 }, AxBitness.X64, x64Ide,
        SiblingExists, _ => null);
    Assert(plan.Action == OcxRelaunchAction.Relaunch &&
           plan.IdeExePath is not null &&
           plan.IdeExePath.Contains("win-x86"),
        "32-bit OCX + sibling -> relaunch x86 IDE");
    // Already x86: nothing to do.
    Assert(OcxIdeRelaunch.Plan(new[] { AxBitness.X86 },
        AxBitness.X86, @"C:\VB7\win-x86",
        SiblingExists, _ => null).Action == OcxRelaunchAction.None,
        "x86 IDE + 32-bit OCX -> none");
    // No OCX / unknown only: no nagging.
    Assert(OcxIdeRelaunch.Plan(Array.Empty<AxBitness>(),
        AxBitness.X64, x64Ide, SiblingExists, _ => null).Action ==
        OcxRelaunchAction.None, "no OCX -> none");
    Assert(OcxIdeRelaunch.Plan(new[] { AxBitness.Unknown },
        AxBitness.X64, x64Ide, SiblingExists, _ => null).Action ==
        OcxRelaunchAction.None, "unknown bitness -> none");
    // Source tree present, no sibling: publish then relaunch.
    bool SourceExists(string path) =>
        path.Replace('\\', '/').EndsWith(
            "src/VB7.IDE/VB7.IDE.csproj", StringComparison.Ordinal);
    plan = OcxIdeRelaunch.Plan(new[] { AxBitness.X86 },
        AxBitness.X64, @"C:\src\compiler\src\VB7.IDE\bin\Release",
        SourceExists, _ => null,
        dotnetHostPath: @"C:\Program Files (x86)\dotnet\dotnet.exe",
        dotnetHostChecked: true);
    Assert(plan.Action == OcxRelaunchAction.PublishThenRelaunch &&
           plan.PublishCommand is not null &&
           plan.PublishCommand.Contains("-r win-x86"),
        "source tree -> publish win-x86 then relaunch");
    // Neither: instructions with the publish command.
    plan = OcxIdeRelaunch.Plan(new[] { AxBitness.X86 },
        AxBitness.X64, x64Ide, _ => false, _ => null);
    Assert(plan.Action == OcxRelaunchAction.ShowInstructions &&
           plan.Message.Contains("win-x86"),
        "no sibling/source -> instructions");
    // Env override wins.
    plan = OcxIdeRelaunch.Plan(new[] { AxBitness.X86 },
        AxBitness.X64, x64Ide,
        p => p == @"D:\ide86\VB7.IDE.exe",
        name => name == "VB7_IDE_X86" ? @"D:\ide86\VB7.IDE.exe" : null);
    Assert(plan.Action == OcxRelaunchAction.Relaunch &&
           plan.IdeExePath == @"D:\ide86\VB7.IDE.exe",
        "VB7_IDE_X86 override");
});

Check("ocx: x86 publish needs no apphost pack, cache reused", () =>
{
    // 2026-12-13 user test: publish failed after a long silent
    // wait. Root cause class: default apphost forces restore to
    // download Microsoft.NETCore.App.Host.win-x86 from NuGet.
    var args = OcxIdeRelaunch.PublishArguments(
        @"D:\src\VB7.IDE.csproj", "win-x86", @"C:\cache\win-x86");
    Assert(args.Contains("-p:UseAppHost=false") &&
           args.Contains("-r") && args.Contains("win-x86") &&
           args.Contains("--self-contained"),
        "publish args: no apphost, framework-dependent win-x86");
    var command = OcxIdeRelaunch.PublishCommand(
        @"D:\my src\VB7.IDE.csproj", "win-x86",
        @"C:\cache dir\win-x86");
    Assert(command.Contains("\"D:\\my src\\VB7.IDE.csproj\"") &&
           command.Contains("-p:UseAppHost=false"),
        "displayed command quotes paths, matches arguments");

    var host = @"C:\Program Files (x86)\dotnet\dotnet.exe";
    bool SourceExists(string path) =>
        path.Replace('\\', '/').EndsWith(
            "src/VB7.IDE/VB7.IDE.csproj", StringComparison.Ordinal);
    var cache = @"C:\Users\u\AppData\Local\VB7\ide-cache";
    var exeDir =
        @"D:\src\compiler\src\VB7.IDE\bin\Debug\net10.0-windows\";

    // Publish output goes to the per-user cache, never inside
    // the running IDE folder (trailing-separator parent bug).
    var plan = OcxIdeRelaunch.Plan(new[] { AxBitness.X86 },
        AxBitness.X64, exeDir, SourceExists, _ => null,
        cacheDirectory: cache,
        dotnetHostPath: host, dotnetHostChecked: true);
    Assert(plan.Action == OcxRelaunchAction.PublishThenRelaunch &&
           plan.PublishOutputDirectory ==
               Path.Combine(cache, "win-x86") &&
           plan.IdeExePath is not null &&
           plan.IdeExePath.EndsWith("VB7.IDE.dll") &&
           plan.LaunchViaDotnetHost &&
           plan.DotnetHostPath == host,
        "publish to cache, launch dll via x86 dotnet host");

    // Fresh cache: relaunch directly, no republish.
    var now = DateTime.UtcNow;
    bool CacheExists(string path) => SourceExists(path) ||
        path.Replace('\\', '/').EndsWith(
            "ide-cache/win-x86/VB7.IDE.dll",
            StringComparison.Ordinal);
    plan = OcxIdeRelaunch.Plan(new[] { AxBitness.X86 },
        AxBitness.X64, exeDir, CacheExists, _ => null,
        cacheDirectory: cache,
        fileLastWriteTimeUtc: _ => now,
        newestSourceTimeUtc: now.AddHours(-1),
        dotnetHostPath: host, dotnetHostChecked: true);
    Assert(plan.Action == OcxRelaunchAction.Relaunch &&
           plan.PublishCommand is null &&
           plan.LaunchViaDotnetHost,
        "fresh cache -> relaunch without publish");

    // Stale cache (IDE rebuilt since): publish again.
    plan = OcxIdeRelaunch.Plan(new[] { AxBitness.X86 },
        AxBitness.X64, exeDir, CacheExists, _ => null,
        cacheDirectory: cache,
        fileLastWriteTimeUtc: _ => now.AddHours(-2),
        newestSourceTimeUtc: now,
        dotnetHostPath: host, dotnetHostChecked: true);
    Assert(plan.Action == OcxRelaunchAction.PublishThenRelaunch,
        "stale cache -> republish");
    Assert(!OcxIdeRelaunch.IsCacheFresh(null, now) &&
           OcxIdeRelaunch.IsCacheFresh(now, null, now.AddHours(-1)) &&
           !OcxIdeRelaunch.IsCacheFresh(now, now.AddMinutes(1)),
        "cache freshness matrix");

    // No 32-bit runtime/host: immediate instructions naming the
    // missing piece, no publish attempt.
    plan = OcxIdeRelaunch.Plan(new[] { AxBitness.X86 },
        AxBitness.X64, exeDir, SourceExists, _ => null,
        cacheDirectory: cache,
        dotnetHostPath: null, dotnetHostChecked: true);
    Assert(plan.Action == OcxRelaunchAction.ShowInstructions &&
           plan.Message.Contains("32비트 .NET 10 Desktop Runtime") &&
           plan.Message.Contains("dotnet.microsoft.com") &&
           plan.Message.Contains(@"Program Files (x86)"),
        "missing x86 runtime -> install instructions");

    // Host discovery: env override and ProgramFiles(x86).
    Assert(OcxIdeRelaunch.FindDotnetHost("win-x86",
               p => p == @"E:\dotnet86\dotnet.exe",
               name => name == "VB7_DOTNET_X86"
                   ? @"E:\dotnet86\dotnet.exe" : null) ==
           @"E:\dotnet86\dotnet.exe", "VB7_DOTNET_X86 override");
    Assert(OcxIdeRelaunch.FindDotnetHost("win-x86",
               p => p.Replace('\\', '/').EndsWith(
                   "dotnet/dotnet.exe", StringComparison.Ordinal),
               name => name == "ProgramFiles(x86)"
                   ? @"C:\Program Files (x86)" : null) is not null,
        "ProgramFiles(x86) host found");
});

Check("ocx: publish failure shows dotnet error tail", () =>
{
    var output = string.Join("\n",
        Enumerable.Range(1, 60).Select(i => $"  Restoring {i}")) +
        "\nerror NU1301: Unable to load the service index for " +
        "source https://api.nuget.org/v3/index.json.\n" +
        "  Failed to restore VB7.IDE.csproj";
    var tail = OcxIdeRelaunch.ErrorTail(output);
    Assert(tail.Contains("NU1301") &&
           !tail.Contains("Restoring 1\n"),
        "error lines picked over restore noise");
    var message = OcxIdeRelaunch.PublishFailureMessage(
        "win-x86", "dotnet publish x -r win-x86", 1, output);
    Assert(message.Contains("NU1301") &&
           message.Contains("종료 코드 1") &&
           message.Contains("dotnet publish x") &&
           message.Contains("32비트 .NET 10 Desktop Runtime"),
        "failure dialog: tail + command + exit + hint");
    Assert(OcxIdeRelaunch.ErrorTail("") == "(dotnet 출력 없음)",
        "empty output placeholder");
    var longTail = OcxIdeRelaunch.ErrorTail(
        string.Join("\n", Enumerable.Range(1, 500)
            .Select(i => "line " + i + new string('x', 80))));
    Assert(longTail.Length <= 3600 &&
           longTail.Contains("line 500"),
        "tail bounded, keeps the end");
});

Check("ocx: made-exe RID for 32-bit OCX project is win-x86", () =>
{
    var decision = AxProjectBitness.Decide(new[]
        { ("FPSpreadADO", AxBitness.X86) });
    Assert(decision.RuntimeId == "win-x86" &&
           decision.Bitness == AxBitness.X86,
        "32-bit OCX -> win-x86 exe");
    Assert(AxProjectBitness.Decide(new[]
        { ("X", AxBitness.X64) }).RuntimeId == "win-x64",
        "64-bit OCX -> win-x64 exe");
});


Check("references dialog: installed list loads on open, no tab switch", () =>
{
    // The dialog starts enumeration in its constructor; the
    // loader state machine must go loading -> loaded with rows
    // available from Shown() immediately, and a second start
    // (OnLoad) must be a no-op that keeps the rows.
    var gate = new ManualResetEventSlim(false);
    var source = new FixtureComSource(() => new RegisteredComSnapshot(
        new RawClsidEntry[]
        {
            new("{FFFFFFFF-FFFF-FFFF-FFFF-FFFFFFFFFFFF}",
                "Farpoint Spread 8.0 (OLEDB)", "FPSpreadADO.fpSpread",
                @"C:\Windows\SysWOW64\SPR32X80.OCX",
                null, "8.0", true, Array.Empty<string>(), true),
        },
        Array.Empty<RawTypeLibEntry>()), gate: gate);
    var loader = new RegisteredComLoader();
    var loadTask = loader.LoadAsync(source);
    Assert(loader.IsLoading && loader.Catalog is null,
        "loading state visible immediately on open");
    Assert(loader.Shown("", controlsOnly: true).Count == 0,
        "no rows while loading (progress shown instead)");
    gate.Set();
    Assert(loadTask.GetAwaiter().GetResult() && !loader.IsLoading,
        "load completes");
    var shown = loader.Shown("", controlsOnly: true);
    Assert(shown.Count == 1 &&
           shown[0].Name.Contains("Farpoint") && shown[0].Is32Bit,
        "installed OCX row available without tab switching");
    Assert(!loader.LoadAsync(source).GetAwaiter().GetResult() &&
           loader.Shown("", true).Count == 1,
        "second start (OnLoad) is a no-op, rows stay");
});


Check("ado: connection string translation (SQLOLEDB -> SqlClient)", () =>
{
    var t = VB7.Ado.AdoRuntime.TranslateConnectionString(
        "Provider=SQLOLEDB;Data Source=.\\SQLEXPRESS;Initial Catalog=pubs;Integrated Security=SSPI");
    Assert(t.Contains("Server=.\\SQLEXPRESS") &&
           t.Contains("Database=pubs") &&
           t.Contains("Integrated Security=true") &&
           t.Contains("Encrypt=False") &&
           !t.Contains("Provider"), "SSPI form: " + t);
    var t2 = VB7.Ado.AdoRuntime.TranslateConnectionString(
        "Provider=MSOLEDBSQL;Server=db1;Database=Northwind;User ID=sa;Password=\"p;w\"");
    Assert(t2.Contains("Server=db1") && t2.Contains("User Id=sa") &&
           t2.Contains("Password=\"p;w\""), "sql auth form: " + t2);
    var t3 = VB7.Ado.AdoRuntime.TranslateConnectionString(
        "Data Source=db1;Initial Catalog=x;Encrypt=True");
    Assert(t3.Contains("Encrypt=True") && !t3.Contains("Encrypt=False"),
        "explicit Encrypt kept: " + t3);
    var threw = false;
    try
    {
        VB7.Ado.AdoRuntime.TranslateConnectionString(
            "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=x.mdb");
    }
    catch (VB7.VBRuntimeException ex)
    {
        threw = ex.Number == -2146824582;
    }
    Assert(threw, "non-SQL provider rejected with ADO error number");
});

Check("ado: SqlClient package only when ADODB used", () =>
{
    var plain = DeploymentPublish.ProjectXml("App", "r.dll", "w.dll");
    Assert(!plain.Contains("SqlClient"),
        "non-DB publish project has no SqlClient package");
    var ado = DeploymentPublish.ProjectXml("App", "r.dll", "w.dll",
        usesAdo: true);
    Assert(ado.Contains(
        "<PackageReference Include=\"Microsoft.Data.SqlClient\""),
        "ADO publish project adds SqlClient package");
    var args = DeploymentPublish.PublishArguments(
        DeploymentMode.FrameworkDependent, "p.csproj", "out",
        usesAdo: true);
    Assert(args.Contains("--self-contained") && args.Contains("false"),
        "framework+ADO publishes framework-dependent");
    var threw = false;
    try
    {
        DeploymentPublish.PublishArguments(
            DeploymentMode.FrameworkDependent, "p.csproj", "out");
    }
    catch (CompileException) { threw = true; }
    Assert(threw, "framework without ADO still skips publish");
});


// ---- OCX full-feature audit (2026-12-13): reference controls must
// expose ALL original features. Rich fixture: hidden/restricted
// members, enums, module/interface constants, records, typed
// arrays, optional (default / Missing / Date / Currency),
// ParamArray, indexed+default property, putref, bindable flags,
// non-control coclass, _NewEnum, many event shapes.

static AxTypeLibrary RichOcxLibrary() => new(
    "AcmeGridLib", Guid.Parse("{11111111-1111-1111-1111-111111111111}"),
    "8.0", @"C:\OCX\AcmeGrid.ocx", AxBitness.X86,
    CoClasses: new[]
    {
        new AxCoClass("AcmeGrid",
            Guid.Parse("{22222222-2222-2222-2222-222222222222}"),
            "AcmeGridLib.AcmeGrid", "_AcmeGrid", "_AcmeGridEvents",
            Guid.Parse("{33333333-3333-3333-3333-333333333333}"),
            Properties: new[]
            {
                new AxProperty("Rows", 13, AxType.Long),
                new AxProperty("ScrollBars", 47,
                    new AxType(AxVarType.Long,
                        "ScrollBarsSettings",
                        EnumName: "ScrollBarsSettings")),
                new AxProperty("CellText", 31, AxType.String,
                    IndexParameters: new[]
                    {
                        new AxParameter("Col", AxType.Long),
                        new AxParameter("Row", AxType.Long,
                            Optional: true, DefaultValue: 1,
                            HasDefault: true),
                    }, IsDefault: true),
                new AxProperty("DataSource", 60,
                    new AxType(AxVarType.Dispatch, "DataSource")),
                new AxProperty("hWnd", -515, AxType.Long),
                new AxProperty("SecretMode", 61, AxType.Long,
                    Hidden: true),
                new AxProperty("InternalState", 62, AxType.Long,
                    Restricted: true),
                new AxProperty("ReadOnlyInfo", 63, AxType.String,
                    CanPut: false),
                new AxProperty("Font", -512,
                    new AxType(AxVarType.Dispatch, "IFontDisp"),
                    CanPut: false, CanPutRef: true),
                new AxProperty("Names", 64,
                    new AxType(AxVarType.String, IsArray: true,
                        ElementType: AxType.String)),
                new AxProperty("Scores", 65,
                    new AxType(AxVarType.Long, IsArray: true,
                        ElementType: AxType.Long)),
                new AxProperty("Helper", 66,
                    new AxType(AxVarType.Dispatch, "GridHelper"),
                    CanPut: true, CanPutRef: true),
                new AxProperty("BoundValue", 67, AxType.Long,
                    Bindable: true, RequestEdit: true,
                    DefaultBind: true),
            },
            Methods: new[]
            {
                new AxMethod("AddItem", 30, AxType.Void, new[]
                {
                    new AxParameter("Item", AxType.String),
                    new AxParameter("Index", AxType.Variant,
                        Optional: true),
                }),
                new AxMethod("LoadData", 70, AxType.Boolean, new[]
                {
                    new AxParameter("Names",
                        new AxType(AxVarType.String, IsArray: true,
                            ElementType: AxType.String)),
                    new AxParameter("Scores",
                        new AxType(AxVarType.Long, ByRef: true,
                            IsArray: true,
                            ElementType: AxType.Long)),
                    new AxParameter("Mode",
                        new AxType(AxVarType.Long,
                            "ScrollBarsSettings",
                            EnumName: "ScrollBarsSettings"),
                        Optional: true, DefaultValue: 3,
                        HasDefault: true),
                }),
                new AxMethod("Configure", 71, AxType.Void, new[]
                {
                    new AxParameter("When",
                        new AxType(AxVarType.Date),
                        Optional: true,
                        DefaultValue: new DateTime(2020, 1, 2),
                        HasDefault: true),
                    new AxParameter("Price",
                        new AxType(AxVarType.Currency),
                        Optional: true, DefaultValue: 1.5m,
                        HasDefault: true),
                    new AxParameter("Caption", AxType.String,
                        Optional: true),
                    new AxParameter("Enabled2", AxType.Boolean,
                        Optional: true, DefaultValue: true,
                        HasDefault: true),
                }),
                new AxMethod("SumAll", 72,
                    new AxType(AxVarType.Double), new[]
                    {
                        new AxParameter("Values",
                            new AxType(AxVarType.Variant,
                                IsArray: true,
                                ElementType: AxType.Variant),
                            IsParamArray: true),
                    }),
                new AxMethod("HiddenMethod", 73, AxType.Long,
                    Hidden: true),
                new AxMethod("_NewEnum", -4,
                    new AxType(AxVarType.Unknown), Hidden: true),
                new AxMethod("GetHelper", 74,
                    new AxType(AxVarType.Dispatch, "GridHelper")),
                new AxMethod("Refresh", -550, AxType.Void),
                new AxMethod("QueryInterface", 0x60000000,
                    AxType.Long),
            },
            Events: new[]
            {
                new AxEvent("Click", -600, IsDefault: true),
                new AxEvent("BeforeEdit", 80, new[]
                {
                    new AxParameter("Row", AxType.Long),
                    new AxParameter("Cancel",
                        new AxType(AxVarType.Boolean, ByRef: true)),
                    new AxParameter("Mode",
                        new AxType(AxVarType.Long, "EditMode",
                            EnumName: "EditMode")),
                }),
                new AxEvent("DataLoaded", 81, new[]
                {
                    new AxParameter("Names",
                        new AxType(AxVarType.String, IsArray: true,
                            ElementType: AxType.String)),
                }),
                new AxEvent("SecretEvent", 82, Hidden: true),
            },
            IsControl: true,
            Constants: new[]
            {
                new AxConstant("VersionTag", "8.0", AxType.String,
                    "_AcmeGrid"),
            }),
        new AxCoClass("GridHelper",
            Guid.Parse("{44444444-4444-4444-4444-444444444444}"),
            "AcmeGridLib.GridHelper", "_GridHelper",
            "_GridHelperEvents",
            Guid.Parse("{55555555-5555-5555-5555-555555555555}"),
            Properties: new[]
            {
                new AxProperty("Title", 1, AxType.String),
            },
            Methods: new[]
            {
                new AxMethod("Compute", 2, AxType.Long, new[]
                {
                    new AxParameter("Value", AxType.Long),
                    new AxParameter("Scale", AxType.Long,
                        Optional: true),
                }),
            },
            Events: new[]
            {
                new AxEvent("Changed", 3, new[]
                {
                    new AxParameter("Value", AxType.Long),
                }),
            },
            IsControl: false),
    },
    Enums: new[]
    {
        new AxEnum("ScrollBarsSettings", new[]
        {
            new AxEnumMember("flexNone", 0),
            new AxEnumMember("flexHorizontal", 1),
            new AxEnumMember("flexVertical", 2),
            new AxEnumMember("flexBoth", 3),
        }),
        new AxEnum("EditMode", new[]
        {
            new AxEnumMember("emNone", 0),
            new AxEnumMember("emEdit", 1),
        }),
    },
    Modules: new[]
    {
        new AxModule("GridConstants", new[]
        {
            new AxConstant("MaxRowsLimit", 1000000, AxType.Long,
                "GridConstants"),
            new AxConstant("DefaultCaption", "Grid",
                AxType.String, "GridConstants"),
            new AxConstant("StartDate", new DateTime(1999, 6, 1),
                new AxType(AxVarType.Date), "GridConstants"),
            new AxConstant("UnitPrice", 2.5m,
                new AxType(AxVarType.Currency), "GridConstants"),
        }),
    },
    Records: new[]
    {
        new AxRecord("CellRange", new[]
        {
            new AxRecordField("Row", AxType.Long),
            new AxRecordField("Col", AxType.Long),
            new AxRecordField("Caption", AxType.String),
        }),
    },
    Diagnostics: new[] { "fixture note" });

Check("ocx full: rich model JSON round-trip (enums/constants/etc)", () =>
{
    var library = RichOcxLibrary();
    var json = AxTypeLibraryJson.SerializeResult(library);
    Assert(AxTypeLibraryJson.TryParseResult(json,
        out var parsed, out var error) && parsed is not null,
        "round-trip parses: " + error);
    Assert(parsed!.EnumDefs.Count == 2 &&
           parsed.FindEnum("ScrollBarsSettings")!.MemberList
               .Any(m => m.Name == "flexBoth" && m.Value == 3),
        "enum definitions + values survive");
    Assert(parsed.ModuleDefs.Count == 1 &&
           parsed.ModuleDefs[0].Consts.Count == 4 &&
           parsed.RecordDefs.Count == 1 &&
           parsed.RecordDefs[0].FieldList.Count == 3 &&
           parsed.Notes.Contains("fixture note"),
        "modules/records/diagnostics survive");
    var grid = parsed.Classes[0];
    Assert(grid.Consts.Count == 1 &&
           grid.FindProperty("SecretMode")!.Hidden &&
           grid.FindProperty("InternalState")!.Restricted &&
           grid.FindProperty("BoundValue") is
               { Bindable: true, RequestEdit: true,
                 DefaultBind: true },
        "interface constants + hidden/restricted/bindable flags");
    var names = grid.FindProperty("Names")!.Type;
    Assert(names.IsArray &&
           names.ElementType!.Kind == AxVarType.String &&
           grid.FindProperty("ScrollBars")!.Type.EnumName ==
               "ScrollBarsSettings",
        "array element + enum name survive");
    var configure = grid.FindMethod("Configure")!;
    Assert(configure.Params[0].DefaultValue is DateTime &&
           configure.Params[1].DefaultValue is decimal,
        "Date/Currency defaults survive");
    Assert(grid.FindMethod("SumAll")!.Params[0].IsParamArray &&
           !parsed.Classes[1].IsControl,
        "ParamArray + non-control coclass survive");
    Assert(parsed.AllConstants.Any(c => c.Name == "flexBoth") &&
           parsed.AllConstants.Any(c => c.Name == "MaxRowsLimit") &&
           parsed.AllConstants.Any(c => c.Name == "VersionTag"),
        "all constants flattened VB6-style");
});

Check("ocx full: wrapper exposes hidden/enum/array/optional/etc", () =>
{
    var library = RichOcxLibrary();
    var types = AxWrapperGenerator.GenerateTypes(library);
    var wrapper = AxWrapperGenerator.Generate(
        library, library.Classes[0]);
    var helper = AxWrapperGenerator.Generate(
        library, library.Classes[1]);
    foreach (var text in new[]
    {
        "namespace VB7.ActiveX.Generated.AcmeGridLib",
        "public enum ScrollBarsSettings",
        "flexBoth = 3",
        "public struct CellRange",
        "public static class GridConstants",
        "public const int MaxRowsLimit = 1000000;",
        "public static class Constants",
        "public const int flexBoth = 3;",
    })
        Assert(types.Contains(text), "types contain: " + text);
    foreach (var text in new[]
    {
        // Hidden/restricted generated, browsable-never.
        "public int SecretMode",
        "public int InternalState",
        "public int HiddenMethod()",
        "EditorBrowsableState.Never",
        // Enum-typed property + array properties.
        "public VB7.ActiveX.Generated.AcmeGridLib.ScrollBarsSettings ScrollBars",
        "public string[] Names",
        "public int[] Scores",
        // Extender-adjacent OCX members no longer skipped.
        "public object DataSource",
        "public int hWnd",
        // Indexed + default property indexer.
        "public string get_CellText(int col, int row = 1)",
        "public string this[int col, int row]",
        // Optional: Missing vs typed defaults.
        "public void AddItem(string item, object index = null)",
        "index ?? VB7.WinForms.VbAxMissing.Value",
        "ScrollBarsSettings.flexBoth",
        "object when = null",
        "decimal price = 1.5m",
        "object caption = null",
        "bool enabled2 = true",
        // ParamArray, ByRef array, coclass-typed members.
        "params object[] values",
        "ref int[] scores",
        "public VB7.ActiveX.Generated.GridHelper Helper",
        "public void set_HelperRef(",
        "public VB7.ActiveX.Generated.GridHelper GetHelper()",
        // _NewEnum -> IEnumerable, vtable plumbing skipped.
        "System.Collections.IEnumerable",
        "GetEnumerator() => GetOcxEnumerator()",
        // Events: enum/array/hidden.
        "BeforeEditEventHandler(int row, ref bool cancel, VB7.ActiveX.Generated.AcmeGridLib.EditMode mode)",
        "DataLoadedEventHandler(string[] names)",
        "SecretEvent",
        "public const string VersionTag = \"8.0\";",
    })
        Assert(wrapper.Contains(text), "wrapper contains: " + text);
    Assert(!wrapper.Contains("QueryInterface"),
        "vtable-only plumbing has no facade member");
    foreach (var text in new[]
    {
        "public sealed class GridHelper : VB7.WinForms.VbComObject",
        "public GridHelper(object dispatch)",
        "public static GridHelper Wrap(object? dispatch)",
        "public string Title",
        "public int Compute(int value, object scale = null)",
        "scale ?? VB7.WinForms.VbAxMissing.Value",
        "protected override object?[]? OnComEvent",
    })
        Assert(helper.Contains(text), "helper contains: " + text);
    Assert(AxWrapperGenerator.CSharpTypeFor(library,
               library.Classes[0].FindProperty("ScrollBars")!.Type)
           == "VB7.ActiveX.Generated.AcmeGridLib.ScrollBarsSettings",
        "CSharpTypeFor resolves enum for codegen");
});

Check("ocx full: generated wrapper+types+usage compiles (Roslyn)", () =>
{
    var library = RichOcxLibrary();
    var usage = """
        using VB7.ActiveX.Generated;
        using VB7.ActiveX.Generated.AcmeGridLib;
        static class Use
        {
            static void M(AxAcmeGrid grid)
            {
                grid.ScrollBars = ScrollBarsSettings.flexBoth;
                string[] names = grid.Names;
                int[] scores = grid.Scores;
                grid.LoadData(names, ref scores);
                grid.AddItem("x");
                grid.AddItem("y", 2);
                grid.Configure();
                grid.Configure(caption: "hi");
                double total = grid.SumAll(1, 2.5, "3");
                grid.get_CellText(0, 1);
                grid[0, 1] = "cell";
                int secret = grid.SecretMode;
                int hidden = grid.HiddenMethod();
                GridHelper helper = grid.GetHelper();
                helper.Title = "t";
                int computed = helper.Compute(3);
                grid.Helper = helper;
                grid.set_HelperRef(helper);
                foreach (var item in grid) { }
                grid.BeforeEdit += (int row, ref bool cancel,
                    EditMode mode) => { cancel = mode == EditMode.emEdit; };
                grid.DataLoaded += (string[] loaded) => { };
                bool pages = grid.HasOcxPropertyPages;
                grid.AmbientUserMode = false;
                grid.AmbientBackColor = unchecked((int)0x80000005);
                grid.NotifyAmbientPropertyChange();
                object? late = grid.CallMember("SecretMode",
                    System.Array.Empty<object?>());
                grid.SetMember("Rows", 10);
                object? byId = grid.GetMemberByDispId(13);
                byte[]? blob = grid.SaveOcxBlob();
                var range = new CellRange { Row = 1, Col = 2 };
                int limit = Constants.MaxRowsLimit;
                int both = Constants.flexBoth;
                System.DateTime start = Constants.StartDate;
            }
        }
        """;
    var code = usage + AxWrapperGenerator.GenerateLibrary(library);
    var refDir = VbCompiler.FindWindowsDesktopRefDir();
    Assert(refDir is not null, "WindowsDesktop ref pack found");
    var references = new List<Microsoft.CodeAnalysis.MetadataReference>();
    foreach (var path in ((string)AppContext.GetData(
                 "TRUSTED_PLATFORM_ASSEMBLIES")!)
             .Split(Path.PathSeparator))
        references.Add(Microsoft.CodeAnalysis.MetadataReference
            .CreateFromFile(path));
    foreach (var dll in Directory.GetFiles(refDir!, "*.dll"))
        references.Add(Microsoft.CodeAnalysis.MetadataReference
            .CreateFromFile(dll));
    foreach (var name in new[] { "VB7.WinForms.dll",
                                 "VB7.Runtime.dll" })
    {
        var path = Path.Combine(AppContext.BaseDirectory, name);
        Assert(File.Exists(path), name + " next to IdeCheck");
        references.Add(Microsoft.CodeAnalysis.MetadataReference
            .CreateFromFile(path));
    }
    var compilation = Microsoft.CodeAnalysis.CSharp
        .CSharpCompilation.Create("RichOcxWrapper",
            new[] { Microsoft.CodeAnalysis.CSharp
                .CSharpSyntaxTree.ParseText(code) },
            references,
            new Microsoft.CodeAnalysis.CSharp
                .CSharpCompilationOptions(
                    Microsoft.CodeAnalysis.OutputKind
                        .DynamicallyLinkedLibrary));
    using var stream = new MemoryStream();
    var result = compilation.Emit(stream);
    var errors = result.Diagnostics
        .Where(d => d.Severity ==
            Microsoft.CodeAnalysis.DiagnosticSeverity.Error)
        .Select(d => d.ToString()).ToList();
    Assert(result.Success && errors.Count == 0,
        "wrapper compiles: " + string.Join(" | ", errors.Take(5)));
});

Check("ocx full: frx bag round-trips every Variant type", () =>
{
    var bag = new FrxPropertyBag();
    bag.Set("Bool", FrxValue.OfBool(true));
    bag.Set("Short", FrxValue.OfShort(-5));
    bag.Set("Long", FrxValue.OfLong(123456));
    bag.Set("Byte", FrxValue.OfByte(200));
    bag.Set("Single", FrxValue.OfSingle(1.25f));
    bag.Set("Double", FrxValue.OfDouble(-2.5));
    bag.Set("Text", FrxValue.OfString("hello"));
    bag.Set("When", FrxValue.OfDate(new DateTime(2024, 3, 4, 5, 6, 7)));
    bag.Set("Money", FrxValue.OfCurrency(12.3456m));
    bag.Set("Dec", FrxValue.OfDecimal(123.456m));
    bag.Set("Color", FrxValue.OfColor(unchecked((int)0x80000005)));
    bag.Set("Mode", FrxValue.OfEnum(3, "ScrollBarsSettings"));
    bag.Set("Big", FrxValue.OfInt64(5000000000L));
    bag.Set("Empty", FrxValue.OfEmpty());
    bag.Set("Null", FrxValue.OfNull());
    bag.Set("Names", FrxValue.OfArray(AxVarType.String,
        new object?[] { "a", "b" }));
    bag.Set("Scores", FrxValue.OfArray(AxVarType.Long,
        new object?[] { 1, 2, 3 }));
    bag.Set("Picture", FrxValue.OfOpaque(
        new byte[] { 1, 2, 3, 4 }, "Picture"));
    var parsed = FrxPropertyBag.TryParse(bag.ToBytes());
    Assert(parsed is not null && parsed.Entries.Count == 18,
        "bag parses with all entries");
    Assert(Equals(parsed!.Find("Bool")!.Value, true) &&
           Equals(parsed.Find("Short")!.Value, (short)-5) &&
           Equals(parsed.Find("Text")!.Value, "hello") &&
           Equals(parsed.Find("When")!.Value,
               new DateTime(2024, 3, 4, 5, 6, 7)) &&
           Equals(parsed.Find("Money")!.Value, 12.3456m) &&
           Equals(parsed.Find("Dec")!.Value, 123.456m) &&
           Equals(parsed.Find("Big")!.Value, 5000000000L),
        "scalar values round-trip");
    var mode = parsed.Find("Mode")!;
    Assert(Equals(mode.Value, 3) &&
           mode.TypeName == "ScrollBarsSettings",
        "enum value + type name round-trip");
    var names = parsed.Find("Names")!;
    Assert(names.IsArray &&
           ((object?[])names.Value!).SequenceEqual(
               new object?[] { "a", "b" }),
        "string array round-trips");
    var picture = parsed.Find("Picture")!;
    Assert(((byte[])picture.Value!).SequenceEqual(
               new byte[] { 1, 2, 3, 4 }) &&
           picture.TypeName == "Picture",
        "picture blob round-trips");
    // VB7PB1 bags (previous format) still parse.
    using var ms = new MemoryStream();
    using (var writer = new BinaryWriter(ms,
               System.Text.Encoding.UTF8, leaveOpen: true))
    {
        writer.Write(System.Text.Encoding.ASCII.GetBytes("VB7PB1"));
        writer.Write((ushort)1);
        var nameBytes = System.Text.Encoding.UTF8.GetBytes("Rows");
        writer.Write((ushort)nameBytes.Length);
        writer.Write(nameBytes);
        writer.Write((ushort)AxVarType.Long);
        writer.Write(42);
    }
    var v1 = FrxPropertyBag.TryParse(ms.ToArray());
    Assert(v1 is not null &&
           Equals(v1.Find("Rows")!.Value, 42),
        "VB7PB1 bag still parses");
});

Check("ocx full: frx bridge keeps font block/enum/date/blob", () =>
{
    var library = RichOcxLibrary();
    var grid = new FrmControl("AcmeGridLib.AcmeGrid", "grid1");
    grid.SetProperty("Rows", FrmValue.Number.Of(9));
    grid.SetProperty("ScrollBars", FrmValue.Number.Of(3));
    grid.Properties.Add(new FrmProperty("Font")
    {
        SubProperties = new List<FrmProperty>
        {
            new("Name", new FrmValue.String("Arial")),
            new("Size", FrmValue.Number.Of(10)),
            new("Bold", FrmValue.Number.OfBool(true)),
        },
    });
    grid.SetProperty("Picture",
        new FrmValue.FrxReference("Form1.frx", "0000"));
    var bag = FrxPropertyBag.FromControl(grid, library.Classes[0],
        _ => new byte[] { 9, 8, 7 });
    Assert(bag.Find("ScrollBars")!.TypeName ==
               "ScrollBarsSettings",
        "enum design value keeps enum name");
    Assert(bag.Find("Font") is not null &&
           bag.Find("Picture") is not null,
        "font block + picture blob captured, not dropped");
    var restored = new FrmControl("AcmeGridLib.AcmeGrid", "grid1");
    FrxPropertyBag.TryParse(bag.ToBytes())!
        .ApplyToControl(restored);
    Assert(restored.GetInt("Rows") == 9 &&
           restored.GetInt("ScrollBars") == 3,
        "scalars restore");
    var font = restored.GetProperty("Font");
    Assert(font is { IsBlock: true } &&
           font.GetSubString("Name") == "Arial",
        "font BeginProperty block restores");
});



// ---- Typelib helper crash: GetNames SAFEARRAY marshaling ----------
// Farpoint Spread FPSPRU80 (2026-12-13): the win-x86 helper died
// with Internal CLR error 0x80131506 in
// MngdSafeArrayMarshaler.ConvertContentsToManaged under
// ITypeInfo.GetNames <- ReadEnum. GetNames fills a caller-allocated
// BSTR* array; declaring [Out] IntPtr[] made COM marshaling treat
// it as a SAFEARRAY. These checks pin the interop declarations and
// struct layouts, drive the BSTR-buffer reader with a synthetic
// buffer, and prove per-item isolation in model building.

Check("typelib interop: GetNames is BSTR* buffer, no SAFEARRAY anywhere", () =>
{
    var reader = typeof(AxTypeLibReaderInProcess);
    foreach (var nestedName in new[] { "ITypeLib", "ITypeInfo" })
    {
        var iface = reader.GetNestedType(nestedName,
            System.Reflection.BindingFlags.NonPublic);
        Assert(iface is not null, nestedName + " exists");
        foreach (var method in iface!.GetMethods())
        foreach (var param in method.GetParameters())
        {
            Assert(!param.ParameterType.IsArray,
                $"{nestedName}.{method.Name} parameter " +
                $"{param.Name} is not a marshaled array " +
                "(COM default array marshaling is SAFEARRAY)");
            var marshalAs = param.GetCustomAttributes(
                    typeof(System.Runtime.InteropServices
                        .MarshalAsAttribute), false)
                .Cast<System.Runtime.InteropServices
                    .MarshalAsAttribute>()
                .FirstOrDefault();
            Assert(marshalAs?.Value !=
                System.Runtime.InteropServices.UnmanagedType
                    .SafeArray,
                $"{nestedName}.{method.Name} has no SafeArray");
        }
    }
    var getNames = reader.GetNestedType("ITypeInfo",
        System.Reflection.BindingFlags.NonPublic)!
        .GetMethod("GetNames")!;
    Assert(getNames.GetParameters()[1].ParameterType ==
           typeof(IntPtr),
        "GetNames rgBstrNames is a bare BSTR* IntPtr buffer");
});

Check("typelib interop: native struct layouts (USHORT flags, VARIANT)", () =>
{
    var reader = typeof(AxTypeLibReaderInProcess);
    Type Nested(string name) => reader.GetNestedType(name,
        System.Reflection.BindingFlags.NonPublic)!;
    int SizeOf(Type t) =>
        System.Runtime.InteropServices.Marshal.SizeOf(t);
    int OffsetOf(Type t, string field) =>
        System.Runtime.InteropServices.Marshal
            .OffsetOf(t, field).ToInt32();

    // wParamFlags/wFuncFlags/wVarFlags are USHORT in the native
    // structs; int fields would fold padding garbage into flags.
    foreach (var (type, field) in new[]
             {
                 ("ParamDesc", "ParamFlagsValue"),
                 ("FuncDesc", "FuncFlagsValue"),
                 ("VarDesc", "VarFlagsValue"),
             })
        Assert(Nested(type).GetField(field)!.FieldType ==
               typeof(ushort), $"{type}.{field} is ushort");

    Assert(SizeOf(Nested("VariantStruct")) == 16,
        "VARIANT is 16 bytes");
    if (IntPtr.Size == 8)
    {
        Assert(SizeOf(Nested("ParamDesc")) == 16 &&
               OffsetOf(Nested("ParamDesc"),
                   "ParamFlagsValue") == 8, "PARAMDESC x64");
        Assert(SizeOf(Nested("ElemDesc")) == 32, "ELEMDESC x64");
        Assert(SizeOf(Nested("TypeDesc")) == 16, "TYPEDESC x64");
        Assert(OffsetOf(Nested("FuncDesc"), "FuncFlagsValue") ==
               80 && SizeOf(Nested("FuncDesc")) == 88,
            "FUNCDESC x64");
        Assert(OffsetOf(Nested("VarDesc"), "VarFlagsValue") ==
               56 && OffsetOf(Nested("VarDesc"), "VarKind") == 60 &&
               SizeOf(Nested("VarDesc")) == 64, "VARDESC x64");
        Assert(SizeOf(Nested("TypeAttr")) == 96 &&
               OffsetOf(Nested("TypeAttr"), "AliasTypeDesc") == 64,
            "TYPEATTR x64");
    }
    else
    {
        Assert(SizeOf(Nested("ParamDesc")) == 8 &&
               OffsetOf(Nested("ParamDesc"),
                   "ParamFlagsValue") == 4, "PARAMDESC x86");
        Assert(SizeOf(Nested("ElemDesc")) == 16, "ELEMDESC x86");
        Assert(SizeOf(Nested("TypeDesc")) == 8, "TYPEDESC x86");
        Assert(OffsetOf(Nested("VarDesc"), "VarFlagsValue") ==
               28 && OffsetOf(Nested("VarDesc"), "VarKind") == 32 &&
               SizeOf(Nested("VarDesc")) == 36, "VARDESC x86");
        Assert(SizeOf(Nested("TypeAttr")) == 76,
            "TYPEATTR x86");
    }
});

Check("typelib GetNames buffer: BSTR array read + count clamped", () =>
{
    // Synthetic BSTR: int32 byte-length prefix, UTF-16 chars, NUL.
    IntPtr FakeBstr(string text)
    {
        var bytes = System.Text.Encoding.Unicode.GetBytes(text);
        var ptr = System.Runtime.InteropServices.Marshal
            .AllocHGlobal(4 + bytes.Length + 2);
        System.Runtime.InteropServices.Marshal.WriteInt32(
            ptr, bytes.Length);
        System.Runtime.InteropServices.Marshal.Copy(
            bytes, 0, ptr + 4, bytes.Length);
        System.Runtime.InteropServices.Marshal.WriteInt16(
            ptr + 4 + bytes.Length, 0);
        return ptr + 4;
    }
    var buffer = System.Runtime.InteropServices.Marshal
        .AllocHGlobal(4 * IntPtr.Size);
    var allocated = new List<IntPtr>();
    try
    {
        var entries = new[] { "fpSpread", null, "Col", "extra" };
        for (var i = 0; i < entries.Length; i++)
        {
            var bstr = entries[i] is null
                ? IntPtr.Zero : FakeBstr(entries[i]!);
            if (bstr != IntPtr.Zero) allocated.Add(bstr - 4);
            System.Runtime.InteropServices.Marshal.WriteIntPtr(
                buffer, i * IntPtr.Size, bstr);
        }
        var names = AxTypeLibReaderInProcess.ReadNamesBuffer(
            buffer, count: 3, capacity: 4, freeBstrs: false);
        Assert(names.SequenceEqual(
                new[] { "fpSpread", "", "Col" }),
            "names read from BSTR* buffer, null slot is empty");
        Assert(AxTypeLibReaderInProcess.ReadNamesBuffer(
                buffer, count: 99, capacity: 4,
                freeBstrs: false).Count == 4,
            "bogus oversized count clamped to capacity");
        Assert(AxTypeLibReaderInProcess.ReadNamesBuffer(
                buffer, count: -5, capacity: 4,
                freeBstrs: false).Count == 0,
            "negative count yields no names");
    }
    finally
    {
        foreach (var ptr in allocated)
            System.Runtime.InteropServices.Marshal.FreeHGlobal(ptr);
        System.Runtime.InteropServices.Marshal.FreeHGlobal(buffer);
    }
});

Check("typelib model isolation: bad enum member skipped, rest kept", () =>
{
    // Enum-heavy fixture shape (Farpoint has huge enums): one
    // member throws, values above int.MaxValue wrap instead of
    // overflowing, the rest of the model survives.
    var diagnostics = new List<string>();
    var raw = new (string Name, Func<object?> Value)[]
    {
        ("ScrollBarsNone", () => 0),
        ("ScrollBarsBoth", () => 3u),
        ("Broken", () => throw new InvalidDataException("bad var")),
        ("BigFlag", () => uint.MaxValue),
        ("WideFlag", () => 0x1_0000_0001L),
        ("AfterBroken", () => 7),
    };
    var members = new List<AxEnumMember>();
    foreach (var (name, value) in raw)
    {
        var member = AxTypeLibReaderInProcess.TryItem(
            () => new AxEnumMember(name,
                AxTypeLibReaderInProcess.EnumMemberValue(value())),
            $"enum member {name}", diagnostics);
        if (member is not null) members.Add(member);
    }
    Assert(members.Count == 5 &&
           members[^1].Name == "AfterBroken" &&
           members[^1].Value == 7,
        "members after the broken one still modeled");
    Assert(members.Single(m => m.Name == "BigFlag").Value == -1,
        "VT_UI4 above int.MaxValue wraps, no OverflowException");
    Assert(members.Single(m => m.Name == "WideFlag").Value == 1,
        "VT_I8 enum value wraps to VB6 Long pattern");
    Assert(diagnostics.Count == 1 &&
           diagnostics[0].Contains("Broken"),
        "skipped member recorded in diagnostics");

    // VARIANT conversion corners: VT_I1, VT_DECIMAL, VT_BSTR null.
    Assert(AxTypeLibReaderInProcess.VariantToObject(
            new AxTypeLibReaderInProcess.VariantStruct
            {
                VarType = 16, SByteValue = -5,
            }) is sbyte sb && sb == -5, "VT_I1 converts");
    Assert(AxTypeLibReaderInProcess.VariantToObject(
            new AxTypeLibReaderInProcess.VariantStruct
            {
                VarType = 14, DecimalScale = 2, DecimalSign = 0,
                DecimalHi32 = 0, UInt64Value = 123,
            }) is decimal d && d == 1.23m, "VT_DECIMAL converts");
    Assert(AxTypeLibReaderInProcess.VariantToObject(
            new AxTypeLibReaderInProcess.VariantStruct
            {
                VarType = 8, Pointer = IntPtr.Zero,
            }) is null, "VT_BSTR null converts to null");
});



// ---- COM marshaling: no array parameters anywhere ----------------
// Farpoint fpSpread in the x86 IDE designer (2026-12-13, second
// crash of the day): Internal CLR error 0x80131506 in
// MngdSafeArrayMarshaler under VbAxHost IDispatch.GetIDsOfNames <-
// ResolveDispId <- FlushQueue <- AxHost.EndInit. The declaration
// took string[] + [Out] int[]; COM array parameters marshal as
// SAFEARRAY by default, but GetIDsOfNames takes LPOLESTR* +
// DISPID* C arrays. Same class as the ITypeInfo::GetNames helper
// crash fixed earlier — that fix only scanned the typelib
// interfaces. This scan covers EVERY COM declaration in the
// shipped assemblies (Compiler.Core, WinForms host, IDE.Core,
// Designer.Core, Runtime) at metadata level, so the WinForms
// assembly is checked headlessly without loading it: no array
// parameter and no SafeArray/LPArray MarshalAs on any
// [ComImport] interface method or P/Invoke, ever. Buffers are
// manual IntPtr via ComBuffers.

Check("COM interop scan: no array params on any COM declaration", () =>
{
    var offenders = new List<string>();
    var scanned = new List<string>();
    var comInterfaces = 0;
    foreach (var assemblyName in new[]
             {
                 "VB7.Compiler.Core.dll", "VB7.WinForms.dll",
                 "VB7.IDE.Core.dll", "VB7.Designer.Core.dll",
                 "VB7.Runtime.dll",
             })
    {
        var path = Path.Combine(AppContext.BaseDirectory,
            assemblyName);
        Assert(File.Exists(path),
            assemblyName + " beside IdeCheck for the scan");
        using var stream = File.OpenRead(path);
        using var pe = new System.Reflection.PortableExecutable
            .PEReader(stream);
        var reader = System.Reflection.Metadata
            .PEReaderExtensions.GetMetadataReader(pe);
        var provider = new SignatureNameProvider(reader);

        void ScanMethod(string owner,
            System.Reflection.Metadata.MethodDefinitionHandle h)
        {
            var method = reader.GetMethodDefinition(h);
            var name = reader.GetString(method.Name);
            var signature = method.DecodeSignature(provider, null);
            scanned.Add(
                $"{assemblyName} {owner}.{name}(" +
                string.Join(",", signature.ParameterTypes) + ")");
            foreach (var paramType in signature.ParameterTypes)
                if (paramType.Contains("[]"))
                    offenders.Add(
                        $"{assemblyName} {owner}.{name}: array " +
                        $"parameter {paramType} (COM default array " +
                        "marshaling is SAFEARRAY; use an IntPtr " +
                        "buffer via ComBuffers)");
            foreach (var paramHandle in method.GetParameters())
            {
                var param = reader.GetParameter(paramHandle);
                // MarshalAs is a pseudo-custom-attribute: the
                // native type is the first byte of the parameter's
                // marshalling descriptor (CorNativeType).
                var descriptor = param.GetMarshallingDescriptor();
                if (descriptor.IsNil) continue;
                var blob = reader.GetBlobBytes(descriptor);
                if (blob.Length == 0) continue;
                if (blob[0] is 0x1d or 0x2a) // SAFEARRAY, LPARRAY
                    offenders.Add(
                        $"{assemblyName} {owner}.{name}: " +
                        $"MarshalAs native type 0x{blob[0]:X2} " +
                        "on a COM parameter");
            }
        }

        foreach (var typeHandle in reader.TypeDefinitions)
        {
            var type = reader.GetTypeDefinition(typeHandle);
            var typeName = reader.GetString(type.Name);
            // [ComImport] is a pseudo-custom-attribute: it is the
            // tdImport type flag, not a stored custom attribute.
            var isComImport = (type.Attributes &
                System.Reflection.TypeAttributes.Import) != 0;
            if (isComImport) comInterfaces++;
            foreach (var methodHandle in type.GetMethods())
            {
                var method = reader.GetMethodDefinition(methodHandle);
                var isPInvoke = (method.Attributes &
                    System.Reflection.MethodAttributes.PinvokeImpl) != 0;
                if (isComImport || isPInvoke)
                    ScanMethod(typeName, methodHandle);
            }
        }
    }
    Assert(comInterfaces >= 10,
        $"scan actually saw COM interfaces ({comInterfaces}, " +
        $"scanned {scanned.Count}: " +
        string.Join(" | ", scanned.Take(5)) + ")");
    Assert(offenders.Count == 0,
        "no SAFEARRAY-class declarations: " +
        string.Join("; ", offenders));
    // The exact declarations behind both 2026-12-13 crashes and
    // their siblings must be in the scanned set, buffer-shaped.
    foreach (var expected in new[]
             {
                 "IDispatch.GetIDsOfNames",
                 "ITypeInfo.GetNames",
                 "IEnumConnectionPoints.Next",
                 "IStream.Read", "IStream.Write",
                 "IEnumVariant.Next",
                 // Site-contract sinks (2026-12-14): scalar /
                 // IntPtr parameters only, like everything else.
                 "IPropertyNotifySink.OnChanged",
                 "IPropertyNotifySink.OnRequestEdit",
                 "IAdviseSink.OnDataChange",
                 "IAdviseSink.OnViewChange",
                 "IAdviseSink.OnRename",
                 "IAdviseSink.OnSave",
                 "IAdviseSink.OnClose",
                 "IOleControl.OnAmbientPropertyChange",
                 "IOleControl.FreezeEvents",
             })
        Assert(scanned.Any(line => line.Contains(expected)),
            "scanned " + expected);
    Assert(scanned.Any(line =>
            line.Contains("IDispatch.GetIDsOfNames") &&
            line.Contains("IntPtr,Int32,Int32,IntPtr")),
        "GetIDsOfNames is LPOLESTR* + DISPID* IntPtr buffers");
});

Check("ComBuffers: name/dispid/pointer/byte buffer round-trips", () =>
{
    var names = ComBuffers.AllocNameArray(
        new[] { "fpSpread", "", "컬럼" }, out var strings);
    try
    {
        Assert(ComBuffers.ReadNameArray(names, 3)
                .SequenceEqual(new[] { "fpSpread", "", "컬럼" }),
            "LPOLESTR* name array round-trips (incl. empty/unicode)");
    }
    finally { ComBuffers.FreeNameArray(names, strings); }

    var ids = ComBuffers.AllocInt32Buffer(2);
    try
    {
        Assert(ComBuffers.ReadInt32Buffer(ids, 2)
                .SequenceEqual(new[] { 0, 0 }),
            "DISPID buffer starts zero-filled");
        System.Runtime.InteropServices.Marshal.WriteInt32(
            ids, 0, -525);
        System.Runtime.InteropServices.Marshal.WriteInt32(
            ids, 4, 42);
        Assert(ComBuffers.ReadInt32Buffer(ids, 2)
                .SequenceEqual(new[] { -525, 42 }),
            "DISPID buffer read-back");
    }
    finally
    {
        System.Runtime.InteropServices.Marshal.FreeHGlobal(ids);
    }

    var pointers = ComBuffers.AllocPointerBuffer(2);
    try
    {
        System.Runtime.InteropServices.Marshal.WriteIntPtr(
            pointers, 0, new IntPtr(1234));
        Assert(ComBuffers.ReadPointerBuffer(pointers, 99, 2)
                .SequenceEqual(new[] { new IntPtr(1234),
                    IntPtr.Zero }),
            "pointer buffer: bogus fetched count clamped, " +
            "unfilled slot is zero");
        Assert(ComBuffers.ReadPointerBuffer(pointers, -1, 2)
                .Length == 0,
            "negative fetched count reads nothing");
    }
    finally
    {
        System.Runtime.InteropServices.Marshal.FreeHGlobal(pointers);
    }

    var bytes = ComBuffers.AllocByteBuffer(
        new byte[] { 1, 2, 3, 255 });
    try
    {
        Assert(ComBuffers.ReadByteBuffer(bytes, 4)
                .SequenceEqual(new byte[] { 1, 2, 3, 255 }),
            "IStream pv byte buffer round-trips");
        Assert(ComBuffers.ReadByteBuffer(bytes, -3).Length == 0,
            "negative byte count reads nothing");
    }
    finally
    {
        System.Runtime.InteropServices.Marshal.FreeHGlobal(bytes);
    }
});

// 2026-12-14 user test: fpSpread hosted for real in the x86 IDE,
// then activation "failed" — Height was forwarded to the OCX via
// IDispatch and DISP_E_UNKNOWNNAME was treated as fatal. Height &
// friends are container extender properties (VB6/VS provide them;
// the OCX has no such member). Routing table + unknown-member
// classification are pure logic, headless-tested here; designer/
// codegen/host all consult AxExtender.
Check("ocx extender: routing table + unknown-member skip", () =>
{
    foreach (var name in new[]
             {
                 "Height", "Width", "Left", "Top", "Visible",
                 "Enabled", "TabIndex", "TabStop", "Tag", "Name",
                 "Index", "Container", "Parent", "ToolTipText",
                 "HelpContextID", "WhatsThisHelpID", "DragMode",
                 "Dock", "Anchor",
             })
    {
        // Extender wins even when the type library declares a
        // stock property of the same name (fpSpread Height).
        Assert(AxExtender.Route(name, inTypeLib: true) ==
               AxPropertyRoute.Host, name + " routes to host");
        Assert(AxExtender.Route(name, inTypeLib: false) ==
               AxPropertyRoute.Host, name + " routes to host (no TL)");
        Assert(AxWrapperGenerator.IsExtenderMember(name),
            name + " not regenerated as dispatch member");
    }
    foreach (var name in new[]
             { "BackColor", "ForeColor", "MousePointer", "Caption" })
        Assert(AxExtender.Route(name, inTypeLib: false) ==
               AxPropertyRoute.HostAndOcxTry,
            name + " host + try-forward");
    Assert(AxExtender.Route("MaxCols", inTypeLib: true) ==
           AxPropertyRoute.Ocx, "real TL member dispatches");
    Assert(AxExtender.Route("FutureProperty", inTypeLib: false) ==
           AxPropertyRoute.LateBoundTry,
        "unknown property is late-bound try, log+skip on missing");
    foreach (var name in new[]
             { "_ExtentX", "_ExtentY", "_Version", "_StockProps",
               "VB7Dock", "VB7Anchors" })
        Assert(AxExtender.Route(name, inTypeLib: false) ==
               AxPropertyRoute.Skip, name + " persistence skipped");
    // Unknown-member failures are skippable, others are not.
    Assert(AxExtender.IsUnknownMemberFailure(
        unchecked((int)0x80020006), null), "DISP_E_UNKNOWNNAME");
    Assert(AxExtender.IsUnknownMemberFailure(
        unchecked((int)0x80020003), null), "DISP_E_MEMBERNOTFOUND");
    Assert(AxExtender.IsUnknownMemberFailure(null,
        "FPUSpreadADO.fpSpread has no member 'Height' " +
        "(GetIDsOfNames HRESULT 0x80020006; VB6 error 438)"),
        "fpSpread Height message classified skippable");
    Assert(!AxExtender.IsUnknownMemberFailure(
        unchecked((int)0x80040112), "CLASS_E_NOTLICENSED"),
        "license failure is NOT skipped");
    Assert(!AxExtender.IsUnknownMemberFailure(null,
        "some other failure"), "generic failure not skipped");
    // A type library that declares stock Height/Container still
    // gets no dispatch facade for them; MaxCols does.
    var library = new AxTypeLibrary(
        "FPSpreadADO", Guid.NewGuid(), "8.0", "FPSPRU80.ocx",
        AxBitness.X86,
        new[]
        {
            new AxCoClass("fpSpread", Guid.NewGuid(),
                ProgId: "FPSpreadADO.fpSpread",
                Properties: new[]
                {
                    new AxProperty("Height", -1, AxType.Long),
                    new AxProperty("Container", -2,
                        new AxType(AxVarType.Dispatch, "Container")),
                    new AxProperty("MaxCols", 1, AxType.Long),
                }),
        });
    var wrapper = AxWrapperGenerator.Generate(
        library, library.Classes[0]);
    Assert(wrapper.Contains("public int MaxCols"),
        "real member generated");
    Assert(!wrapper.Contains("\"Height\"") &&
           !wrapper.Contains("\"Container\""),
        "extender members never dispatched in facade");
});

// ---- OCX site contract: ambient / notify / freeze (2026-12-14) -----
// VbAxSiteContract is pure (no WinForms/COM signatures), so it
// loads from VB7.WinForms.dll on Linux and runs headlessly; the
// COM half (advise, FreezeEvents, design site) is Windows-only
// and pinned here at metadata level instead.

Check("ocx site contract: ambient dispids, defaults, locale",
    () =>
{
    var path = Path.Combine(AppContext.BaseDirectory,
        "VB7.WinForms.dll");
    Assert(File.Exists(path), "VB7.WinForms.dll beside IdeCheck");
    var assembly = System.Reflection.Assembly.LoadFrom(path);
    var contract = assembly.GetType("VB7.WinForms.VbAxSiteContract");
    Assert(contract is not null, "VbAxSiteContract present");
    int Const(string name) => (int)contract!
        .GetField(name)!.GetRawConstantValue()!;
    bool BoolConst(string name) => (bool)contract!
        .GetField(name)!.GetRawConstantValue()!;
    // olectl.h DISPID_AMBIENT_* (the old host table had
    // MessageReflect/ScaleUnits/TextAlign/SupportsMnemonics
    // shifted by the missing UIDead/ShowGrabHandles entries).
    Assert(Const("AmbientBackColor") == -701 &&
           Const("AmbientDisplayName") == -702 &&
           Const("AmbientFont") == -703 &&
           Const("AmbientForeColor") == -704 &&
           Const("AmbientLocaleId") == -705 &&
           Const("AmbientMessageReflect") == -706 &&
           Const("AmbientScaleUnits") == -707 &&
           Const("AmbientTextAlign") == -708 &&
           Const("AmbientUserMode") == -709 &&
           Const("AmbientUiDead") == -710 &&
           Const("AmbientShowGrabHandles") == -711 &&
           Const("AmbientShowHatching") == -712 &&
           Const("AmbientDisplayAsDefault") == -713 &&
           Const("AmbientSupportsMnemonics") == -714 &&
           Const("AmbientAutoClip") == -715 &&
           Const("AmbientAppearance") == -716 &&
           Const("AmbientCodePage") == -725 &&
           Const("DispIdUnknown") == -1,
        "ambient dispid table matches olectl.h");
    Assert(BoolConst("DefaultUserMode") &&
           BoolConst("DefaultSupportsMnemonics") &&
           BoolConst("DefaultMessageReflect") &&
           BoolConst("DefaultAutoClip") &&
           !BoolConst("DefaultUiDead") &&
           !BoolConst("DefaultShowGrabHandles") &&
           !BoolConst("DefaultShowHatching") &&
           !BoolConst("DefaultDisplayAsDefault"),
        "ambient defaults: VB6 container values");
    var resolve = contract!.GetMethod("ResolveLocaleId")!;
    Assert((int)resolve.Invoke(null, new object[] { 0, 0x0412 })!
               == 0x0412,
        "locale unset -> current culture (ko-KR 0x0412)");
    Assert((int)resolve.Invoke(null,
               new object[] { 0x0409, 0x0412 })! == 0x0409,
        "explicit locale wins over current culture");
    var dispIds = contract.GetMethod("ParentAmbientDispIds")!;
    Assert(((int[])dispIds.Invoke(null,
                new object[] { true, true, true })!)
               .SequenceEqual(new[] { -701, -704, -703 }),
        "parent sync notifies Back/Fore/Font");
    Assert(((int[])dispIds.Invoke(null,
                new object[] { false, true, false })!)
               .SequenceEqual(new[] { -704 }),
        "parent fore-color change notifies only ForeColor");
    Assert(((int[])dispIds.Invoke(null,
                new object[] { false, false, false })!).Length == 0,
        "no parent change, no ambient notify");
});

Check("ocx site contract: notify dispatch + advise + freeze pairing",
    () =>
{
    var assembly = System.Reflection.Assembly.LoadFrom(
        Path.Combine(AppContext.BaseDirectory,
            "VB7.WinForms.dll"));
    var contract = assembly.GetType("VB7.WinForms.VbAxSiteContract")!;
    var decide = contract.GetMethod("DecideNotify")!;
    string Decide(int freeze, int suppress, bool inDispatch) =>
        decide.Invoke(null,
            new object[] { freeze, suppress, inDispatch })!
            .ToString()!;
    Assert(Decide(0, 0, false) == "Raise",
        "live notification raises OcxPropertyChanged");
    Assert(Decide(1, 0, false) == "SuppressFrozen",
        "frozen (property page/verb) suppresses dispatch");
    Assert(Decide(0, 1, false) == "SuppressReentrant",
        "design-time apply suppresses dispatch");
    Assert(Decide(0, 0, true) == "SuppressReentrant",
        "reentrant OnChanged (from a get) suppressed");
    Assert(Decide(2, 1, true) == "SuppressReentrant",
        "reentrancy wins over freeze");

    var advise = contract.GetMethod(
        "AdviseMeansPropertyChanged")!;
    var kindType = contract.GetNestedType("AdviseKind")!;
    bool Means(string kind) => (bool)advise.Invoke(null,
        new[] { Enum.Parse(kindType, kind) })!;
    Assert(Means("DataChange") && Means("Save"),
        "IAdviseSink data/save mean property changed");
    Assert(!Means("ViewChange") && !Means("Rename") &&
           !Means("Close"),
        "view/rename/close never dirty the document");

    // Freeze pairing: COM only on 0->1 and 1->0; underflow
    // reported, depth pinned at 0.
    var counterType = contract.GetNestedType("FreezeCounter")!;
    var counter = Activator.CreateInstance(counterType)!;
    bool Freeze() => (bool)counterType.GetMethod("Freeze")!
        .Invoke(counter, null)!;
    bool Unfreeze() => (bool)counterType.GetMethod("Unfreeze")!
        .Invoke(counter, null)!;
    int Depth() => (int)counterType.GetProperty("Depth")!
        .GetValue(counter)!;
    Assert(Depth() == 0 && Freeze() && Depth() == 1,
        "first freeze calls COM");
    Assert(!Freeze() && Depth() == 2,
        "nested freeze does not re-call COM");
    Assert(!Unfreeze() && Depth() == 1,
        "inner unfreeze does not call COM");
    Assert(Unfreeze() && Depth() == 0,
        "outer unfreeze calls COM");
    var args = new object?[] { null };
    Assert(!(bool)counterType.GetMethod("TryUnfreeze")!
               .Invoke(counter, args)! &&
           args[0] is false && Depth() == 0,
        "unfreeze underflow: reported, no COM, depth stays 0");
    Assert(Freeze() && Unfreeze() && Depth() == 0,
        "counter reusable after underflow");
});

Check("ocx site contract: host surface present in metadata", () =>
{
    // VB7.WinForms cannot load VbAxHost on Linux (AxHost base),
    // so pin the new host surface at metadata level: ambient
    // properties, notify event, freeze scope, sink interfaces.
    var path = Path.Combine(AppContext.BaseDirectory,
        "VB7.WinForms.dll");
    using var stream = File.OpenRead(path);
    using var pe = new System.Reflection.PortableExecutable
        .PEReader(stream);
    var reader = System.Reflection.Metadata.PEReaderExtensions
        .GetMetadataReader(pe);
    var members = new HashSet<string>();
    var constants = new Dictionary<string, int>();
    foreach (var typeHandle in reader.TypeDefinitions)
    {
        var type = reader.GetTypeDefinition(typeHandle);
        var typeName = reader.GetString(type.Name);
        foreach (var methodHandle in type.GetMethods())
            members.Add(typeName + "." + reader.GetString(
                reader.GetMethodDefinition(methodHandle).Name));
        foreach (var eventHandle in type.GetEvents())
            members.Add(typeName + "." + reader.GetString(
                reader.GetEventDefinition(eventHandle).Name));
        foreach (var fieldHandle in type.GetFields())
        {
            var field = reader.GetFieldDefinition(fieldHandle);
            var fieldName = reader.GetString(field.Name);
            members.Add(typeName + "." + fieldName);
            if (typeName == "AmbientDispId" &&
                !field.GetDefaultValue().IsNil)
            {
                var constant = reader.GetConstant(
                    field.GetDefaultValue());
                constants[fieldName] = BitConverter.ToInt32(
                    reader.GetBlobBytes(constant.Value), 0);
            }
        }
    }
    foreach (var expected in new[]
             {
                 "VbAxHost.OcxPropertyChanged",
                 "VbAxHost.get_AmbientFont",
                 "VbAxHost.set_AmbientFont",
                 "VbAxHost.get_AmbientSupportsMnemonics",
                 "VbAxHost.get_AmbientMessageReflect",
                 "VbAxHost.FreezeOcxEventScope",
                 "VbAxHost.SuppressOcxPropertyNotify",
                 "VbAxHost.get_OcxFreezeDepth",
                 "PropertyNotifySink.OnChanged",
                 "PropertyNotifySink.OnRequestEdit",
                 "AdviseSink.OnDataChange",
                 "AdviseSink.OnSave",
                 "VbAxDesignSite.get_DesignMode",
             })
        Assert(members.Contains(expected),
            "host surface has " + expected);
    Assert(constants.TryGetValue("MessageReflect", out var mr) &&
           mr == -706 &&
           constants.TryGetValue("SupportsMnemonics", out var sm) &&
           sm == -714 &&
           constants.TryGetValue("ScaleUnits", out var su) &&
           su == -707 &&
           constants.TryGetValue("TextAlign", out var ta) &&
           ta == -708 &&
           constants.TryGetValue("UserMode", out var um) &&
           um == -709,
        "AmbientDispId aliases carry corrected olectl.h values");
});

Console.WriteLine($"IdeCheck: {checks - failures}/{checks} passed");
return failures;

/// <summary>Fixture IRegisteredComSource for the registered-COM
/// stability checks: canned snapshot (or failure), optional gate
/// to hold a load in flight while a newer one / Close() wins.</summary>
sealed class FixtureComSource(
    Func<RegisteredComSnapshot> read,
    bool available = true,
    string? reason = null,
    ManualResetEventSlim? gate = null) : IRegisteredComSource
{
    public int ReadCount { get; private set; }
    public bool IsAvailable => available;
    public string? UnavailableReason => reason;

    public RegisteredComSnapshot Read()
    {
        ReadCount++;
        gate?.Wait();
        return read();
    }
}


/// <summary>Signature type-name provider for the COM marshaling
/// metadata scan: renders parameter types as names, arrays as
/// "T[]" so the scan can flag SAFEARRAY-class declarations in
/// assemblies that cannot load on Linux (VB7.WinForms).</summary>
sealed class SignatureNameProvider(
    System.Reflection.Metadata.MetadataReader reader)
    : System.Reflection.Metadata.ISignatureTypeProvider<string, object?>
{
    public string GetArrayType(string elementType,
        System.Reflection.Metadata.ArrayShape shape) =>
        elementType + "[]";
    public string GetByReferenceType(string elementType) =>
        elementType + "&";
    public string GetFunctionPointerType(
        System.Reflection.Metadata.MethodSignature<string> signature) =>
        "fnptr";
    public string GetGenericInstantiation(string genericType,
        System.Collections.Immutable.ImmutableArray<string>
            typeArguments) =>
        genericType + "<" + string.Join(",", typeArguments) + ">";
    public string GetGenericMethodParameter(object? genericContext,
        int index) => "!!" + index;
    public string GetGenericTypeParameter(object? genericContext,
        int index) => "!" + index;
    public string GetModifiedType(string modifier, string unmodifiedType,
        bool isRequired) => unmodifiedType;
    public string GetPinnedType(string elementType) => elementType;
    public string GetPointerType(string elementType) =>
        elementType + "*";
    public string GetPrimitiveType(
        System.Reflection.Metadata.PrimitiveTypeCode typeCode) =>
        typeCode.ToString();
    public string GetSZArrayType(string elementType) =>
        elementType + "[]";
    public string GetTypeFromDefinition(
        System.Reflection.Metadata.MetadataReader metadataReader,
        System.Reflection.Metadata.TypeDefinitionHandle handle,
        byte rawTypeKind) =>
        reader.GetString(reader.GetTypeDefinition(handle).Name);
    public string GetTypeFromReference(
        System.Reflection.Metadata.MetadataReader metadataReader,
        System.Reflection.Metadata.TypeReferenceHandle handle,
        byte rawTypeKind) =>
        reader.GetString(reader.GetTypeReference(handle).Name);
    public string GetTypeFromSpecification(
        System.Reflection.Metadata.MetadataReader metadataReader,
        object? genericContext,
        System.Reflection.Metadata.TypeSpecificationHandle handle,
        byte rawTypeKind) => "spec";
}
