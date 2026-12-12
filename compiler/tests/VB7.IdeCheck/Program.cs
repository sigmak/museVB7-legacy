using VB7.Compiler;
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

Console.WriteLine($"IdeCheck: {checks - failures}/{checks} passed");
return failures;
