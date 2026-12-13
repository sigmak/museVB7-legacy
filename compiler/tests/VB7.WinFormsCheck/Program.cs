using VB7.Compiler;

// Roadmap phase 3A acceptance check (headless; WinForms cannot run
// on Linux, so this verifies compile + generated code + .frm model):
//  1. .frm parse -> serialize -> re-parse round-trip on every sample
//     .frm plus a synthetic designer section (menus, nesting, control
//     arrays, BeginProperty Font, &H colors, doubled quotes, .frx).
//  2. Samples 01/03/04/08/10 compile to WinForms exe payloads;
//     generated C# contains event wiring + twips conversion.
//  3. A synthetic form using every mapped control compiles.
//  4. apphost patching embeds the dll name + GUI subsystem.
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

// ---- 1. .frm round-trip ----------------------------------------------
var frmFiles = Directory.GetFiles(examplesDir, "*.frm",
    SearchOption.AllDirectories).OrderBy(f => f).ToList();
foreach (var frmFile in frmFiles)
{
    var label = Path.GetRelativePath(examplesDir, frmFile);
    Check($"frm-roundtrip {label}", () =>
    {
        var source = File.ReadAllText(frmFile).Replace("\r\n", "\n");
        var doc = FrmParser.Parse(source);
        var serialized = FrmSerializer.Serialize(doc);
        var reparsed = FrmParser.Parse(serialized);
        Assert(DeepEqual(doc.Root, reparsed.Root), "tree differs after round-trip");
        Assert(reparsed.Code == doc.Code, "code section differs");
        // Samples are written in VB6 layout, so serialization should
        // reproduce the designer section almost byte-for-byte.
        var designerEnd = source.IndexOf("\nOption", StringComparison.Ordinal);
        if (designerEnd > 0)
        {
            var originalDesigner = source[..(designerEnd + 1)];
            var serializedDesigner = serialized[..(serialized.IndexOf(
                "\nOption", StringComparison.Ordinal) + 1)];
            Assert(serializedDesigner == originalDesigner,
                "designer text differs:\n--- original ---\n" + originalDesigner +
                "--- serialized ---\n" + serializedDesigner);
        }
    });
}

Check("frm-roundtrip synthetic (menus/nesting/array/font/frx)", () =>
{
    var doc = FrmParser.Parse(SyntheticFrm);
    Assert(doc.ObjectReferences.Count == 1, "Object= ref kept");
    Assert(doc.Root.GetString("Caption") == "Synthetic \"quoted\" form",
        "doubled quotes decoded");
    Assert(doc.Root.GetInt("BackColor") == unchecked((int)0x80000005),
        "&H80000005& is signed OLE system color");
    var frame = doc.FindControl("fraOptions")!;
    Assert(frame.Children.Count == 2, "frame children nested");
    var menu = doc.FindControl("mnuFile")!;
    Assert(menu.Children.Count == 3 && menu.Children[1].Children.Count == 1,
        "nested submenus");
    var arrayButtons = doc.AllControls()
        .Where(c => c.Name == "cmdDigit").ToList();
    Assert(arrayButtons.Count == 3 && arrayButtons[2].Index == 2,
        "control array indices");
    var font = doc.FindControl("lblTitle")!.GetProperty("Font")!;
    Assert(font.IsBlock && font.GetSubString("Name") == "MS Sans Serif" &&
           font.GetSubNumber("Size") == 12, "BeginProperty Font");
    var picture = doc.FindControl("picCanvas")!.GetProperty("Picture")!.Value;
    Assert(picture is FrmValue.FrxReference { File: "Synthetic.frx" },
        ".frx reference");
    Assert(doc.FindControl("chkGray")!.GetProperty("Enabled")!.Comment == "True",
        "trailing comment kept");

    var serialized = FrmSerializer.Serialize(doc);
    var reparsed = FrmParser.Parse(serialized);
    Assert(DeepEqual(doc.Root, reparsed.Root), "synthetic tree round-trip");
    Assert(reparsed.Code == doc.Code, "synthetic code round-trip");
    Assert(FrmSerializer.Serialize(reparsed) == serialized,
        "serialization is a fixed point");

    // Designer-style edit: set a property, position preserved.
    var label = reparsed.FindControl("lblTitle")!;
    var before = label.Properties.Select(p => p.Name).ToList();
    label.SetProperty("Caption", new FrmValue.String("Edited"));
    label.SetProperty("ToolTipText", new FrmValue.String("hint"));
    Assert(label.GetString("Caption") == "Edited", "edited caption");
    Assert(label.Properties.Take(before.Count).Select(p => p.Name)
        .SequenceEqual(before), "property order preserved on edit");
    var edited = FrmParser.Parse(FrmSerializer.Serialize(reparsed));
    Assert(edited.FindControl("lblTitle")!.GetString("ToolTipText") == "hint",
        "new property survives round-trip");
});

static bool DeepEqual(FrmControl a, FrmControl b)
{
    if (a.TypeName != b.TypeName || a.Name != b.Name) return false;
    if (a.Properties.Count != b.Properties.Count) return false;
    for (var i = 0; i < a.Properties.Count; i++)
        if (!PropertyEqual(a.Properties[i], b.Properties[i])) return false;
    if (a.Children.Count != b.Children.Count) return false;
    return a.Children.Zip(b.Children).All(pair => DeepEqual(pair.First, pair.Second));
}

static bool PropertyEqual(FrmProperty a, FrmProperty b)
{
    if (a.Name != b.Name || a.Comment != b.Comment) return false;
    if (a.IsBlock != b.IsBlock) return false;
    if (a.IsBlock)
        return a.SubProperties!.Count == b.SubProperties!.Count &&
               a.SubProperties.Zip(b.SubProperties)
                   .All(pair => PropertyEqual(pair.First, pair.Second));
    return Equals(a.Value, b.Value);
}

// ---- 2. sample WinForms compiles --------------------------------------
(string Dir, string[] ExpectInCSharp)[] samples =
{
    ("01-Calculator", new[]
    {
        "cmdAdd.Click += (s, e) => cmdAdd_Click();",
        "this.Load += (s, e) => Form_Load();",
        "ClientSize = new System.Drawing.Size(267, 200); // 4000x3000 twips / 15",
        "txtDisplay.Left = 120; // twips",
        "Application.Run(Form1.Default)",
    }),
    ("03-TodoList", new[]
    {
        "lstTasks.AddItem(txtNew.Text);",
        "lstTasks.ListIndex",
        "VB7.WinForms.VbListBox lstTasks",
    }),
    ("04-Clock", new[]
    {
        "Timer1.Tick += (s, e) => Timer1_Timer();",
        "Timer1.Interval = 1000;",
        "lblTime.Caption",
    }),
    ("08-ArraySort", new[] { "cmdSort.Click +=", "lblResult.Caption" }),
    ("10-FormNavigation", new[]
    {
        "Form2.Default.Show();",
        "VB7.WinForms.VbForms.Unload(this);",
        "Application.Run(Form1.Default)",
    }),
    // Remaining samples compile too (10/10 WinForms).
    ("02-Notepad", new[] { "txtMain.MultiLine = true;" }),
    ("05-FileCopy", new[] { "Application.Run(Form1.Default)" }),
    ("06-JsonReader", new[] { "Application.Run(Form1.Default)" }),
    ("07-HttpGet", new[] { "txtResult.MultiLine = true;" }),
    ("09-ErrorHandling", new[] { "Application.Run(Form1.Default)" }),
};

foreach (var (dir, expect) in samples)
{
    Check($"winforms-compile {dir}", () =>
    {
        var (inputs, assemblyName, startup) = LoadSample(dir);
        var result = VbCompiler.CompileProject(inputs, assemblyName,
            new CompileOptions(WinForms: true, StartupForm: startup));
        Assert(result.IsWinForms && result.Dll.Length > 0, "dll produced");
        foreach (var text in expect)
            Assert(result.GeneratedCSharp.Contains(text),
                $"generated C# should contain: {text}");
        Console.WriteLine($"     {assemblyName}.dll {result.Dll.Length:N0} bytes");
    });
}

(List<ModuleInput>, string, string) LoadSample(string dirName)
{
    var dir = Path.Combine(examplesDir, dirName);
    var vbp = Directory.GetFiles(dir, "*.vbp").Single();
    var inputs = new List<ModuleInput>();
    var assemblyName = dirName;
    var startup = "Form1";
    foreach (var rawLine in File.ReadAllLines(vbp))
    {
        var eq = rawLine.IndexOf('=');
        if (eq < 0) continue;
        var key = rawLine[..eq].Trim().ToLowerInvariant();
        var value = rawLine[(eq + 1)..].Trim().Trim('"');
        switch (key)
        {
            case "name": assemblyName = value; break;
            case "startup": startup = value; break;
            case "form":
                inputs.Add(new ModuleInput(
                    File.ReadAllText(Path.Combine(dir, value)),
                    Path.GetFileNameWithoutExtension(value), ModuleKind.Form));
                break;
            case "module":
            case "class":
            {
                var parts = value.Split(';');
                inputs.Add(new ModuleInput(
                    File.ReadAllText(Path.Combine(dir, parts[1].Trim())),
                    parts[0].Trim(),
                    key == "class" ? ModuleKind.Class : ModuleKind.Standard));
                break;
            }
        }
    }
    return (inputs, assemblyName, startup);
}

// ---- 3. synthetic all-controls form -----------------------------------
Check("winforms-compile synthetic all-controls", () =>
{
    var inputs = new List<ModuleInput>
    {
        new(SyntheticFrm, "frmSynthetic", ModuleKind.Form),
    };
    var result = VbCompiler.CompileProject(inputs, "Synthetic",
        new CompileOptions(WinForms: true, StartupForm: "frmSynthetic"));
    var cs = result.GeneratedCSharp;
    foreach (var text in new[]
    {
        "VB7.WinForms.VbMenuItem mnuFile",
        "__menuStrip.Items.Add(mnuFile);",
        "mnuFile.DropDownItems.Add(mnuExit);",
        "fraOptions.Controls.Add(optTwo);", // reverse z-order add
        "cmdDigit = new VB7.WinForms.VbButton[3];",
        "cmdDigit[0].Click += (s, e) => cmdDigit_Click(0);",
        "cmdDigit[2].Click += (s, e) => cmdDigit_Click(2);",
        "chkGray.Value = 2;",
        "AcceptButton = cmdOk;",
        "VB7.WinForms.VbDialogs.MsgBox(",
        "VB7.WinForms.VbDialogs.InputBox(",
        "VB7.WinForms.VbForms.LoadPicture(",
        "VB7.VB.RGB(255, 0, 0)",
        "cboChoice.get_List(0)",
        "lstPick.set_Selected(VB7.VB.CLng(0), true);",
        "gridData.DataSource =",
        "this.FormClosing += (s, e) =>",
        "short __cancel = 0;",
        "txtName.KeyPress += (s, e) => {",
        "short __keyAscii = (short)(e.KeyChar);",
    })
        Assert(cs.Contains(text), $"generated C# should contain: {text}");
    Console.WriteLine($"     Synthetic.dll {result.Dll.Length:N0} bytes");
});

Check("winforms unknown VB type errors; external OCX is placeholder", () =>
{
    string Source(string type) => $"""
        VERSION 5.00
        Begin VB.Form Form1
           Caption = "X"
           Begin {type} wdg
              Height = 300
              Left = 120
              Top = 120
              Width = 2000
           End
        End
        Option Explicit
        """;
    // Unknown VB./VB7. type: still a clear compile error.
    try
    {
        VbCompiler.CompileProject(
            new[] { new ModuleInput(Source("VB.Widget"), "Form1",
                ModuleKind.Form) },
            "Bad", new CompileOptions(WinForms: true,
                StartupForm: "Form1"));
        throw new InvalidOperationException("expected CompileException");
    }
    catch (CompileException ex)
    {
        Assert(ex.Message.Contains("VB.Widget"), ex.Message);
    }
    // External dotted type (real VB6 OCX control): compiles to the
    // labeled placeholder (AxHost hosting not implemented yet).
    var result = VbCompiler.CompileProject(
        new[] { new ModuleInput(Source("AcmeLib.Widget"), "Form1",
            ModuleKind.Form) },
        "OcxPlaceholder", new CompileOptions(WinForms: true,
            StartupForm: "Form1"));
    Assert(result.GeneratedCSharp.Contains("VbOcxPlaceholder wdg"),
        "external OCX type -> placeholder field");
    Assert(result.GeneratedCSharp.Contains(
               "OcxTypeName = \"AcmeLib.Widget\""),
        "placeholder carries the OCX type name");
});

Check("headless mode still compiles the synthetic form", () =>
{
    var result = VbCompiler.CompileProject(
        new[] { new ModuleInput(SyntheticFrm, "frmSynthetic", ModuleKind.Form) },
        "SyntheticHeadless");
    Assert(result.GeneratedCSharp.Contains("VB7.VBControl[] cmdDigit"),
        "headless control array field");
});

// ---- 4. apphost ---------------------------------------------------------
Check("apphost embeds dll name + GUI subsystem", () =>
{
    var exe = VbCompiler.CreateAppHost("Calculator.dll");
    var text = System.Text.Encoding.UTF8.GetString(exe);
    Assert(text.Contains("Calculator.dll\0"), "dll name embedded");
    var peOffset = BitConverter.ToInt32(exe, 0x3C);
    var subsystem = BitConverter.ToUInt16(exe, peOffset + 4 + 20 + 68);
    Assert(subsystem == 2, $"GUI subsystem (got {subsystem})");
    Console.WriteLine($"     apphost {exe.Length:N0} bytes");
    var runtime = new FileInfo(typeof(VB7.VB).Assembly.Location).Length;
    var winForms = new FileInfo(VbCompiler.FindWinFormsAssembly()!).Length;
    Console.WriteLine($"     VB7.Runtime.dll {runtime:N0} bytes, " +
                      $"VB7.WinForms.dll {winForms:N0} bytes");
});

Console.WriteLine(failures == 0
    ? $"WinFormsCheck: {checks}/{checks} passed"
    : $"WinFormsCheck: {checks - failures}/{checks} passed, {failures} failed");
return failures;

// Synthetic form exercising the whole phase-3A mapping. Kept as a
// raw string at the bottom so the checks above read cleanly.
partial class Program
{
    internal const string SyntheticFrm = """
        VERSION 5.00
        Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
        Begin VB.Form frmSynthetic
           BackColor       =   &H80000005&
           Caption         =   "Synthetic ""quoted"" form"
           ClientHeight    =   6000
           ClientLeft      =   0
           ClientTop       =   0
           ClientWidth     =   9000
           Begin VB.Menu mnuFile
              Caption         =   "&File"
              Begin VB.Menu mnuOpen
                 Caption         =   "&Open"
                 Shortcut        =   15
              End
              Begin VB.Menu mnuRecent
                 Caption         =   "Recent"
                 Begin VB.Menu mnuRecent1
                    Caption         =   "one.txt"
                    Checked         =   -1  'True
                 End
              End
              Begin VB.Menu mnuExit
                 Caption         =   "E&xit"
              End
           End
           Begin VB.Label lblTitle
              Alignment       =   2
              BackStyle       =   0
              Caption         =   "Title"
              BeginProperty Font
                 Name            =   "MS Sans Serif"
                 Size            =   12
                 Charset         =   0
                 Weight          =   700
                 Underline       =   0   'False
                 Italic          =   0   'False
                 Strikethrough   =   0   'False
              EndProperty
              Height          =   400
              Left            =   120
              Top             =   120
              Width           =   3000
           End
           Begin VB.TextBox txtName
              Height          =   300
              Left            =   120
              MaxLength       =   20
              PasswordChar    =   "*"
              Text            =   ""
              Top             =   600
              Width           =   3000
           End
           Begin VB.Frame fraOptions
              Caption         =   "Options"
              Height          =   1200
              Left            =   120
              Top             =   1080
              Width           =   3000
              Begin VB.OptionButton optOne
                 Caption         =   "One"
                 Height          =   300
                 Left            =   120
                 Top             =   300
                 Value           =   -1  'True
                 Width           =   1200
              End
              Begin VB.OptionButton optTwo
                 Caption         =   "Two"
                 Height          =   300
                 Left            =   120
                 Top             =   700
                 Width           =   1200
              End
           End
           Begin VB.CheckBox chkGray
              Caption         =   "Grayed"
              Enabled         =   -1  'True
              Height          =   300
              Left            =   120
              Top             =   2400
              Value           =   2
              Width           =   1500
           End
           Begin VB.ComboBox cboChoice
              Height          =   300
              Left            =   1800
              Style           =   2
              Top             =   2400
              Width           =   1500
           End
           Begin VB.ListBox lstPick
              Height          =   900
              Left            =   3600
              MultiSelect     =   2
              Sorted          =   -1  'True
              Top             =   120
              Width           =   2000
           End
           Begin VB.CommandButton cmdDigit
              Caption         =   "0"
              Height          =   300
              Index           =   0
              Left            =   3600
              Top             =   1200
              Width           =   400
           End
           Begin VB.CommandButton cmdDigit
              Caption         =   "1"
              Height          =   300
              Index           =   1
              Left            =   4080
              Top             =   1200
              Width           =   400
           End
           Begin VB.CommandButton cmdDigit
              Caption         =   "2"
              Height          =   300
              Index           =   2
              Left            =   4560
              Top             =   1200
              Width           =   400
           End
           Begin VB.CommandButton cmdOk
              Caption         =   "OK"
              Default         =   -1  'True
              Height          =   400
              Left            =   3600
              Top             =   1800
              Width           =   1000
           End
           Begin VB.PictureBox picCanvas
              Height          =   1500
              Left            =   5880
              Picture         =   "Synthetic.frx":0000
              Top             =   120
              Width           =   3000
              Begin VB.Shape shpBox
                 FillColor       =   &H000000FF&
                 FillStyle       =   0
                 Height          =   600
                 Left            =   120
                 Shape           =   2
                 Top            =   120
                 Width           =   900
              End
              Begin VB.Line linDiag
                 BorderColor     =   &H00FF0000&
                 X1              =   120
                 X2              =   2400
                 Y1              =   120
                 Y2              =   1200
              End
           End
           Begin VB.HScrollBar hsbLevel
              Height          =   300
              LargeChange     =   10
              Left            =   5880
              Max             =   100
              Min             =   0
              SmallChange     =   1
              Top             =   1800
              Value           =   25
              Width           =   3000
           End
           Begin VB.VScrollBar vsbLevel
              Height          =   1500
              Left            =   8520
              Max             =   50
              Top             =   120
              Width           =   300
           End
           Begin MSDataGridLib.DataGrid gridData
              Caption         =   "Data"
              Height          =   1200
              Left            =   120
              Top             =   3000
              Width           =   4500
           End
           Begin VB.Image imgLogo
              Height          =   600
              Left            =   5880
              Stretch         =   -1  'True
              Top             =   2400
              Width           =   1200
           End
           Begin VB.Timer tmrTick
              Enabled         =   0   'False
              Interval        =   500
              Left            =   8400
              Top             =   5400
           End
        End
        Attribute VB_Name = "frmSynthetic"
        Option Explicit

        Private Sub Form_Load()
            Caption = "Loaded"
            Me.Caption = Caption & "!"
            cboChoice.AddItem "Alpha"
            cboChoice.AddItem "Beta"
            cboChoice.ListIndex = 0
            lblTitle.Caption = cboChoice.List(0)
            lstPick.AddItem "x"
            lstPick.Selected(0) = True
            lstPick.ItemData(0) = 42
            Dim rows(1 To 2, 1 To 2) As String
            rows(1, 1) = "a"
            rows(1, 2) = "b"
            rows(2, 1) = "c"
            rows(2, 2) = "d"
            gridData.DataSource = rows
            lblTitle.BackColor = RGB(255, 0, 0)
            picCanvas.Picture = LoadPicture("")
            If chkGray.Value = 2 Then optOne.Value = True
            hsbLevel.Value = 30
        End Sub

        Private Sub cmdDigit_Click(Index As Integer)
            txtName.Text = txtName.Text & CStr(Index)
            lblTitle.Caption = CStr(cmdDigit.Count)
        End Sub

        Private Sub cmdOk_Click()
            Dim answer As Integer
            answer = MsgBox("Proceed?", vbYesNo + vbQuestion, "Synthetic")
            If answer = vbYes Then
                Dim name As String
                name = InputBox("Name?", "Synthetic", "default")
                txtName.Text = name
            End If
        End Sub

        Private Sub mnuExit_Click()
            Unload Me
        End Sub

        Private Sub tmrTick_Timer()
            lblTitle.Caption = Format(Now, "HH:mm:ss")
        End Sub

        Private Sub txtName_KeyPress(KeyAscii As Integer)
            If KeyAscii = 13 Then KeyAscii = 0
        End Sub

        Private Sub Form_Unload(Cancel As Integer)
            If txtName.Text = "keep" Then Cancel = 1
        End Sub
        """;
}
