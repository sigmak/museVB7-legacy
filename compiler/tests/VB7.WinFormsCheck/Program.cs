using VB7.Compiler;
using VB7.Compiler.ActiveX;

// Roadmap phase 3A acceptance check (headless; WinForms cannot run
// on Linux, so this verifies compile + generated code + .frm model):
//  1. .frm parse -> serialize -> re-parse round-trip on every sample
//     .frm plus a synthetic designer section (menus, nesting, control
//     arrays, BeginProperty Font, &H colors, doubled quotes, .frx).
//  2. Samples 01/03/04/08/10 compile to WinForms exe payloads;
//     generated C# contains event wiring + twips conversion.
//  3. A synthetic form using every mapped control compiles.
//  4. apphost patching embeds the dll name + GUI subsystem.
//  5. Real ActiveX hosting (2026-12-13): fixture type-library model
//     -> generated Ax<Name> wrapper compiles against VB7.WinForms,
//     typed property/method/event wiring, .frx property bag +
//     OleObjectBlob, PE bitness + win-x86/win-x64 decision.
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


// ---- 5. real ActiveX hosting -------------------------------------------
//
// Fixture model shaped like MSFlexGrid's type library. The Windows
// reader fills this same model from a real .ocx; everything below
// (wrapper generation, codegen, bitness, .frx) is headless.

static AxTypeLibrary FlexGridLibrary(AxBitness bitness) => new(
    "MSFlexGridLib",
    Guid.Parse("{5E9E78A0-531B-11CF-91F6-C2863C385E30}"),
    "1.0", "MSFLXGRD.OCX", bitness,
    new[]
    {
        new AxCoClass(
            "MSFlexGrid",
            Guid.Parse("{6266D3A0-531B-11CF-91F6-C2863C385E30}"),
            ProgId: "MSFlexGridLib.MSFlexGrid",
            DefaultInterface: "IMSFlexGrid",
            EventInterface: "DMSFlexGridEvents",
            EventInterfaceId:
                Guid.Parse("{6266D3A1-531B-11CF-91F6-C2863C385E30}"),
            Properties: new[]
            {
                new AxProperty("Rows", 13, AxType.Long),
                new AxProperty("Cols", 14, AxType.Long),
                new AxProperty("Text", 0, AxType.String,
                    IsDefault: true),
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
                new AxProperty("Enabled", -514, AxType.Boolean),
                new AxProperty("AllowUserResizing", 47,
                    new AxType(AxVarType.Long,
                        "MSFlexGridLib.AllowUserResizeSettings")),
                new AxProperty("FixedRows", 15, AxType.Long),
            },
            Methods: new[]
            {
                new AxMethod("AddItem", 30, AxType.Void, new[]
                {
                    new AxParameter("Item", AxType.String),
                    new AxParameter("Index", AxType.Variant,
                        Optional: true),
                }),
                new AxMethod("RemoveItem", 32, AxType.Void, new[]
                {
                    new AxParameter("Index", AxType.Long),
                }),
                new AxMethod("Clear", 33, AxType.Void),
            },
            Events: new[]
            {
                new AxEvent("Click", -600, IsDefault: true),
                new AxEvent("DblClick", -601),
                new AxEvent("RowColChange", 69),
                new AxEvent("BeforeEdit", 70, new[]
                {
                    new AxParameter("Row", AxType.Long),
                    new AxParameter("Cancel",
                        new AxType(AxVarType.Boolean, ByRef: true)),
                }),
            }),
    });

const string FlexGridFrm = """
    VERSION 5.00
    Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
    Begin VB.Form Form1
       Caption = "Grid"
       ClientHeight = 4000
       ClientWidth = 6000
       Begin MSFlexGridLib.MSFlexGrid grid
          Height = 2000
          Left = 120
          Top = 120
          Width = 4000
          Rows = 5
          Cols = 3
          FixedRows = 1
          _ExtentX = 7056
          _ExtentY = 3528
       End
    End
    Option Explicit
    Private Sub Form_Load()
        grid.TextMatrix(0, 0) = "Name"
        grid.AddItem "Alpha"
        grid.Rows = 6
        Debug.Print grid.TextMatrix(0, 0)
        Debug.Print grid.Rows
    End Sub
    Private Sub grid_Click()
        Debug.Print "clicked"
    End Sub
    Private Sub grid_BeforeEdit(Row As Long, Cancel As Boolean)
        Cancel = True
    End Sub
    """;

Check("activex: wrapper generation snapshot (fixture model)", () =>
{
    var library = FlexGridLibrary(AxBitness.X86);
    var wrapper = AxWrapperGenerator.Generate(
        library, library.Classes[0]);
    foreach (var text in new[]
    {
        "namespace VB7.ActiveX.Generated",
        "public sealed class AxMSFlexGrid : VB7.WinForms.VbAxHost",
        "base(\"{6266d3a0-531b-11cf-91f6-c2863c385e30}\"",
        "public int Rows",
        "GetOcxProperty(\"Rows\", 13)",
        "SetOcxProperty(\"Rows\", 13, value, 3)",
        "public string get_TextMatrix(int row, int col)",
        "public void set_TextMatrix(int row, int col, string value)",
        "public void AddItem(string item, object index = null)",
        "InvokeOcxMethod(\"AddItem\", 30",
        "public delegate void ClickEventHandler();",
        "public new event ClickEventHandler? Click;",
        "public delegate void BeforeEditEventHandler(int row, ref bool cancel);",
        "case -600: // Click",
        "case 70: // BeforeEdit",
        // Extender/host members are not regenerated.
        // (BackColor/Enabled/Font: Font is an OCX property and is
        // generated as object; BackColor/Enabled are extender.)
    })
        Assert(wrapper.Contains(text),
            $"wrapper should contain: {text}");
    Assert(!wrapper.Contains("public int BackColor"),
        "BackColor stays the host OLE member");
    Assert(!wrapper.Contains("public bool Enabled"),
        "Enabled stays the WinForms extender member");
    Assert(wrapper.Contains("public new object Font"),
        "OCX Font property generated (hides Control.Font)");
});

Check("activex: real wrapper compiles + typed wiring + win-x86", () =>
{
    var result = VbCompiler.CompileProject(
        new[] { new ModuleInput(FlexGridFrm, "Form1",
            ModuleKind.Form) },
        "FlexGridApp",
        new CompileOptions(WinForms: true, StartupForm: "Form1",
            ActiveXTypeLibraries: new[]
            {
                FlexGridLibrary(AxBitness.X86),
            }));
    var cs = result.GeneratedCSharp;
    foreach (var text in new[]
    {
        "VB7.ActiveX.Generated.AxMSFlexGrid grid",
        "grid.Rows = 5;",
        "grid.Cols = 3;",
        "grid.set_TextMatrix(VB7.VB.CLng(0), VB7.VB.CLng(0), \"Name\");",
        "grid.AddItem(\"Alpha\");",
        "grid.Click += () =>",
        "grid.BeforeEdit += (int __e0, ref bool __e1) =>",
        "class AxMSFlexGrid",
    })
        Assert(cs.Contains(text), $"generated C# should contain: {text}");
    Assert(!cs.Contains("VbOcxPlaceholder grid"),
        "real wrapper, not placeholder");
    Assert(result.ActiveXDecision?.RuntimeId == "win-x86",
        "32-bit OCX -> win-x86 made exe");
    Assert(result.Warnings is null or { Count: 0 },
        "no placeholder warning when model present");
    Console.WriteLine($"     FlexGridApp.dll {result.Dll.Length:N0} bytes, " +
                      result.ActiveXDecision!.Reason);
});

Check("activex: 64-bit OCX stays win-x64; mixed bitness errors", () =>
{
    var result = VbCompiler.CompileProject(
        new[] { new ModuleInput(FlexGridFrm, "Form1",
            ModuleKind.Form) },
        "FlexGrid64",
        new CompileOptions(WinForms: true, StartupForm: "Form1",
            ActiveXTypeLibraries: new[]
            {
                FlexGridLibrary(AxBitness.X64),
            }));
    Assert(result.ActiveXDecision?.RuntimeId == "win-x64",
        "64-bit OCX -> win-x64");

    var other = new AxTypeLibrary("AcmeLib", Bitness: AxBitness.X64,
        CoClasses: new[]
        {
            new AxCoClass("Widget", Guid.NewGuid()),
        });
    var mixedFrm = FlexGridFrm.Replace(
        "Begin MSFlexGridLib.MSFlexGrid grid",
        "Begin AcmeLib.Widget widget\n" +
        "      Height = 300\n      Left = 120\n      Top = 2400\n" +
        "      Width = 2000\n   End\n" +
        "   Begin MSFlexGridLib.MSFlexGrid grid");
    try
    {
        VbCompiler.CompileProject(
            new[] { new ModuleInput(mixedFrm, "Form1",
                ModuleKind.Form) },
            "MixedApp",
            new CompileOptions(WinForms: true, StartupForm: "Form1",
                ActiveXTypeLibraries: new[]
                {
                    FlexGridLibrary(AxBitness.X86), other,
                }));
        throw new InvalidOperationException(
            "expected mixed-bitness CompileException");
    }
    catch (CompileException ex)
    {
        Assert(ex.Message.Contains("Mixed OCX bitness"),
            ex.Message);
    }
});

Check("activex: no model -> placeholder + warning (not silent)", () =>
{
    var commonOnlyFrm = FlexGridFrm
        .Replace("grid.TextMatrix(0, 0) = \"Name\"", "grid.Caption = \"x\"")
        .Replace("grid.AddItem \"Alpha\"", "grid.Visible = True")
        .Replace("grid.Rows = 6", "grid.Enabled = True")
        .Replace("Debug.Print grid.TextMatrix(0, 0)",
                 "Debug.Print grid.Caption")
        .Replace("Debug.Print grid.Rows", "Debug.Print grid.Width")
        .Replace("Private Sub grid_BeforeEdit(Row As Long, Cancel As Boolean)\n        Cancel = True\n    End Sub",
                 "");
    var result = VbCompiler.CompileProject(
        new[] { new ModuleInput(commonOnlyFrm, "Form1",
            ModuleKind.Form) },
        "FlexGridPlaceholder",
        new CompileOptions(WinForms: true, StartupForm: "Form1"));
    Assert(result.GeneratedCSharp.Contains("VbOcxPlaceholder grid"),
        "placeholder fallback without model");
    Assert(result.Warnings is { Count: > 0 } &&
           result.Warnings[0].Contains("placeholder"),
        "placeholder fallback warns");
    Assert(result.ActiveXDecision?.RuntimeId == "win-x64",
        "no hosted OCX -> default win-x64");
});

Check("activex: PE bitness detection + project decision", () =>
{
    static byte[] Pe(ushort machine)
    {
        var bytes = new byte[0x100];
        bytes[0] = (byte)'M';
        bytes[1] = (byte)'Z';
        BitConverter.GetBytes(0x80).CopyTo(bytes, 0x3C);
        bytes[0x80] = (byte)'P';
        bytes[0x81] = (byte)'E';
        BitConverter.GetBytes(machine).CopyTo(bytes, 0x84);
        return bytes;
    }
    Assert(PeBitness.Read(Pe(0x014c)) == AxBitness.X86, "i386");
    Assert(PeBitness.Read(Pe(0x8664)) == AxBitness.X64, "amd64");
    Assert(PeBitness.Read(Pe(0xAA64)) == AxBitness.Arm64, "arm64");
    Assert(PeBitness.Read(new byte[] { 1, 2, 3 }) ==
           AxBitness.Unknown, "garbage -> unknown");
    Assert(PeBitness.Read(Array.Empty<byte>()) ==
           AxBitness.Unknown, "empty -> unknown");

    Assert(AxProjectBitness.Decide(
               Array.Empty<(string, AxBitness)>()).RuntimeId ==
           "win-x64", "no OCX -> win-x64");
    Assert(AxProjectBitness.Decide(new[]
               { ("A", AxBitness.X86) }).RuntimeId == "win-x86",
        "32-bit -> win-x86");
    var assumed = AxProjectBitness.Decide(new[]
        { ("A", AxBitness.Unknown) });
    Assert(assumed.RuntimeId == "win-x86" &&
           assumed.AssumedLegacy32Bit,
        "unknown -> assumed 32-bit, stated");
    try
    {
        AxProjectBitness.Decide(new[]
        {
            ("A", AxBitness.X86), ("B", AxBitness.X64),
        });
        throw new InvalidOperationException("expected mix error");
    }
    catch (CompileException ex)
    {
        Assert(ex.Message.Contains("Mixed OCX bitness"), ex.Message);
    }
    Assert(AxProjectBitness.DesignerPlaceholderReason(
               AxBitness.X86, AxBitness.X86) is null,
        "matching designer bitness hosts");
    Assert(AxProjectBitness.DesignerPlaceholderReason(
               AxBitness.X86, AxBitness.X64) is { } reason &&
           reason.Contains("win-x86"),
        "mismatch reason guides to win-x86 IDE");
    // RID plumbing: deps.json + publish arguments + temp project.
    Assert(VbCompiler.DepsJson("App", Array.Empty<string>(),
               "win-x86").Contains("v10.0/win-x86"),
        "deps.json win-x86");
    var publish = DeploymentPublish.PublishArguments(
        DeploymentMode.SingleFile, "App.csproj", "out", "win-x86");
    Assert(publish.Contains("win-x86") &&
           !publish.Contains("win-x64"), "publish -r win-x86");
    Assert(DeploymentPublish.ProjectXml("App", "r.dll", "w.dll",
               null, "win-x86")
           .Contains("<PlatformTarget>x86</PlatformTarget>"),
        "temp project PlatformTarget x86");
});

Check("activex: .frx property bag round-trip + frm bridge", () =>
{
    var bag = new FrxPropertyBag();
    bag.Set("Rows", FrxValue.OfLong(5));
    bag.Set("Enabled", FrxValue.OfBool(true));
    bag.Set("Caption", FrxValue.OfString("그리드 \"x\""));
    bag.Set("Ratio", FrxValue.OfSingle(1.5f));
    bag.Set("Scale", FrxValue.OfDouble(2.25));
    bag.Set("BackColor", FrxValue.OfColor(unchecked((int)0x80000005)));
    bag.Set("When", FrxValue.OfDate(new DateTime(2026, 12, 13)));
    bag.Set("Price", FrxValue.OfCurrency(12.34m));
    bag.Set("Picture", FrxValue.OfOpaque(new byte[] { 1, 2, 3 }));
    var parsed = FrxPropertyBag.TryParse(bag.ToBytes())
        ?? throw new InvalidOperationException("bag did not parse");
    Assert(parsed.Find("Rows")!.Value is 5, "long round-trip");
    Assert(parsed.Find("Enabled")!.Value is true, "bool round-trip");
    Assert(parsed.Find("Caption")!.Value is "그리드 \"x\"",
        "string round-trip");
    Assert(parsed.Find("Ratio")!.Value is 1.5f, "single round-trip");
    Assert(parsed.Find("Scale")!.Value is 2.25, "double round-trip");
    Assert(parsed.Find("BackColor")!.Value is
           unchecked((int)0x80000005), "color round-trip");
    Assert(parsed.Find("Price")!.Value is 12.34m,
        "currency round-trip");
    Assert(parsed.Find("Picture")!.Value is byte[] { Length: 3 },
        "opaque round-trip");
    Assert(FrxPropertyBag.TryParse(new byte[] { 9, 9, 9 }) is null,
        "non-bag bytes are opaque, not misparsed");

    // .frm bridge: control lines -> bag -> control lines.
    var doc = FrmParser.Parse(FlexGridFrm);
    var grid = doc.FindControl("grid")!;
    var fromControl = FrxPropertyBag.FromControl(grid,
        FlexGridLibrary(AxBitness.X86).Classes[0]);
    Assert(fromControl.Find("Rows")!.Value is 5,
        "frm Rows into bag");
    var target = new FrmControl("MSFlexGridLib.MSFlexGrid", "grid2");
    fromControl.ApplyToControl(target);
    Assert(target.GetInt("Rows") == 5 && target.GetInt("Cols") == 3,
        "bag back onto frm control");

    // .frx blob slicing by offset.
    var (frx, firstOffset) = FrxFile.AppendBlob(
        Array.Empty<byte>(), new byte[] { 10, 20, 30 });
    var (frx2, secondOffset) = FrxFile.AppendBlob(
        frx, new byte[] { 40, 50 });
    Assert(firstOffset == 0 && secondOffset == 3, "append offsets");
    Assert(FrxFile.ReadBlob(frx2, 0, new[] { 0, 3 })!
               .SequenceEqual(new byte[] { 10, 20, 30 }),
        "blob slice to next offset");
    Assert(FrxFile.ParseOffset("08CA") == 0x08CA, "hex offset");
    Assert(FrxFile.FormatOffset(0x08CA) == "08CA", "offset format");
});

Check("activex: .frx OleObjectBlob + bag compile into form", () =>
{
    var dir = Directory.CreateDirectory(Path.Combine(
        Path.GetTempPath(), "vb7-ocx-" + Guid.NewGuid().ToString("N")));
    try
    {
        var frm = FlexGridFrm.Replace("Rows = 5",
            "OleObjectBlob = \"Form1.frx\":0000\n          Rows = 5");
        var frmPath = Path.Combine(dir.FullName, "Form1.frm");
        File.WriteAllText(frmPath, frm);
        // Opaque VB6-style blob at offset 0.
        File.WriteAllBytes(Path.Combine(dir.FullName, "Form1.frx"),
            new byte[] { 1, 2, 3, 4, 5 });
        var result = VbCompiler.CompileProject(
            new[] { new ModuleInput(frm, "Form1", ModuleKind.Form,
                frmPath) },
            "FrxApp",
            new CompileOptions(WinForms: true, StartupForm: "Form1",
                ActiveXTypeLibraries: new[]
                {
                    FlexGridLibrary(AxBitness.X86),
                }));
        Assert(result.GeneratedCSharp.Contains("grid.LoadOcxBlob("),
            "opaque OleObjectBlob loads into the control");
        Assert(result.GeneratedCSharp.Contains(
                   Convert.ToBase64String(new byte[] { 1, 2, 3, 4, 5 })),
            "blob bytes embedded");

        // VB7 property bag blob -> typed assignments.
        var bag = new FrxPropertyBag();
        bag.Set("Rows", FrxValue.OfLong(9));
        File.WriteAllBytes(Path.Combine(dir.FullName, "Form1.frx"),
            bag.ToBytes());
        var bagResult = VbCompiler.CompileProject(
            new[] { new ModuleInput(frm, "Form1", ModuleKind.Form,
                frmPath) },
            "FrxBagApp",
            new CompileOptions(WinForms: true, StartupForm: "Form1",
                ActiveXTypeLibraries: new[]
                {
                    FlexGridLibrary(AxBitness.X86),
                }));
        Assert(bagResult.GeneratedCSharp.Contains(
                   "grid.Rows = 9; // .frx property bag"),
            "bag entries assign through the facade");
    }
    finally
    {
        dir.Delete(recursive: true);
    }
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


// ---- 6. full-feature reference controls (2026-12-13) -------------------
// User directive: no feature limiting. Enum-typed property with
// named values, typelib constants in code (bare + qualified),
// hidden member, optional-no-default (IsMissing), non-control
// coclass via Dim As New Lib.Class, unknown .frm property applied
// late-bound instead of a not-mapped comment.

Check("full-feature: OCX enum/constants/hidden/com-class/late-bound", () =>
{
    var library = new AxTypeLibrary(
        "SpreadLib", Guid.NewGuid(), "8.0", "SPR32X80.OCX",
        AxBitness.X86,
        CoClasses: new[]
        {
            new AxCoClass("fpSpread", Guid.NewGuid(),
                ProgId: "SpreadLib.fpSpread",
                Properties: new[]
                {
                    new AxProperty("MaxCols", 1, AxType.Long),
                    new AxProperty("MaxRows", 2, AxType.Long),
                    new AxProperty("Col", 3, AxType.Long),
                    new AxProperty("Row", 4, AxType.Long),
                    new AxProperty("Text", 5, AxType.String),
                    new AxProperty("ScrollBars", 6,
                        new AxType(AxVarType.Long,
                            EnumName: "ScrollBarsSettings")),
                    new AxProperty("SecretMode", 7, AxType.Long,
                        Hidden: true),
                },
                Methods: new[]
                {
                    new AxMethod("SetText", 8, AxType.Void, new[]
                    {
                        new AxParameter("Col", AxType.Long),
                        new AxParameter("Row", AxType.Long),
                        new AxParameter("Value", AxType.Variant,
                            Optional: true),
                    }),
                },
                Events: new[]
                {
                    new AxEvent("LeaveCell", 9, new[]
                    {
                        new AxParameter("Col", AxType.Long),
                        new AxParameter("Row", AxType.Long),
                        new AxParameter("NewCol", AxType.Long),
                        new AxParameter("NewRow", AxType.Long),
                        new AxParameter("Cancel",
                            new AxType(AxVarType.Boolean,
                                ByRef: true)),
                    }),
                }),
            new AxCoClass("SpreadHelper", Guid.NewGuid(),
                IsControl: false,
                Methods: new[]
                {
                    new AxMethod("Compute", 1, AxType.Long, new[]
                    {
                        new AxParameter("Value", AxType.Long),
                    }),
                }),
        },
        Enums: new[]
        {
            new AxEnum("ScrollBarsSettings", new[]
            {
                new AxEnumMember("ScrollBarsNone", 0),
                new AxEnumMember("ScrollBarsHorizontal", 1),
                new AxEnumMember("ScrollBarsVertical", 2),
                new AxEnumMember("ScrollBarsBoth", 3),
            }),
        },
        Modules: new[]
        {
            new AxModule("SpreadConstants", new[]
            {
                new AxConstant("SpreadMaxCols", 32767),
            }),
        });
    const string frm = """
        VERSION 5.00
        Begin VB.Form Form1
           Caption = "Spread"
           ClientHeight = 4000
           ClientWidth = 6000
           Begin SpreadLib.fpSpread spr
              Height = 2000
              Left = 120
              Top = 120
              Width = 4000
              TabIndex = 3
              Visible = -1
              Tag = "grid"
              MaxCols = 10
              ScrollBars = 3
              FutureProperty = 42
           End
        End
        Option Explicit
        Private Sub Form_Load()
            spr.Col = 1
            spr.Row = 1
            spr.Text = "hello"
            spr.SecretMode = 1
            spr.SetText 1, 1
            spr.Height = 2400
            spr.Width = spr.Width + 120
            spr.Visible = False
            Debug.Print spr.Height
            Debug.Print SpreadMaxCols
            Debug.Print ScrollBarsBoth
            Debug.Print SpreadLib.ScrollBarsVertical
            Dim helper As New SpreadLib.SpreadHelper
            Debug.Print helper.Compute(21)
        End Sub
        Private Sub spr_LeaveCell(Col As Long, Row As Long, NewCol As Long, NewRow As Long, Cancel As Boolean)
            Cancel = False
        End Sub
        """;
    var result = VbCompiler.CompileProject(
        new[] { new ModuleInput(frm, "Form1", ModuleKind.Form) },
        "SpreadApp",
        new CompileOptions(WinForms: true, StartupForm: "Form1",
            ActiveXTypeLibraries: new[] { library }));
    var cs = result.GeneratedCSharp;
    foreach (var text in new[]
    {
        "enum ScrollBarsSettings",
        "ScrollBarsBoth = 3",
        "spr.MaxCols = 10;",
        "ScrollBarsSettings.ScrollBarsBoth",
        // Extender .frm properties go to the host (twips), never
        // dispatched; unknown ones are log-and-skip TrySetMember.
        "spr.Height = 2000;",
        "spr.Width = 4000;",
        "spr.TabIndex = 3;",
        "spr.Visible = true;",
        "spr.Tag = \"grid\";",
        "spr.TrySetMember(\"FutureProperty\", 42)",
        // Code access to extender members uses host bounds.
        "spr.Height =",
        "SecretMode",
        "Constants.SpreadMaxCols",
        "Constants.ScrollBarsBoth",
        "new VB7.ActiveX.Generated.SpreadHelper()",
        "helper.Compute(",
        "spr.LeaveCell +=",
    })
        Assert(cs.Contains(text),
            $"generated C# should contain: {text}");
    Assert(!cs.Contains("(not mapped)"),
        "no not-mapped comments for reference control members");
    Assert(cs.Split("spr.Height =").Length >= 3,
        ".frm Height and code spr.Height both assign host bounds");
    Assert(!cs.Contains("SetMember(\"Height\"") &&
           !cs.Contains("TrySetMember(\"Height\"") &&
           !cs.Contains("SetOcxProperty(\"Height\""),
        "Height is never dispatched to the OCX");
});


// ---- 7. early-bound interop generation (AxImp pattern) -----------------
// Fixture shaped like a grid OCX: enum-heavy, indexed, write-only,
// keyword-named (volatile), ByRef/optional (Missing + typed
// defaults), SAFEARRAY, Currency/Date, Font/Picture dispatch slots,
// putref, hidden, extender + plumbing members that must be skipped,
// and events with ByRef Cancel. COM cannot run headless; the
// contract is verified by generated-source assertions + Roslyn
// compiling facade+types+interop+usage together.

static AxTypeLibrary InteropLibrary() => new(
    "InteropLib",
    Guid.Parse("{11111111-2222-3333-4444-555555555555}"),
    "8.0", "INTEROP.OCX", AxBitness.X86,
    CoClasses: new[]
    {
        new AxCoClass("Spread",
            Guid.Parse("{AAAAAAAA-0000-0000-0000-000000000001}"),
            ProgId: "InteropLib.Spread",
            DefaultInterface: "_DSpread",
            EventInterface: "_DSpreadEvents",
            EventInterfaceId:
                Guid.Parse("{BBBBBBBB-0000-0000-0000-000000000002}"),
            Properties: new[]
            {
                new AxProperty("Caption", -518, AxType.String),
                new AxProperty("Rows", 13, AxType.Long),
                new AxProperty("ScrollBars", 47,
                    new AxType(AxVarType.Long,
                        "ScrollBarsSettings",
                        EnumName: "ScrollBarsSettings")),
                new AxProperty("TextMatrix", 31, AxType.String,
                    IndexParameters: new[]
                    {
                        new AxParameter("Row", AxType.Long),
                        new AxParameter("Col", AxType.Long,
                            Optional: true, DefaultValue: 1,
                            HasDefault: true),
                    }),
                new AxProperty("CellValue", 32, AxType.Variant,
                    CanPut: true, CanPutRef: true,
                    IndexParameters: new[]
                    {
                        new AxParameter("Index", AxType.Long),
                    }),
                new AxProperty("WriteOnlySecret", 33, AxType.Long,
                    CanGet: false),
                new AxProperty("ReadOnlyInfo", 34, AxType.String,
                    CanPut: false),
                new AxProperty("volatile", 35, AxType.Long),
                new AxProperty("Font", -512,
                    new AxType(AxVarType.Dispatch, "IFontDisp"),
                    CanPut: false, CanPutRef: true),
                new AxProperty("Picture", -513,
                    new AxType(AxVarType.Dispatch, "IPictureDisp"),
                    CanPut: true, CanPutRef: true),
                // Extender members: never in the interop contract.
                new AxProperty("BackColor", -501,
                    new AxType(AxVarType.UInt32, "OLE_COLOR")),
                new AxProperty("Height", -1, AxType.Long),
                new AxProperty("Names", 64,
                    new AxType(AxVarType.String, IsArray: true,
                        ElementType: AxType.String)),
                new AxProperty("Scores", 65,
                    new AxType(AxVarType.Long, IsArray: true,
                        ElementType: AxType.Long)),
                new AxProperty("Price", 66,
                    new AxType(AxVarType.Currency)),
                new AxProperty("When", 67,
                    new AxType(AxVarType.Date)),
                new AxProperty("Ratio", 68,
                    new AxType(AxVarType.Single)),
                new AxProperty("SmallCount", 69,
                    new AxType(AxVarType.Short)),
                new AxProperty("BigCount", 70,
                    new AxType(AxVarType.Int64)),
                new AxProperty("ColorValue", 71,
                    new AxType(AxVarType.UInt32, "OLE_COLOR")),
                new AxProperty("Helper", 73,
                    new AxType(AxVarType.Dispatch, "SpreadHelper"),
                    CanPut: true, CanPutRef: true),
                new AxProperty("SecretMode", 74, AxType.Long,
                    Hidden: true),
            },
            Methods: new[]
            {
                new AxMethod("AddItem", 30, AxType.Void, new[]
                {
                    new AxParameter("Item", AxType.String),
                    new AxParameter("Index", AxType.Variant,
                        Optional: true),
                }),
                // Duplicate signature, different DispId: first wins.
                new AxMethod("AddItem", 99, AxType.Void, new[]
                {
                    new AxParameter("Item", AxType.String),
                    new AxParameter("Index", AxType.Variant,
                        Optional: true),
                }),
                new AxMethod("Configure", 71, AxType.Void, new[]
                {
                    // Date default is not a C# constant: Missing
                    // semantics. Typed defaults follow it.
                    new AxParameter("When",
                        new AxType(AxVarType.Date),
                        Optional: true,
                        DefaultValue: new DateTime(2020, 1, 2),
                        HasDefault: true),
                    new AxParameter("Mode",
                        new AxType(AxVarType.Long,
                            "ScrollBarsSettings",
                            EnumName: "ScrollBarsSettings"),
                        Optional: true, DefaultValue: 3,
                        HasDefault: true),
                    new AxParameter("Caption", AxType.String,
                        Optional: true, DefaultValue: "hi",
                        HasDefault: true),
                    new AxParameter("Price",
                        new AxType(AxVarType.Currency),
                        Optional: true, DefaultValue: 1.5m,
                        HasDefault: true),
                    new AxParameter("Enabled", AxType.Boolean,
                        Optional: true, DefaultValue: true,
                        HasDefault: true),
                }),
                new AxMethod("SetText", 8, AxType.Boolean, new[]
                {
                    new AxParameter("Col", AxType.Long),
                    new AxParameter("Row",
                        new AxType(AxVarType.Long, ByRef: true)),
                    new AxParameter("Value",
                        new AxType(AxVarType.Variant, ByRef: true)),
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
                new AxMethod("SumAll", 72,
                    new AxType(AxVarType.Double), new[]
                    {
                        new AxParameter("Values",
                            new AxType(AxVarType.Variant,
                                IsArray: true,
                                ElementType: AxType.Variant),
                            IsParamArray: true),
                    }),
                new AxMethod("Refresh", -550, AxType.Void),
                // Method sharing a property name: renamed, DispId
                // still drives dispatch.
                new AxMethod("Rows", 80, AxType.Void),
                // Plumbing: skipped.
                new AxMethod("_NewEnum", -4,
                    new AxType(AxVarType.Unknown), Hidden: true),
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
                new AxEvent("LeaveCell", 81, new[]
                {
                    new AxParameter("Col",
                        new AxType(AxVarType.Short)),
                    new AxParameter("Cancel",
                        new AxType(AxVarType.Short, ByRef: true)),
                    new AxParameter("NewValue",
                        new AxType(AxVarType.String, ByRef: true)),
                }),
                new AxEvent("DataLoaded", 82, new[]
                {
                    new AxParameter("Names",
                        new AxType(AxVarType.String, IsArray: true,
                            ElementType: AxType.String)),
                }),
            },
            DefaultInterfaceId:
                Guid.Parse("{AAAAAAAA-0000-0000-0000-00000000000A}")),
        new AxCoClass("SpreadHelper",
            Guid.Parse("{CCCCCCCC-0000-0000-0000-000000000003}"),
            ProgId: "InteropLib.SpreadHelper",
            DefaultInterface: "_DSpreadHelper",
            IsControl: false,
            Properties: new[]
            {
                new AxProperty("Title", 1, AxType.String),
                // Not a control: Height is a real member here.
                new AxProperty("Height", 2, AxType.Long),
            },
            Methods: new[]
            {
                new AxMethod("Compute", 3, AxType.Long, new[]
                {
                    new AxParameter("Value", AxType.Long),
                    new AxParameter("Scale", AxType.Long,
                        Optional: true),
                }),
            },
            DefaultInterfaceId:
                Guid.Parse("{CCCCCCCC-0000-0000-0000-00000000000C}")),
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
    });

Check("interop: default+event interfaces, DispIds, MarshalAs", () =>
{
    var library = InteropLibrary();
    var spread = library.Classes[0];
    var interop = AxInteropGenerator.Generate(library, spread);
    Assert(interop == AxInteropGenerator.Generate(library, spread),
        "generation is deterministic");
    Assert(AxInteropGenerator.InterfaceNameFor(library, spread) ==
           "_DSpread" &&
           AxInteropGenerator.EventInterfaceNameFor(
               library, spread) == "_DSpreadEvents" &&
           AxInteropGenerator.FullInterfaceNameFor(
               library, spread) ==
               "VB7.ActiveX.Generated.InteropLib.Interop._DSpread",
        "interface names resolve through the generator");
    foreach (var text in new[]
    {
        "namespace VB7.ActiveX.Generated.InteropLib.Interop",
        "ComImport",
        "Guid(\"AAAAAAAA-0000-0000-0000-00000000000A\")",
        "Guid(\"BBBBBBBB-0000-0000-0000-000000000002\")",
        "ComInterfaceType.InterfaceIsIDispatch",
        "public interface _DSpread",
        "public interface _DSpreadEvents",
        // Stock Caption + BStr both directions.
        "DispId(-518)",
        "[return: System.Runtime.InteropServices.MarshalAs(" +
            "System.Runtime.InteropServices.UnmanagedType.BStr)]",
        "[param: System.Runtime.InteropServices.MarshalAs(" +
            "System.Runtime.InteropServices.UnmanagedType.BStr)]",
        // Enum-typed property uses the generated enum.
        "VB7.ActiveX.Generated.InteropLib.ScrollBarsSettings " +
            "ScrollBars",
        // Indexed: get_/set_, optional index default on the
        // getter only, put+putref indexed pair.
        "string get_TextMatrix(int row, int col = 1);",
        "void set_TextMatrix(int row, " +
            "[System.Runtime.InteropServices.Optional] int col, " +
            "[System.Runtime.InteropServices.MarshalAs(" +
            "System.Runtime.InteropServices.UnmanagedType.BStr)] " +
            "string value);",
        "object get_CellValue(int index);",
        "void set_CellValue(int index, ",
        "void set_CellValueRef(int index, ",
        // Write-only / read-only / keyword name.
        "int WriteOnlySecret { set; }",
        "string ReadOnlyInfo",
        "int @volatile { get; set; }",
        // Font putref-only setter; Picture put + putref method.
        "// Font: type-library type IFontDisp",
        "object Font",
        "void set_PictureRef(",
        "void set_HelperRef(",
        // SAFEARRAY typed arrays + sub-types.
        "string[] Names",
        "int[] Scores",
        "UnmanagedType.SafeArray, SafeArraySubType = " +
            "System.Runtime.InteropServices.VarEnum.VT_BSTR",
        "VarEnum.VT_I4",
        // Currency/Date/exact widths/OLE_COLOR.
        "decimal Price",
        "UnmanagedType.Currency",
        "System.DateTime When { get; set; }",
        "// When: VT_DATE (OADate)",
        "float Ratio { get; set; }",
        "short SmallCount { get; set; }",
        "long BigCount { get; set; }",
        "uint ColorValue { get; set; }",
        "// ColorValue: OLE_COLOR",
        // Hidden member present, browsable-never.
        "int SecretMode { get; set; }",
        "EditorBrowsableState.Never",
        // Optional: Missing object vs typed defaults.
        "void AddItem(",
        "UnmanagedType.Struct), " +
            "System.Runtime.InteropServices.Optional] " +
            "object index);",
        "pass System.Type.Missing to omit it",
        "ScrollBarsSettings.flexBoth",
        "string caption = \"hi\"",
        "decimal price = 1.5m",
        "bool enabled = true",
        // ByRef scalars/arrays, ParamArray SAFEARRAY.
        "bool SetText(int col, ref int row, ",
        "ref object value);",
        "bool LoadData(",
        "ref int[] scores",
        "double SumAll(",
        "object[] values);",
        "VarEnum.VT_VARIANT",
        "// ParamArray: pass one SAFEARRAY argument.",
        "void Refresh();",
        "DispId(-550)",
        "void Rows_Method();",
        // Events: DispId methods, ByRef cancel, enum, array.
        "void Click();",
        "DispId(-600)",
        "void BeforeEdit(int row, ",
        "ref bool cancel, " +
            "VB7.ActiveX.Generated.InteropLib.EditMode mode);",
        "void LeaveCell(short col, ref short cancel, " +
            "[System.Runtime.InteropServices.MarshalAs(" +
            "System.Runtime.InteropServices.UnmanagedType.BStr)] " +
            "ref string newValue);",
        "void DataLoaded(",
        "string[] names);",
        "// duplicate method AddItem skipped",
    })
        Assert(interop.Contains(text),
            $"interop should contain: {text}");
    foreach (var absent in new[]
    {
        "BackColor", // extender (host-forwarded), skipped
        "Height",    // extender geometry, skipped
        "_NewEnum",  // plumbing
        "QueryInterface", // vtable-only plumbing
        "DispId(99)",     // duplicate AddItem loses
    })
        Assert(!interop.Contains(absent),
            $"interop should not contain: {absent}");
    // ReadOnlyInfo has a getter and no setter.
    var readOnly = interop.IndexOf("string ReadOnlyInfo",
        StringComparison.Ordinal);
    var nextMember = interop.IndexOf("int @volatile",
        StringComparison.Ordinal);
    var readOnlyBlock = interop[readOnly..nextMember];
    Assert(readOnlyBlock.Contains("get;") &&
           !readOnlyBlock.Contains("set;"),
        "read-only property has no setter");

    // Non-control coclass: Height is real, optional Scale is
    // Missing-semantics, no event interface (no events/IID).
    var helper = AxInteropGenerator.Generate(
        library, library.Classes[1]);
    Assert(helper.Contains("public interface _DSpreadHelper") &&
           helper.Contains(
               "Guid(\"CCCCCCCC-0000-0000-0000-00000000000C\")") &&
           helper.Contains("int Height { get; set; }") &&
           helper.Contains("int Compute(int value, ") &&
           helper.Contains("object scale);"),
        "helper interop: " + helper);
});

Check("interop: empty IID skipped; shared names uniquified", () =>
{
    var library = InteropLibrary();
    var noIid = library.Classes[0] with
    {
        DefaultInterfaceId = Guid.Empty,
    };
    var interop = AxInteropGenerator.Generate(library, noIid);
    Assert(interop.Contains("Default interface skipped") &&
           !interop.Contains("public interface _DSpread\n") &&
           !interop.Contains("00000000-0000-0000-0000-000000000000") &&
           interop.Contains("public interface _DSpreadEvents"),
        "empty default IID: event interface only, no Guid.Empty");
    var neither = noIid with { EventInterfaceId = Guid.Empty };
    var commentOnly = AxInteropGenerator.Generate(library, neither);
    Assert(!commentOnly.Contains("namespace") &&
           commentOnly.Contains("Event interface skipped"),
        "both IIDs empty: comments only");

    var shared = new AxTypeLibrary("SharedLib", CoClasses: new[]
    {
        new AxCoClass("First", Guid.NewGuid(),
            DefaultInterface: "_DShared",
            DefaultInterfaceId: Guid.NewGuid()),
        new AxCoClass("Second", Guid.NewGuid(),
            DefaultInterface: "_DShared",
            DefaultInterfaceId: Guid.NewGuid()),
    });
    Assert(AxInteropGenerator.InterfaceNameFor(
               shared, shared.Classes[0]) == "_DShared_First" &&
           AxInteropGenerator.InterfaceNameFor(
               shared, shared.Classes[1]) == "_DShared_Second",
        "shared interface name gets per-coclass suffixes");
});

Check("interop: DefaultInterfaceId JSON round-trip + back-compat", () =>
{
    var library = InteropLibrary();
    var json = AxTypeLibraryJson.SerializeResult(library);
    Assert(json.Contains("\"defaultInterfaceId\""),
        "wire format carries defaultInterfaceId");
    Assert(AxTypeLibraryJson.TryParseResult(json,
               out var parsed, out var error) && parsed is not null,
        "round-trip parses: " + error);
    Assert(parsed!.Classes[0].DefaultInterfaceId ==
               library.Classes[0].DefaultInterfaceId &&
           parsed.Classes[1].DefaultInterfaceId ==
               library.Classes[1].DefaultInterfaceId &&
           parsed.Classes[0].EventInterfaceId ==
               library.Classes[0].EventInterfaceId,
        "default/event interface IIDs survive JSON");

    // Helper JSON from before DefaultInterfaceId existed: the key
    // is absent and must parse as Guid.Empty, not an error.
    var libObj = AxTypeLibraryJson.SerializeLibrary(library);
    foreach (var node in (System.Text.Json.Nodes.JsonArray)
                 libObj["classes"]!)
        ((System.Text.Json.Nodes.JsonObject)node!)
            .Remove("defaultInterfaceId");
    var oldJson = new System.Text.Json.Nodes.JsonObject
    {
        ["ok"] = true,
        ["library"] = libObj,
    }.ToJsonString();
    Assert(AxTypeLibraryJson.TryParseResult(oldJson,
               out var old, out var oldError) && old is not null,
        "old JSON parses: " + oldError);
    Assert(old!.Classes.All(c =>
               c.DefaultInterfaceId == Guid.Empty) &&
           old.Classes[0].Props.Count ==
               library.Classes[0].Props.Count,
        "missing defaultInterfaceId -> Guid.Empty, model intact");
});

Check("interop: facade+types+interop+usage compiles (Roslyn)", () =>
{
    var library = InteropLibrary();
    var usage = """
        using VB7.ActiveX.Generated.InteropLib;
        using VB7.ActiveX.Generated.InteropLib.Interop;
        sealed class Sink : _DSpreadEvents
        {
            public void Click() { }
            public void BeforeEdit(int row, ref bool cancel,
                EditMode mode) { cancel = mode == EditMode.emEdit; }
            public void LeaveCell(short col, ref short cancel,
                ref string newValue) { }
            public void DataLoaded(string[] names) { }
        }
        static class UseInterop
        {
            static void M(_DSpread grid, _DSpreadHelper helper)
            {
                grid.Rows = 5;
                grid.ScrollBars = ScrollBarsSettings.flexBoth;
                string cell = grid.get_TextMatrix(0);
                grid.set_TextMatrix(0, 1, "x");
                grid.AddItem("a", System.Type.Missing);
                grid.Configure(System.Type.Missing);
                grid.Configure(System.Type.Missing,
                    ScrollBarsSettings.flexBoth, "cap", 2.5m, false);
                int row = 1;
                object value = null;
                bool ok = grid.SetText(1, ref row, ref value);
                int[] scores = new int[0];
                grid.LoadData(new[] { "a" }, ref scores);
                double total = grid.SumAll(new object[] { 1, 2 });
                grid.Font = null;
                grid.Picture = null;
                grid.set_PictureRef(null);
                grid.@volatile = 3;
                grid.WriteOnlySecret = 1;
                string info = grid.ReadOnlyInfo;
                helper.Height = 10;
                int computed = helper.Compute(21, System.Type.Missing);
                var sink = new Sink();
            }
        }
        """;
    var code = usage +
        AxWrapperGenerator.GenerateTypes(library) +
        AxWrapperGenerator.Generate(library, library.Classes[0]) +
        AxWrapperGenerator.Generate(library, library.Classes[1]);
    Assert(code.Contains("public sealed class AxSpread") &&
           code.Contains("public interface _DSpread"),
        "Generate emits facade and interop together");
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
        Assert(File.Exists(path), name + " next to WinFormsCheck");
        references.Add(Microsoft.CodeAnalysis.MetadataReference
            .CreateFromFile(path));
    }
    var compilation = Microsoft.CodeAnalysis.CSharp
        .CSharpCompilation.Create("InteropWrapper",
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
        "interop compiles: " + string.Join(" | ", errors.Take(5)));
});

Check("interop: project compile emits interop in generated C#", () =>
{
    const string frm = """
        VERSION 5.00
        Begin VB.Form Form1
           Caption = "Interop"
           ClientHeight = 4000
           ClientWidth = 6000
           Begin InteropLib.Spread spr
              Height = 2000
              Left = 120
              Top = 120
              Width = 4000
              Rows = 5
           End
        End
        Option Explicit
        Private Sub Form_Load()
            spr.Rows = 6
            spr.AddItem "x"
            Dim helper As New InteropLib.SpreadHelper
            Debug.Print helper.Compute(21)
        End Sub
        Private Sub spr_Click()
            Debug.Print "clicked"
        End Sub
        """;
    CompileResult result;
    try
    {
        result = VbCompiler.CompileProject(
        new[] { new ModuleInput(frm, "Form1", ModuleKind.Form) },
        "InteropApp",
        new CompileOptions(WinForms: true, StartupForm: "Form1",
            ActiveXTypeLibraries: new[] { InteropLibrary() }));
    }
    catch (CompileException ex)
    {
        throw new InvalidOperationException(string.Join(" | ",
            ex.Message.Split('\n').Take(4)));
    }
    var cs = result.GeneratedCSharp;
    Assert(result.Dll.Length > 0, "dll produced");
    foreach (var text in new[]
    {
        "public sealed class AxSpread",
        "namespace VB7.ActiveX.Generated.InteropLib.Interop",
        "public interface _DSpread",
        "Guid(\"AAAAAAAA-0000-0000-0000-00000000000A\")",
        "public interface _DSpreadEvents",
    })
        Assert(cs.Contains(text),
            $"generated C# should contain: {text}");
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
