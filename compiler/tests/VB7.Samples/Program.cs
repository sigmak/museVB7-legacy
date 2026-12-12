using System.Reflection;
using System.Runtime.Loader;
using VB7.Compiler;

// Roadmap phase 2 acceptance: the 10 interpreter samples compile as
// .vbp projects and behave. Form code runs against headless VBControl
// stubs (phase 2); real WinForms + designer are phase 3.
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
var tempDir = Directory.CreateDirectory(
    Path.Combine(Path.GetTempPath(), "vb7samples-" + Guid.NewGuid().ToString("N"))).FullName;
var oldDir = Environment.CurrentDirectory;
Environment.CurrentDirectory = tempDir;

try
{
    Check("01-Calculator", () =>
    {
        var asm = CompileSample("01-Calculator", out var size);
        var form = NewForm(asm, "Form1");
        Call(form, "Form_Load");
        SetText(form, "txtDisplay", "12");
        Call(form, "cmdAdd_Click");
        SetText(form, "txtDisplay", "30");
        Call(form, "cmdEquals_Click");
        Assert(GetText(form, "txtDisplay") == "42", "12+30=42");
        return size;
    });
    Check("02-Notepad", () =>
    {
        var asm = CompileSample("02-Notepad", out var size);
        var notes = asm.GetType("Notes")!;
        CallStatic(notes, "SaveNote", "note.txt", "first\r\nsecond");
        var loaded = (string)CallStatic(notes, "LoadNote", "note.txt")!;
        Assert(loaded == "first\r\nsecond", "roundtrip: " + loaded);
        return size;
    });
    Check("03-TodoList", () =>
    {
        var asm = CompileSample("03-TodoList", out var size);
        var form = NewForm(asm, "Form1");
        SetText(form, "txtNew", "task1");
        Call(form, "cmdAdd_Click");
        SetText(form, "txtNew", "task2");
        Call(form, "cmdAdd_Click");
        var list = Control(form, "lstTasks");
        Assert(list.ListCount == 2, "count 2");
        list.ListIndex = 0;
        Call(form, "cmdRemove_Click");
        Assert(list.ListCount == 1 && list.get_List(0) == "task2", "removed first");
        Call(form, "cmdClear_Click");
        Assert(list.ListCount == 0, "cleared");
        return size;
    });
    Check("04-Clock", () =>
    {
        var asm = CompileSample("04-Clock", out var size);
        var form = NewForm(asm, "Form1");
        Call(form, "Form_Load");
        Assert(Control(form, "lblTime").Caption.Length == 8, "time caption");
        Assert(Control(form, "lblDate").Caption ==
               DateTime.Today.ToString("yyyy-MM-dd"), "date caption");
        return size;
    });
    Check("05-FileCopy", () =>
    {
        var asm = CompileSample("05-FileCopy", out var size);
        var tools = asm.GetType("FileTools")!;
        File.WriteAllText("src.txt", "copy-me");
        CallStatic(tools, "CopyFileVB", "src.txt", "dst.txt");
        Assert((bool)CallStatic(tools, "FileExistsVB", "dst.txt")!, "exists");
        Assert((string)CallStatic(tools, "ReadFileVB", "dst.txt")! == "copy-me", "content");
        Assert(!(bool)CallStatic(tools, "FileExistsVB", "nope.txt")!, "missing");
        return size;
    });
    Check("06-JsonReader", () =>
    {
        var asm = CompileSample("06-JsonReader", out var size);
        var tools = asm.GetType("JsonTools")!;
        var json = (string)CallStatic(tools, "PeopleToJson")!;
        Assert(json == "[\"Alice\",\"Bob\",\"Carol\"]", "json: " + json);
        Assert((string)CallStatic(tools, "JsonFirstName", json)! == "Alice", "first");
        Assert((int)CallStatic(tools, "JsonCount", json)! == 3, "count");
        return size;
    });
    Check("07-HttpGet", () =>
    {
        var asm = CompileSample("07-HttpGet", out var size);
        using var server = StartServer(out var port);
        var tools = asm.GetType("HttpTools")!;
        var text = (string)CallStatic(tools, "FetchText", $"http://127.0.0.1:{port}/")!;
        Assert(text == "hello-http", "body: " + text);
        return size;
    });
    Check("08-ArraySort", () =>
    {
        var asm = CompileSample("08-ArraySort", out var size);
        var form = NewForm(asm, "Form1");
        SetText(form, "txtNumbers", "5,2,8,1");
        Call(form, "cmdSort_Click");
        Assert(Control(form, "lblResult").Caption == "1,2,5,8",
            "sorted: " + Control(form, "lblResult").Caption);
        return size;
    });
    Check("09-ErrorHandling", () =>
    {
        var asm = CompileSample("09-ErrorHandling", out var size);
        var errors = asm.GetType("Errors")!;
        var method = errors.GetMethods()
            .Single(m => m.Name == "DivideOrError" &&
                         m.GetParameters()[2].ParameterType.IsByRef);
        object?[] args1 = { 10, 0, 0 };
        var result = (double)method.Invoke(null, args1)!;
        Assert(result == 0 && (int)args1[2]! == 11, "divide by zero err 11");
        object?[] args2 = { 10, 2, 99 };
        result = (double)method.Invoke(null, args2)!;
        Assert(result == 5 && (int)args2[2]! == 0, "10/2=5");
        Assert((int)CallStatic(errors, "OpenMissingErr", "missing-xyz.txt")! == 53,
            "missing file err 53");
        var form = NewForm(asm, "Form1");
        SetText(form, "txtA", "10");
        SetText(form, "txtB", "0");
        Call(form, "cmdDivide_Click");
        Assert(Control(form, "lblResult").Caption == "Error 11", "form shows error");
        return size;
    });
    Check("10-FormNavigation", () =>
    {
        var asm = CompileSample("10-FormNavigation", out var size);
        var nav = asm.GetType("Nav")!;
        var current = nav.GetField("CurrentForm")!;
        var form1 = NewForm(asm, "Form1");
        Call(form1, "cmdOpenDetail_Click");
        Assert((string)current.GetValue(null)! == "Form2", "navigated to Form2");
        var form2 = NewForm(asm, "Form2");
        Call(form2, "cmdBack_Click");
        Assert((string)current.GetValue(null)! == "Form1", "back to Form1");
        return size;
    });
}
finally
{
    Environment.CurrentDirectory = oldDir;
    try { Directory.Delete(tempDir, recursive: true); } catch { }
}

Console.WriteLine(failures == 0
    ? "Samples: 10/10 passed"
    : $"Samples: {10 - failures}/10 passed, {failures} failed");
return failures;

void Check(string name, Func<int> body)
{
    VB7.VBFile.CloseAll();
    VB7.VB.Err.Clear();
    try
    {
        var size = body();
        Console.WriteLine($"PASS {name} (dll {size:N0} bytes)");
    }
    catch (Exception ex)
    {
        failures++;
        var inner = ex is TargetInvocationException { InnerException: { } e } ? e : ex;
        Console.WriteLine($"FAIL {name}: {inner.GetType().Name}: {inner.Message.Split('\n')[0]}");
    }
}

Assembly CompileSample(string dirName, out int dllSize)
{
    var dir = Path.Combine(examplesDir, dirName);
    var vbp = Directory.GetFiles(dir, "*.vbp").Single();
    var inputs = new List<ModuleInput>();
    var assemblyName = dirName;
    foreach (var rawLine in File.ReadAllLines(vbp))
    {
        var line = rawLine.Trim();
        var eq = line.IndexOf('=');
        if (eq < 0) continue;
        var key = line[..eq].Trim().ToLowerInvariant();
        var value = line[(eq + 1)..].Trim().Trim('"');
        switch (key)
        {
            case "name":
                assemblyName = value;
                break;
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
    var result = VbCompiler.CompileProject(inputs, assemblyName);
    dllSize = result.Dll.Length;
    var context = new AssemblyLoadContext(dirName, isCollectible: true);
    using var stream = new MemoryStream(result.Dll);
    return context.LoadFromStream(stream);
}

static object NewForm(Assembly asm, string name) =>
    Activator.CreateInstance(asm.GetType(name)!)!;

static VB7.VBControl Control(object form, string name) =>
    (VB7.VBControl)form.GetType().GetField(name)!.GetValue(form)!;

static void SetText(object form, string name, string text) =>
    Control(form, name).Text = text;

static string GetText(object form, string name) => Control(form, name).Text;

static object? Call(object target, string method, params object?[] args) =>
    target.GetType()
        .GetMethod(method, BindingFlags.Public | BindingFlags.NonPublic |
                           BindingFlags.Instance)!
        .Invoke(target, args);

static object? CallStatic(Type type, string method, params object?[] args) =>
    type.GetMethod(method, BindingFlags.Public | BindingFlags.NonPublic |
                           BindingFlags.Static)!
        .Invoke(null, args);

static void Assert(bool condition, string what)
{
    if (!condition) throw new InvalidOperationException("assert failed: " + what);
}

static System.Net.HttpListener StartServer(out int port)
{
    var probe = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
    probe.Start();
    port = ((System.Net.IPEndPoint)probe.LocalEndpoint).Port;
    probe.Stop();
    var listener = new System.Net.HttpListener();
    listener.Prefixes.Add($"http://127.0.0.1:{port}/");
    listener.Start();
    _ = Task.Run(async () =>
    {
        while (listener.IsListening)
        {
            System.Net.HttpListenerContext context;
            try { context = await listener.GetContextAsync(); }
            catch { break; }
            var bytes = System.Text.Encoding.UTF8.GetBytes("hello-http");
            context.Response.ContentLength64 = bytes.Length;
            await context.Response.OutputStream.WriteAsync(bytes);
            context.Response.Close();
        }
    });
    return listener;
}
