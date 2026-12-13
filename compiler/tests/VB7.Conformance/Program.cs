using System.Reflection;
using System.Runtime.Loader;
using VB7.Compiler;

// Conformance harness (roadmap phase 1 acceptance check).
// Each case is a VB6 snippet adapted from the interpreter test suite's
// behavior (the spec). It is compiled with vb7c's core, loaded, run,
// and its console output compared with the expected text.
// Failures are listed, never hidden. Exit code = number of failures.

var cases = Cases.All.Concat(Cases.Phase2).Concat(Cases.Phase3)
    .Concat(Cases.Phase4).Concat(Cases.Phase5).ToList();
var passed = 0;
var failures = new List<string>();

foreach (var c in cases)
{
    try
    {
        var source = c.Source;
        System.Net.HttpListener? server = null;
        string? tempDir = null;
        var oldDir = Environment.CurrentDirectory;
        try
        {
            if (c.Http)
            {
                server = StartEchoServer(out var port);
                source = source.Replace("{PORT}", port.ToString());
            }
            if (c.TempDir)
            {
                tempDir = Directory.CreateDirectory(
                    Path.Combine(Path.GetTempPath(), "vb7case-" + Guid.NewGuid().ToString("N"))).FullName;
                Environment.CurrentDirectory = tempDir;
            }
            var inputs = new List<ModuleInput>
            {
                new(source, "CaseModule", ModuleKind.Standard),
            };
            if (c.Modules is not null) inputs.AddRange(c.Modules);
            CompileResult result;
            try
            {
                result = VbCompiler.CompileProject(inputs, "Case_" + c.Name);
            }
            catch (CompileException ex) when (c.ExpectCompileError is not null)
            {
                if (ex.Message.Contains(c.ExpectCompileError))
                {
                    passed++;
                    Console.WriteLine($"PASS {c.Name} (compile error as expected)");
                    continue;
                }
                throw;
            }
            // Cases share the runtime assembly: reset file table and
            // Err between cases (a real program starts clean).
            VB7.VBFile.CloseAll();
            VB7.VB.Err.Clear();
            VB7.Ado.AdoRuntime.ProviderOverride =
                c.Ado ? new FakeAdoProvider() : null;
            var output = Run(result.Dll, c.Stdin);
        if (Normalize(output) == Normalize(c.Expected))
        {
            passed++;
            Console.WriteLine($"PASS {c.Name}");
        }
        else
        {
            failures.Add(c.Name);
            Console.WriteLine($"FAIL {c.Name}: expected [{Normalize(c.Expected)}] got [{Normalize(output)}]");
        }
        }
        finally
        {
            Environment.CurrentDirectory = oldDir;
            server?.Stop();
            if (tempDir is not null)
            {
                try { Directory.Delete(tempDir, recursive: true); } catch { }
            }
        }
    }
    catch (Exception ex)
    {
        failures.Add(c.Name);
        Console.WriteLine($"FAIL {c.Name}: {ex.GetType().Name}: {FirstLine(ex.Message)}");
    }
}

Console.WriteLine();
Console.WriteLine($"Conformance: {passed}/{cases.Count} passed" +
                  (failures.Count > 0 ? $"; failures: {string.Join(", ", failures)}" : ""));
return failures.Count;

static string Normalize(string s) => s.Replace("\r\n", "\n").Trim();
static string FirstLine(string s) => s.Split('\n')[0];

static string Run(byte[] dll, string? stdin)
{
    var context = new AssemblyLoadContext("case", isCollectible: true);
    try
    {
        using var stream = new MemoryStream(dll);
        var assembly = context.LoadFromStream(stream);
        var program = assembly.GetType("Program")
            ?? throw new InvalidOperationException("No Program entry point generated");
        var main = program.GetMethod("Main", BindingFlags.Public | BindingFlags.Static)
            ?? throw new InvalidOperationException("No Main method generated");

        var oldOut = Console.Out;
        var oldErr = Console.Error;
        var oldIn = Console.In;
        var writer = new StringWriter();
        try
        {
            Console.SetOut(writer);
            Console.SetError(writer);
            if (stdin is not null) Console.SetIn(new StringReader(stdin));
            main.Invoke(null, null);
        }
        finally
        {
            Console.SetOut(oldOut);
            Console.SetError(oldErr);
            Console.SetIn(oldIn);
        }
        return writer.ToString();
    }
    finally
    {
        context.Unload();
    }
}

static System.Net.HttpListener StartEchoServer(out int port)
{
    var listener = new System.Net.HttpListener();
    var probe = new System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0);
    probe.Start();
    port = ((System.Net.IPEndPoint)probe.LocalEndpoint).Port;
    probe.Stop();
    listener.Prefixes.Add($"http://127.0.0.1:{port}/");
    listener.Start();
    _ = Task.Run(async () =>
    {
        while (listener.IsListening)
        {
            System.Net.HttpListenerContext context;
            try { context = await listener.GetContextAsync(); }
            catch { break; }
            var body = await new StreamReader(context.Request.InputStream).ReadToEndAsync();
            var reply = context.Request.Url?.AbsolutePath == "/ctype"
                ? (context.Request.ContentType ?? "").Split(';')[0].Trim()
                : context.Request.HttpMethod == "POST" ? "echo:" + body : "hello-http";
            var bytes = System.Text.Encoding.UTF8.GetBytes(reply);
            context.Response.ContentLength64 = bytes.Length;
            await context.Response.OutputStream.WriteAsync(bytes);
            context.Response.Close();
        }
    });
    return listener;
}

public sealed record Case(string Name, string Source, string Expected, string? Stdin = null,
    List<ModuleInput>? Modules = null, bool TempDir = false, bool Http = false,
    string? ExpectCompileError = null, bool Ado = false);

// In-memory ADO provider for the Phase5 cases: authors table,
// SELECT with optional WHERE col = 'lit' / col = @pN, INSERT /
// UPDATE / DELETE applied to the table, transactions counted.
// "missing" table raises the ADO SQL error number.
public sealed class FakeAdoProvider : VB7.Ado.IAdoProvider
{
    private readonly List<object?[]> _rows = new()
    {
        new object?[] { "172-32-1176", "White", "Johnson", "Menlo Park" },
        new object?[] { "213-46-8915", "Green", "Marjorie", "Oakland" },
        new object?[] { "238-95-7766", "Carson", "Cheryl", "Berkeley" },
    };
    public VB7.Ado.IAdoSession Open(string cs) => new Session(_rows);

    private sealed class Session : VB7.Ado.IAdoSession
    {
        private readonly List<object?[]> Rows;
        public Session(List<object?[]> rows) => Rows = rows;
        private static readonly string[] AllColumns =
            { "au_id", "au_lname", "au_fname", "city" };

        public void Dispose() { }
        public void BeginTransaction() { }
        public void CommitTransaction() { }
        public void RollbackTransaction() { }

        private static void CheckTable(string sql)
        {
            if (sql.Contains("missing", StringComparison.OrdinalIgnoreCase))
                throw new VB7.VBRuntimeException(-2147217900,
                    "Invalid object name 'missing'.",
                    "Microsoft OLE DB Provider for SQL Server");
        }

        public VB7.Ado.AdoTable Query(string sql,
            IReadOnlyList<VB7.Ado.AdoParam> parameters)
        {
            CheckTable(sql);
            var selectPart = sql[..sql.IndexOf(" FROM ",
                StringComparison.OrdinalIgnoreCase)];
            var cols = selectPart["SELECT".Length..].Split(',')
                .Select(c => c.Trim()).ToList();
            if (cols.Count == 1 && cols[0] == "*") cols = AllColumns.ToList();
            var rows = Rows.AsEnumerable();
            var whereAt = sql.IndexOf(" WHERE ",
                StringComparison.OrdinalIgnoreCase);
            if (whereAt >= 0)
            {
                var cond = sql[(whereAt + 7)..].Trim();
                var eq = cond.IndexOf('=');
                var col = cond[..eq].Trim();
                var raw = cond[(eq + 1)..].Trim();
                object? want = raw.StartsWith("@")
                    ? parameters.First(p => p.Name == raw).Value
                    : raw.Trim('\'');
                var idx = Array.IndexOf(AllColumns, col);
                rows = rows.Where(r => Equals(r[idx], want));
            }
            var table = new VB7.Ado.AdoTable();
            foreach (var col in cols)
            {
                table.Columns.Add(col);
                table.ColumnTypes.Add(typeof(string));
            }
            foreach (var row in rows)
                table.Rows.Add(cols.Select(c =>
                    row[Array.IndexOf(AllColumns, c)]).ToArray());
            return table;
        }

        public int Execute(string sql,
            IReadOnlyList<VB7.Ado.AdoParam> parameters)
        {
            CheckTable(sql);
            var upper = sql.ToUpperInvariant();
            if (upper.StartsWith("INSERT INTO"))
            {
                var colsPart = sql[(sql.IndexOf('(') + 1)..sql.IndexOf(')')];
                var cols = colsPart.Split(',').Select(c =>
                    c.Trim().Trim('[', ']')).ToList();
                var row = new object?[AllColumns.Length];
                for (var i = 0; i < cols.Count; i++)
                    row[Array.IndexOf(AllColumns, cols[i])] =
                        parameters[i].Value;
                Rows.Add(row);
                return 1;
            }
            if (upper.StartsWith("DELETE"))
            {
                var before = Rows.Count;
                Rows.RemoveAll(r => MatchesWhere(sql, r, parameters));
                return before - Rows.Count;
            }
            if (upper.StartsWith("UPDATE"))
            {
                var count = 0;
                foreach (var row in Rows)
                {
                    if (!MatchesWhere(sql, row, parameters)) continue;
                    // SET col = @sN / 'lit' pairs before WHERE.
                    var setPart = sql[(upper.IndexOf(" SET ") + 5)..
                        upper.IndexOf(" WHERE ")];
                    foreach (var pair in setPart.Split(','))
                    {
                        var eq = pair.IndexOf('=');
                        var col = pair[..eq].Trim().Trim('[', ']');
                        var raw = pair[(eq + 1)..].Trim();
                        row[Array.IndexOf(AllColumns, col)] =
                            raw.StartsWith("@")
                                ? parameters.First(p => p.Name == raw).Value
                                : raw.Trim('\'');
                    }
                    count++;
                }
                return count;
            }
            return 0;
        }

        private static bool MatchesWhere(string sql, object?[] row,
            IReadOnlyList<VB7.Ado.AdoParam> parameters)
        {
            var whereAt = sql.IndexOf(" WHERE ",
                StringComparison.OrdinalIgnoreCase);
            if (whereAt < 0) return true;
            foreach (var cond in sql[(whereAt + 7)..].Split(
                         new[] { " AND " }, StringSplitOptions.None))
            {
                var c = cond.Trim();
                if (c.EndsWith("IS NULL", StringComparison.OrdinalIgnoreCase))
                {
                    var col = c[..^7].Trim().Trim('[', ']');
                    if (row[Array.IndexOf(AllColumns, col)] is not null)
                        return false;
                    continue;
                }
                var eq = c.IndexOf('=');
                var column = c[..eq].Trim().Trim('[', ']');
                var raw = c[(eq + 1)..].Trim();
                object? want = raw.StartsWith("@")
                    ? parameters.First(p => p.Name == raw).Value
                    : raw.Trim('\'');
                if (!Equals(row[Array.IndexOf(AllColumns, column)], want))
                    return false;
            }
            return true;
        }
    }
}

public static partial class Cases
{
    private static Case C(string name, string body, string expected, string? stdin = null) =>
        new(name, "Option Explicit\n\nPublic Sub Main()\n" + body + "\nEnd Sub\n", expected, stdin);

    private static Case Full(string name, string source, string expected, string? stdin = null) =>
        new(name, source, expected, stdin);

    public static readonly List<Case> All = new()
    {
        C("Arithmetic", """
            Dim a As Long
            Dim b As Long
            a = 7
            b = 3
            Debug.Print a + b * 2
            Debug.Print (a + b) * 2
            """, "13\n20"),
        C("IntDivisionMod", """
            Debug.Print 17 \ 5
            Debug.Print 17 Mod 5
            Debug.Print 7 / 2
            """, "3\n2\n3.5"),
        C("Concat", """
            Dim s As String
            s = "VB" & 7 & "!"
            Debug.Print s
            Debug.Print "a" + "b"
            """, "VB7!\nab"),
        C("ComparisonLogic", """
            Dim x As Long
            x = 5
            Debug.Print x > 3 And x < 10
            Debug.Print x = 5 Or x = 6
            Debug.Print Not (x = 5)
            """, "True\nTrue\nFalse"),
        C("IfElseIfElse", """
            Dim n As Long
            n = 2
            If n = 1 Then
                Debug.Print "one"
            ElseIf n = 2 Then
                Debug.Print "two"
            Else
                Debug.Print "other"
            End If
            """, "two"),
        C("SelectCase", """
            Dim n As Long
            n = 7
            Select Case n
                Case 1
                    Debug.Print "one"
                Case 5 To 10
                    Debug.Print "mid"
                Case Is > 100
                    Debug.Print "big"
                Case Else
                    Debug.Print "other"
            End Select
            """, "mid"),
        C("ForNextStep", """
            Dim i As Long
            Dim total As Long
            For i = 1 To 10 Step 3
                total = total + i
            Next i
            Debug.Print total
            For i = 5 To 1 Step -2
                Debug.Print i
            Next
            """, "22\n5\n3\n1"),
        C("DoWhileLoop", """
            Dim i As Long
            i = 0
            Do While i < 3
                i = i + 1
            Loop
            Debug.Print i
            Do
                i = i - 1
            Loop Until i = 0
            Debug.Print i
            """, "3\n0"),
        C("WhileWend", """
            Dim i As Long
            i = 1
            While i <= 4
                i = i * 2
            Wend
            Debug.Print i
            """, "8"),
        C("ExitFor", """
            Dim i As Long
            For i = 1 To 100
                If i = 3 Then Exit For
            Next
            Debug.Print i
            """, "3"),
        Full("FunctionReturn", """
            Option Explicit
            Public Function Add(ByVal a As Long, ByVal b As Long) As Long
                Add = a + b
            End Function
            Public Sub Main()
                Debug.Print Add(20, 22)
            End Sub
            """, "42"),
        Full("Recursion", """
            Option Explicit
            Public Function Fact(ByVal n As Long) As Long
                If n <= 1 Then
                    Fact = 1
                Else
                    Fact = n * Fact(n - 1)
                End If
            End Function
            Public Sub Main()
                Debug.Print Fact(5)
            End Sub
            """, "120"),
        Full("ByRefDefault", """
            Option Explicit
            Public Sub Inc(x As Long)
                x = x + 1
            End Sub
            Public Sub Main()
                Dim v As Long
                v = 10
                Inc v
                Debug.Print v
                Inc ByVal v
                Debug.Print v
            End Sub
            """, "11\n11"),
        Full("OptionalParam", """
            Option Explicit
            Public Function Greet(ByVal name As String, Optional ByVal punct As String = "!") As String
                Greet = "Hi " & name & punct
            End Function
            Public Sub Main()
                Debug.Print Greet("VB7")
                Debug.Print Greet("VB7", "?")
            End Sub
            """, "Hi VB7!\nHi VB7?"),
        Full("ParamArray", """
            Option Explicit
            Public Function SumAll(ParamArray nums() As Variant) As Long
                Dim i As Long
                Dim total As Long
                For i = LBound(nums) To UBound(nums)
                    total = total + CLng(nums(i))
                Next
                SumAll = total
            End Function
            Public Sub Main()
                Debug.Print SumAll(1, 2, 3, 4)
                Debug.Print SumAll()
            End Sub
            """, "10\n0"),
        C("ArrayBounds", """
            Dim a(1 To 3) As Long
            a(1) = 10
            a(2) = 20
            a(3) = 30
            Debug.Print LBound(a) & "," & UBound(a) & "," & (a(1) + a(2) + a(3))
            """, "1,3,60"),
        C("ReDimPreserve", """
            Dim a() As Long
            ReDim a(2)
            a(0) = 1
            a(1) = 2
            a(2) = 3
            ReDim Preserve a(4)
            a(4) = 5
            Debug.Print UBound(a) & ":" & a(0) & a(1) & a(2) & a(4)
            """, "4:1235"),
        C("Array2D", """
            Dim m(1 To 2, 1 To 2) As Long
            m(1, 1) = 1
            m(1, 2) = 2
            m(2, 1) = 3
            m(2, 2) = 4
            Debug.Print m(1, 1) + m(1, 2) + m(2, 1) + m(2, 2)
            Debug.Print UBound(m, 2)
            """, "10\n2"),
        Full("ConstDecl", """
            Option Explicit
            Public Const MaxCount As Long = 100
            Public Sub Main()
                Const Greeting As String = "hello"
                Debug.Print Greeting & " " & MaxCount
            End Sub
            """, "hello 100"),
        Full("EnumDecl", """
            Option Explicit
            Public Enum Color
                Red = 1
                Green
                Blue = 10
            End Enum
            Public Sub Main()
                Dim c As Color
                c = Green
                Debug.Print CLng(c)
                Debug.Print CLng(Blue)
            End Sub
            """, "2\n10"),
        Full("UserType", """
            Option Explicit
            Public Type Point
                X As Long
                Y As Long
                Name As String
            End Type
            Public Sub Main()
                Dim p As Point
                p.X = 3
                p.Y = 4
                p.Name = "origin-ish"
                Debug.Print p.X + p.Y
                Debug.Print p.Name
            End Sub
            """, "7\norigin-ish"),
        C("StringBuiltins", """
            Debug.Print Len("hello")
            Debug.Print Left("hello", 2) & Right("hello", 2) & Mid("hello", 2, 3)
            Debug.Print Trim("  x  ") & UCase("ab") & LCase("CD")
            """, "5\nheloell\nxABcd"),
        C("InStrReplace", """
            Debug.Print InStr("hello world", "world")
            Debug.Print InStr(3, "abcabc", "b")
            Debug.Print Replace("aaa", "a", "b", 1, 2)
            """, "7\n5\nbba"),
        C("SplitJoin", """
            Dim parts() As String
            parts = Split("a,b,c", ",")
            Debug.Print UBound(parts)
            Debug.Print Join(parts, "-")
            """, "2\na-b-c"),
        C("Conversions", """
            Debug.Print CInt(2.5)
            Debug.Print CInt(3.5)
            Debug.Print CLng("42") + 1
            Debug.Print CStr(1.5)
            Debug.Print Val("12.5kg")
            Debug.Print Str(5)
            """, "2\n4\n43\n1.5\n12.5\n 5"),
        C("MathBuiltins", """
            Debug.Print Abs(-3)
            Debug.Print Int(-1.5)
            Debug.Print Fix(-1.5)
            Debug.Print Sqr(16)
            Debug.Print Round(2.5)
            Debug.Print Round(3.14159, 2)
            """, "3\n-2\n-1\n4\n2\n3.14"),
        C("DateBuiltins", """
            Dim d As Date
            d = DateSerial(2026, 12, 12)
            Debug.Print Year(d) & "-" & Month(d) & "-" & Day(d)
            Debug.Print Day(DateAdd("d", 5, d))
            Debug.Print DateDiff("d", d, DateAdd("d", 10, d))
            """, "2026-12-12\n17\n10"),
        C("ConditionalBuiltins", """
            Debug.Print IIf(1 > 0, "yes", "no")
            Debug.Print Choose(2, "a", "b", "c")
            Debug.Print Switch(False, "x", True, "y")
            """, "yes\nb\ny"),
        C("FormatBuiltin", """
            Debug.Print Format(1234.5, "#,##0.00")
            Debug.Print Format(0.25, "0%")
            """, "1,234.50\n25%"),
        C("Checks", """
            Debug.Print IsNumeric("12.3")
            Debug.Print IsNumeric("abc")
            Debug.Print IsDate("2026-12-12")
            """, "True\nFalse\nTrue"),
        C("VariantVar", """
            Dim v As Variant
            v = 5
            v = v + 3
            Debug.Print v
            v = "text"
            Debug.Print v
            """, "8\ntext"),
        Full("ModuleField", """
            Option Explicit
            Private counter As Long
            Public Sub Bump()
                counter = counter + 1
            End Sub
            Public Sub Main()
                Bump
                Bump
                Debug.Print counter
            End Sub
            """, "2"),
        C("MsgBoxStub", """
            MsgBox "done"
            """, "done"),
        C("InputBoxStub", """
            Dim s As String
            s = InputBox("name?")
            Debug.Print "got:" & s
            """, "name?got:hello", stdin: "hello\n"),
        C("NestedLoops", """
            Dim i As Long
            Dim j As Long
            Dim total As Long
            For i = 1 To 3
                For j = 1 To 3
                    total = total + i * j
                Next
            Next
            Debug.Print total
            """, "36"),
        C("StringCompare", """
            Debug.Print "apple" < "banana"
            Debug.Print "abc" = "abc"
            Debug.Print "abc" <> "abd"
            """, "True\nTrue\nTrue"),
        C("ArrayFunction", """
            Dim a() As Variant
            a = Array(10, 20, 30)
            Debug.Print UBound(a) & ":" & a(1)
            """, "2:20"),
        C("ChrAscSpace", """
            Debug.Print Chr(65) & Asc("B")
            Debug.Print "[" & Space(3) & "]"
            Debug.Print String(3, "*")
            """, "A66\n[   ]\n***"),
    };
}
