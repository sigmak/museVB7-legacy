using System.Globalization;
using System.Reflection;
using System.Text;

namespace VB7.Compiler;

/// <summary>Code generation options. WinForms=false is the headless
/// phase-2 mode (VBControl stubs); WinForms=true generates real
/// WinForms forms and a Program.Main running StartupForm (or Sub Main
/// when StartupForm is null).</summary>
public sealed record CodeGenOptions(
    bool WinForms = false,
    string? StartupForm = null,
    // External .NET reference assemblies (full paths). Their types
    // join the DotNet allow-list (the project opted in by adding the
    // reference) and their controls can appear on forms.
    IReadOnlyList<string>? ReferenceAssemblies = null,
    IReadOnlyList<CustomControlInfo>? CustomControls = null,
    // Icons embedded as manifest resources by the compiler:
    // HasProjectIcon = VB7.ProjectIcon.ico present (forms without
    // their own icon use it); FormIconForms = form names with a
    // VB7.FormIcon.<Form>.ico resource (VB7Icon .frm property).
    bool HasProjectIcon = false,
    IReadOnlyCollection<string>? FormIconForms = null);

/// <summary>
/// Semantic analysis + C# code generation, roadmap phases 1-2.
///
/// Phase 2 additions over phase 1:
///  - Multiple modules: standard modules -> static classes, class
///    modules -> C# classes (+ generated interface for Implements),
///    form code parts -> classes with headless control stubs
///    (WinForms is phase 3).
///  - On Error / Err / Resume lowered to a per-procedure state
///    machine over top-level statements — the same granularity as the
///    interpreter spec. Resume Next additionally wraps nested
///    statements so a failing statement inside a loop is skipped
///    without aborting the loop.
///  - File I/O statements -> VB7.VBFile runtime calls.
///  - DotNet.Call/New/Invoke/CallGeneric with string-literal type
///    names lowered to direct C# calls at compile time (no
///    reflection, no trim descriptor). Run-time-assembled names fall
///    back to VB7.VBNet reflection helpers with interpreter error
///    mapping (429/438/450/440).
/// Unsupported constructs raise CompileException, never silent
/// mis-generation.
///
/// Phase 3A: with <see cref="CodeGenOptions.WinForms"/> form modules
/// generate real WinForms classes (WinFormsCodeGen.cs) deriving from
/// VB7.WinForms.VbForm with wrapper-control fields; without it they
/// keep the phase-2 headless VBControl stubs so the conformance and
/// samples harnesses run on any OS.
/// </summary>
public sealed partial class CodeGen
{
    private readonly List<ModuleAst> _modules;
    private readonly CodeGenOptions _options;
    private bool WinForms => _options.WinForms;
    private readonly Dictionary<string, ModuleAst> _standard = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, ModuleAst> _classes = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, ModuleAst> _forms = new(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<string> _implemented = new(StringComparer.OrdinalIgnoreCase);
    private int _temp;

    private sealed record Symbol(
        string Name, VbType Type, int Dims, string Kind,
        string? RefType = null, ModuleAst? Owner = null, bool IsPublic = true);

    /// <summary>Per-procedure generation context.</summary>
    private sealed class Ctx
    {
        public required ModuleAst Module;
        public required ProcDecl Proc;
        public Dictionary<string, Symbol> Scope = new(StringComparer.OrdinalIgnoreCase);
        public List<(string Temp, Symbol Sym)> WithStack = new();
        public bool UsesErrorHandling;
        public bool SubCallAllowed;
        public Dictionary<string, int> Labels = new(StringComparer.OrdinalIgnoreCase);
    }

    private static readonly HashSet<string> BuiltIns = new(StringComparer.OrdinalIgnoreCase)
    {
        "Len","Left","Right","Mid","Trim","LTrim","RTrim","UCase","LCase",
        "InStr","InStrRev","Replace","Split","Join","Space","String","Chr","Asc","StrReverse",
        "Val","Str","Hex","Oct","CStr","CInt","CLng","CDbl","CSng","CByte","CBool","CDate","CVar",
        "IsNumeric","IsDate","IsNull","IsEmpty","IsArray","IsObject","VarType","TypeName",
        "Abs","Int","Fix","Sqr","Round","Sgn","Sin","Cos","Tan","Atn","Exp","Log","Rnd","Randomize",
        "Now","Date","Time","Year","Month","Day","Hour","Minute","Second","Weekday",
        "DateSerial","TimeSerial","DateAdd","DateDiff","Format",
        "IIf","Choose","Switch","UBound","LBound","Array","MsgBox","InputBox",
        "EOF","FreeFile","Tab","Spc","RGB","QBColor","LoadPicture",
    };

    private static readonly Dictionary<string, string> VbConstants = new(StringComparer.OrdinalIgnoreCase)
    {
        ["vbCrLf"] = "\"\\r\\n\"", ["vbCr"] = "\"\\r\"", ["vbLf"] = "\"\\n\"",
        ["vbTab"] = "\"\\t\"", ["vbNewLine"] = "\"\\r\\n\"", ["vbNullString"] = "\"\"",
        ["vbOK"] = "1", ["vbCancel"] = "2", ["vbYes"] = "6", ["vbNo"] = "7",
        ["vbOKOnly"] = "0", ["vbYesNo"] = "4", ["vbYesNoCancel"] = "3",
        ["vbOKCancel"] = "1", ["vbAbortRetryIgnore"] = "2",
        ["vbCritical"] = "16", ["vbQuestion"] = "32",
        ["vbExclamation"] = "48", ["vbInformation"] = "64",
        ["vbChecked"] = "1", ["vbUnchecked"] = "0", ["vbGrayed"] = "2",
        ["vbBlack"] = "0", ["vbRed"] = "255", ["vbGreen"] = "65280",
        ["vbYellow"] = "65535", ["vbBlue"] = "16711680",
        ["vbMagenta"] = "16711935", ["vbCyan"] = "16776960", ["vbWhite"] = "16777215",
        ["vbNullChar"] = "\"\\0\"", ["vbBack"] = "\"\\b\"",
        ["vbFormFeed"] = "\"\\f\"", ["vbVerticalTab"] = "\"\\v\"",
        ["vbMsgBoxHelpButton"] = "16384", ["vbMsgBoxSetForeground"] = "65536",
        ["vbMsgBoxRight"] = "524288", ["vbMsgBoxRtlReading"] = "1048576",
        ["vbDefaultButton1"] = "0", ["vbDefaultButton2"] = "256",
        ["vbDefaultButton3"] = "512", ["vbDefaultButton4"] = "768",
        ["vbApplicationModal"] = "0", ["vbSystemModal"] = "4096",
        // ADO (ADODB) constants, built in like the vb* ones.
        ["adOpenForwardOnly"] = "0", ["adOpenKeyset"] = "1",
        ["adOpenDynamic"] = "2", ["adOpenStatic"] = "3",
        ["adLockReadOnly"] = "1", ["adLockPessimistic"] = "2",
        ["adLockOptimistic"] = "3", ["adLockBatchOptimistic"] = "4",
        ["adCmdText"] = "1", ["adCmdTable"] = "2",
        ["adCmdStoredProc"] = "4", ["adCmdUnknown"] = "8",
        ["adParamInput"] = "1", ["adParamOutput"] = "2",
        ["adParamInputOutput"] = "3", ["adParamReturnValue"] = "4",
        ["adStateClosed"] = "0", ["adStateOpen"] = "1",
        ["adUseServer"] = "2", ["adUseClient"] = "3",
        ["adVarChar"] = "200", ["adVarWChar"] = "202",
        ["adInteger"] = "3", ["adBigInt"] = "20",
        ["adDouble"] = "5", ["adBoolean"] = "11",
        ["adDate"] = "7", ["adDBTimeStamp"] = "135",
        ["adDecimal"] = "14", ["adCurrency"] = "6",
    };

    public CodeGen(List<ModuleAst> modules, CodeGenOptions? options = null)
    {
        _modules = modules;
        _options = options ?? new CodeGenOptions();
        foreach (var m in modules)
        {
            switch (m.Kind)
            {
                case ModuleKind.Class: _classes[m.Name] = m; break;
                case ModuleKind.Form: _forms[m.Name] = m; break;
                default: _standard[m.Name] = m; break;
            }
            foreach (var impl in m.Implements ?? new List<string>())
                _implemented.Add(impl);
        }
        ValidateTypes();
    }

    public CodeGen(ModuleAst module) : this(new List<ModuleAst> { module }) { }

    private bool IsClassType(string? name) => name is not null && _classes.ContainsKey(name);
    private bool IsFormType(string? name) => name is not null && _forms.ContainsKey(name);

    // ADODB.* built-in types (no reference needed in VB6 code):
    // mapped to VB7.Ado.* in VB7.Runtime. UsesAdo tells vb7c to add
    // the Microsoft.Data.SqlClient package to the publish project.
    private static readonly Dictionary<string, string> AdoTypes =
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["ADODB.Connection"] = "VB7.Ado.Connection",
            ["ADODB.Recordset"] = "VB7.Ado.Recordset",
            ["ADODB.Command"] = "VB7.Ado.Command",
            ["ADODB.Parameter"] = "VB7.Ado.Parameter",
            ["ADODB.Parameters"] = "VB7.Ado.Parameters",
            ["ADODB.Field"] = "VB7.Ado.Field",
            ["ADODB.Fields"] = "VB7.Ado.Fields",
            ["ADODB.Error"] = "VB7.Ado.Error",
            ["ADODB.Errors"] = "VB7.Ado.Errors",
        };
    private static bool IsAdoType(string? name) =>
        name is not null && AdoTypes.ContainsKey(name);
    private static string AdoCsName(string name) => AdoTypes[name];
    public bool UsesAdo { get; private set; }

    private void ValidateTypes()
    {
        void Check(VbType t, ModuleAst owner)
        {
            if (t.Kind == VbTypeKind.UserType && t.Name is not null &&
                !IsClassType(t.Name) && !IsFormType(t.Name) &&
                !IsAdoType(t.Name) &&
                !_modules.Any(m => m.Types.Any(x =>
                    string.Equals(x.Name, t.Name, StringComparison.OrdinalIgnoreCase))) &&
                !_modules.Any(m => m.Enums.Any(x =>
                    string.Equals(x.Name, t.Name, StringComparison.OrdinalIgnoreCase))))
                throw new CompileException($"Unknown type '{t.Name}' in module {owner.Name}");
        }
        foreach (var m in _modules)
        {
            foreach (var f in m.Fields) Check(f.Type, m);
            foreach (var p in m.Procs)
            {
                Check(p.ReturnType, m);
                foreach (var par in p.Params) Check(par.Type, m);
            }
            foreach (var t in m.Types)
                foreach (var f in t.Fields) Check(f.Type, m);
            foreach (var impl in m.Implements ?? new List<string>())
                if (!_classes.ContainsKey(impl))
                    throw new CompileException(
                        $"Implements {impl}: no class module named '{impl}' in the project");
        }
    }

    private static VbType InferConstType(Expr e) => e is LiteralExpr lit ? lit.Type : VbType.Variant;

    private string CsType(VbType t, int dims = 0)
    {
        var elem = t.Kind switch
        {
            VbTypeKind.Boolean => "bool",
            VbTypeKind.Byte => "byte",
            VbTypeKind.Integer => "short",
            VbTypeKind.Long => "int",
            VbTypeKind.Single => "float",
            VbTypeKind.Double => "double",
            VbTypeKind.Currency => "decimal",
            VbTypeKind.String => "string",
            VbTypeKind.Date => "System.DateTime",
            VbTypeKind.Variant or VbTypeKind.Object => "object",
            // A class that someone Implements is used through its
            // generated interface, so interface-typed variables accept
            // implementing instances (VB6 Implements dispatch).
            VbTypeKind.UserType or VbTypeKind.EnumType =>
                IsAdoType(t.Name) ? AdoCsName(t.Name!)
                : OcxWrapperTypeFor(t.Name) is { } ocxType ? ocxType
                : t.Name is not null && _implemented.Contains(t.Name) ? "I" + t.Name : t.Name!,
            VbTypeKind.Void => "void",
            _ => "object",
        };
        return dims switch
        {
            0 => elem,
            1 => $"VB7.VBArray<{elem}>",
            2 => $"VB7.VBArray2<{elem}>",
            _ => throw new CompileException("Arrays with more than 2 dimensions are not supported"),
        };
    }

    private string DefaultValue(VbType t) => t.Kind switch
    {
        VbTypeKind.String => "\"\"",
        VbTypeKind.Boolean => "false",
        VbTypeKind.Date => "VB7.VB.ZeroDate",
        VbTypeKind.Variant => "VB7.VB.Empty",
        VbTypeKind.Object => "null",
        VbTypeKind.UserType => IsClassType(t.Name) || IsFormType(t.Name) ||
                               IsAdoType(t.Name) ||
                               OcxWrapperTypeFor(t.Name) is not null
            ? "null"
            : $"new {t.Name}()",
        _ => "0",
    };

    // Bounds null = scalar; empty list = Dim a() dynamic 1-D array.
    private static int DimsOf(List<(Expr? Lower, Expr Upper)>? bounds, VbType type) =>
        bounds is null ? (type.IsArray ? 1 : 0) : Math.Max(1, bounds.Count);

    public string Generate()
    {
        var sb = new StringBuilder();
        sb.AppendLine("// Generated by vb7c from VB6 source. Do not edit by hand.");
        sb.AppendLine("using System;");
        sb.AppendLine();

        foreach (var m in _modules)
        {
            foreach (var e in m.Enums)
            {
                sb.AppendLine($"public enum {e.Name}");
                sb.AppendLine("{");
                foreach (var (mName, value) in e.Members)
                    sb.AppendLine(value is null ? $"    {mName}," : $"    {mName} = {GenConstExpr(value, m)},");
                sb.AppendLine("}");
                sb.AppendLine();
            }
            foreach (var t in m.Types)
            {
                sb.AppendLine($"public struct {t.Name}");
                sb.AppendLine("{");
                foreach (var (fName, fType, bounds) in t.Fields)
                    sb.AppendLine($"    public {CsType(fType, DimsOf(bounds, fType))} {fName};");
                sb.AppendLine($"    public {t.Name}()");
                sb.AppendLine("    {");
                foreach (var (fName, fType, bounds) in t.Fields)
                    sb.AppendLine(bounds is { Count: > 0 }
                        ? $"        {fName} = {NewArray(fType, bounds, EmptyCtx(m))};"
                        : $"        {fName} = {DefaultValue(fType)};");
                sb.AppendLine("    }");
                sb.AppendLine("}");
                sb.AppendLine();
            }
        }

        // Interfaces for implemented class modules.
        foreach (var name in _implemented)
            GenInterface(sb, _classes[name]);

        foreach (var m in _modules)
            GenModule(sb, m);

        var mainModule = _modules.FirstOrDefault(m =>
            m.Kind == ModuleKind.Standard &&
            m.Procs.Any(p => p.Kind == ProcKind.Sub &&
                string.Equals(p.Name, "Main", StringComparison.OrdinalIgnoreCase)));
        if (WinForms && _options.StartupForm is { } startup)
        {
            // .vbp Startup=<Form>: WinForms message loop on the VB6
            // default instance of the startup form.
            if (!_forms.TryGetValue(startup, out var startupModule))
                throw new CompileException(
                    $"Startup form '{startup}' is not a form in the project");
            sb.AppendLine("public static class Program");
            sb.AppendLine("{");
            sb.AppendLine("    [System.STAThread]");
            sb.AppendLine("    public static void Main()");
            sb.AppendLine("    {");
            sb.AppendLine("        System.Windows.Forms.Application.SetHighDpiMode(" +
                          "System.Windows.Forms.HighDpiMode.PerMonitorV2);");
            sb.AppendLine("        System.Windows.Forms.Application.EnableVisualStyles();");
            sb.AppendLine("        System.Windows.Forms.Application.SetCompatibleTextRenderingDefault(false);");
            sb.AppendLine($"        System.Windows.Forms.Application.Run({startupModule.Name}.Default);");
            sb.AppendLine("    }");
            sb.AppendLine("}");
        }
        else if (mainModule is not null)
        {
            sb.AppendLine("public static class Program");
            sb.AppendLine("{");
            sb.AppendLine("    public static int Main()");
            sb.AppendLine("    {");
            sb.AppendLine("        try");
            sb.AppendLine("        {");
            sb.AppendLine($"            {mainModule.Name}.Main();");
            sb.AppendLine("            return 0;");
            sb.AppendLine("        }");
            sb.AppendLine("        catch (VB7.VBRuntimeException ex)");
            sb.AppendLine("        {");
            sb.AppendLine("            System.Console.Error.WriteLine($\"Run-time error '{ex.Number}': {ex.Message}\");");
            sb.AppendLine("            return 1;");
            sb.AppendLine("        }");
            sb.AppendLine("    }");
            sb.AppendLine("}");
        }
        // Generated ActiveX wrappers (WinFormsCodeGen.cs) come last;
        // also decides the made-exe RID from hosted OCX bitness.
        GenActiveXWrappers(sb);
        var generated = sb.ToString();
        UsesAdo = generated.Contains("VB7.Ado.");
        return generated;
    }

    private Ctx EmptyCtx(ModuleAst module) => new()
    {
        Module = module,
        Proc = new ProcDecl("", false, VbType.Void, new(), new(), true),
    };

    private string GenConstExpr(Expr e, ModuleAst module) => e switch
    {
        LiteralExpr lit => LiteralCode(lit),
        UnaryExpr { Op: "-" } u => "-" + GenConstExpr(u.Operand, module),
        BinaryExpr b => $"({GenConstExpr(b.Left, module)} {CsBinaryOp(b.Op)} {GenConstExpr(b.Right, module)})",
        NameExpr n => n.Name,
        _ => throw new CompileException($"Constant expression not supported: {e}"),
    };

    private static string CsBinaryOp(string op) => op switch
    {
        "=" => "==", "<>" => "!=", "&" => "+", "And" => "&", "Or" => "|", "Xor" => "^",
        _ => op,
    };

    private string NewArray(VbType elem, List<(Expr? Lower, Expr Upper)> bounds, Ctx ctx)
    {
        if (bounds.Count == 0)
            return $"new {CsType(elem, 1)}(0, -1, false)";
        if (bounds.Count == 1)
        {
            var (lo, hi) = bounds[0];
            var lower = lo is null ? ctx.Module.OptionBase.ToString() : BoundCode(lo, ctx);
            return $"new {CsType(elem, 1)}({lower}, {BoundCode(hi, ctx)})";
        }
        if (bounds.Count == 2)
        {
            string Lower(Expr? e) => e is null ? ctx.Module.OptionBase.ToString() : BoundCode(e, ctx);
            return $"new {CsType(elem, 2)}({Lower(bounds[0].Lower)}, {BoundCode(bounds[0].Upper, ctx)}, " +
                   $"{Lower(bounds[1].Lower)}, {BoundCode(bounds[1].Upper, ctx)})";
        }
        throw new CompileException("Arrays with more than 2 dimensions are not supported");
    }

    private string BoundCode(Expr e, Ctx ctx) =>
        ConvertCode(GenExpr(e, ctx), Infer(e, ctx), VbType.Long);

    // ---- interfaces / Implements ---------------------------------------
    private void GenInterface(StringBuilder sb, ModuleAst iface)
    {
        sb.AppendLine($"public interface I{iface.Name}");
        sb.AppendLine("{");
        foreach (var group in PropertyGroups(iface))
        {
            var get = group.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
            var let = group.FirstOrDefault(p => p.Kind == ProcKind.PropertyLet);
            var set = group.FirstOrDefault(p => p.Kind == ProcKind.PropertySet);
            var name = group[0].Name;
            var indexed = (get?.Params.Count ?? 0) > 0;
            if (indexed)
            {
                if (get is not null)
                    sb.AppendLine($"    {CsType(get.ReturnType)} get_{name}({ParamList(get, iface, forInterface: true)});");
                var setter = let ?? set;
                if (setter is not null)
                    sb.AppendLine($"    void set_{name}({ParamList(setter, iface, forInterface: true)});");
            }
            else
            {
                var type = get?.ReturnType ?? (let ?? set)!.Params[^1].Type;
                var accessors = (get is not null ? "get; " : "") +
                                (let is not null || set is not null ? "set; " : "");
                sb.AppendLine($"    {CsType(type)} {name} {{ {accessors}}}");
            }
        }
        foreach (var proc in iface.Procs.Where(p =>
                     p.IsPublic && p.Kind is ProcKind.Sub or ProcKind.Function))
        {
            var returnType = proc.Kind == ProcKind.Function ? CsType(proc.ReturnType) : "void";
            sb.AppendLine($"    {returnType} {proc.Name}({ParamList(proc, iface, forInterface: true)});");
        }
        sb.AppendLine("}");
        sb.AppendLine();
    }

    private static List<List<ProcDecl>> PropertyGroups(ModuleAst module) =>
        module.Procs
            .Where(p => p.Kind is ProcKind.PropertyGet or ProcKind.PropertyLet or ProcKind.PropertySet)
            .GroupBy(p => p.Name, StringComparer.OrdinalIgnoreCase)
            .Select(g => g.ToList())
            .ToList();

    /// <summary>
    /// Untyped (Variant) parameters that are indexed in the body are
    /// arrays in VB6 (BubbleSort(arr)); generate a generic method
    /// over VBArray&lt;T&gt; so any element type can be passed.
    /// </summary>
    private static Dictionary<string, string> VariantArrayParams(ProcDecl proc)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var indexed = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void ScanExpr(Expr? e)
        {
            switch (e)
            {
                case CallExpr c:
                    if (c.Target is NameExpr n) indexed.Add(n.Name);
                    ScanExpr(c.Target);
                    foreach (var a in c.Args) ScanExpr(a.Value);
                    break;
                case MemberExpr m: ScanExpr(m.Target); break;
                case BinaryExpr b: ScanExpr(b.Left); ScanExpr(b.Right); break;
                case UnaryExpr u: ScanExpr(u.Operand); break;
            }
        }
        void ScanStmts(List<Stmt> body)
        {
            foreach (var stmt in body)
            {
                switch (stmt)
                {
                    case AssignStmt a: ScanExpr(a.Target); ScanExpr(a.Value); break;
                    case SetStmt a: ScanExpr(a.Target); ScanExpr(a.Value); break;
                    case CallStmt c: ScanExpr(c.Call); break;
                    case DebugPrintStmt d: foreach (var a in d.Args) ScanExpr(a); break;
                    case IfStmt i:
                        foreach (var (cond, b) in i.Branches) { ScanExpr(cond); ScanStmts(b); }
                        if (i.Else is not null) ScanStmts(i.Else);
                        break;
                    case ForStmt f: ScanExpr(f.From); ScanExpr(f.To); ScanStmts(f.Body); break;
                    case DoStmt d: ScanExpr(d.PreCond); ScanExpr(d.PostCond); ScanStmts(d.Body); break;
                    case WhileStmt w: ScanExpr(w.Cond); ScanStmts(w.Body); break;
                    case SelectStmt sel:
                        ScanExpr(sel.Value);
                        foreach (var clause in sel.Cases) ScanStmts(clause.Body);
                        break;
                    case WithStmt w: ScanExpr(w.Target); ScanStmts(w.Body); break;
                }
            }
        }
        ScanStmts(proc.Body);
        var i = 0;
        foreach (var param in proc.Params)
            if (param.Type.Kind == VbTypeKind.Variant && !param.ParamArray &&
                indexed.Contains(param.Name))
                result[param.Name] = "T" + i++;
        return result;
    }

    /// <summary>
    /// VB6 parameters are ByRef by default, but only parameters the
    /// body actually assigns need C# ref. The rest become ByVal,
    /// which also lets callers pass expressions/properties directly
    /// (DivideOrError(CLng(x), CLng(y), errNo)).
    /// </summary>
    private HashSet<string> AssignedParams(ProcDecl proc, ModuleAst module)
    {
        var assigned = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var ctx = new Ctx { Module = module, Proc = proc };
        void Scan(List<Stmt> body)
        {
            foreach (var stmt in body)
            {
                switch (stmt)
                {
                    case AssignStmt a:
                        if (a.Target is NameExpr n) assigned.Add(n.Name);
                        ScanExpr(a.Value);
                        break;
                    case SetStmt a:
                        if (a.Target is NameExpr n2) assigned.Add(n2.Name);
                        ScanExpr(a.Value);
                        break;
                    case IfStmt i:
                        foreach (var (_, b) in i.Branches) Scan(b);
                        if (i.Else is not null) Scan(i.Else);
                        break;
                    case ForStmt f: assigned.Add(f.Var); Scan(f.Body); break;
                    case DoStmt d: Scan(d.Body); break;
                    case WhileStmt w: Scan(w.Body); break;
                    case SelectStmt sel:
                        foreach (var clause in sel.Cases) Scan(clause.Body);
                        break;
                    case WithStmt w: Scan(w.Body); break;
                    case CallStmt call: ScanExpr(call.Call); break;
                }
            }
        }
        // A parameter passed onward counts as assigned only where the
        // callee can actually write back: a user ByRef parameter, a
        // .NET ref/out parameter, or an unresolved member call.
        // Passing it to File.Copy / a builtin / a ByVal parameter
        // must not force a ref signature (sample 05 regression).
        void ScanExpr(Expr e)
        {
            switch (e)
            {
                case CallExpr c:
                {
                    var refArgs = RefArgPositions(c, ctx);
                    for (var i = 0; i < c.Args.Count; i++)
                    {
                        var arg = c.Args[i];
                        if (arg.Value is NameExpr n && !arg.ForceByVal
                            && (refArgs is null || refArgs.Contains(i)))
                            assigned.Add(n.Name);
                        if (arg.Value is not null) ScanExpr(arg.Value);
                    }
                    ScanExpr(c.Target);
                    break;
                }
                case BinaryExpr b: ScanExpr(b.Left); ScanExpr(b.Right); break;
                case UnaryExpr u: ScanExpr(u.Operand); break;
                case MemberExpr m:
                    if (m.Target is not null) ScanExpr(m.Target);
                    break;
            }
        }
        Scan(proc.Body);
        return assigned;
    }

    /// <summary>Arg positions of a call that can write back, or null
    /// when unresolved (conservative: every position).</summary>
    private HashSet<int>? RefArgPositions(CallExpr c, Ctx ctx)
    {
        if (c.Target is NameExpr n)
        {
            if (BuiltIns.Contains(n.Name)) return new HashSet<int>();
            var found = FindProc(n.Name, ctx);
            if (found is null) return null;
            var positions = new HashSet<int>();
            for (var i = 0; i < found.Value.Proc.Params.Count && i < c.Args.Count; i++)
                if (found.Value.Proc.Params[i].ByRef
                    && !found.Value.Proc.Params[i].ParamArray)
                    positions.Add(i);
            return positions;
        }
        if (c.Target is MemberExpr m
            && m.Target is NameExpr dn
            && string.Equals(dn.Name, "DotNet", StringComparison.OrdinalIgnoreCase))
        {
            // DotNet.Call("Type", "Method", args...): resolve the
            // literal target and inspect ref/out parameters.
            if (string.Equals(m.Name, "Call", StringComparison.OrdinalIgnoreCase)
                && c.Args.Count >= 2
                && c.Args[0].Value is LiteralExpr { Value: string typeName }
                && c.Args[1].Value is LiteralExpr { Value: string methodName })
            {
                try
                {
                    var type = ResolveDotNetType(typeName);
                    var positions = new HashSet<int>();
                    foreach (var method in type.GetMethods()
                        .Where(mi => string.Equals(mi.Name, methodName,
                            StringComparison.OrdinalIgnoreCase)))
                    {
                        var parms = method.GetParameters();
                        for (var i = 0; i < parms.Length && i + 2 < c.Args.Count; i++)
                            if (parms[i].ParameterType.IsByRef)
                                positions.Add(i + 2);
                    }
                    return positions;
                }
                catch { return null; }
            }
            if (string.Equals(m.Name, "New", StringComparison.OrdinalIgnoreCase)
                || string.Equals(m.Name, "JsonSerialize", StringComparison.OrdinalIgnoreCase)
                || string.Equals(m.Name, "JsonDeserialize", StringComparison.OrdinalIgnoreCase)
                || string.Equals(m.Name, "HttpGet", StringComparison.OrdinalIgnoreCase)
                || string.Equals(m.Name, "HttpPost", StringComparison.OrdinalIgnoreCase))
                return new HashSet<int>();
            return null; // Invoke / CallGeneric: conservative
        }
        return null;
    }

    private bool ParamNeedsRef(ProcDecl proc, ModuleAst module, ParamDecl param)
    {
        if (!param.ByRef || param.ParamArray) return false;
        // Interface declarations and Implements members keep the
        // declared signature so they match each other.
        if (_implemented.Contains(module.Name)) return true;
        var underscore = proc.Name.IndexOf('_');
        if (underscore > 0)
        {
            var prefix = proc.Name[..underscore];
            if (_implemented.Contains(prefix)) return true;
            // WithEvents handler: signature must match the delegate.
            if (module.Fields.Any(f => f.WithEvents &&
                    string.Equals(f.Name, prefix, StringComparison.OrdinalIgnoreCase)))
                return true;
        }
        return AssignedParams(proc, module).Contains(param.Name);
    }

    private string ParamList(ProcDecl proc, ModuleAst module, bool forInterface = false)
    {
        var codes = new List<string>();
        var variantArrays = VariantArrayParams(proc);
        foreach (var p in proc.Params)
        {
            var dims = p.ParamArray ? 1 : p.IsArray ? 1 : 0;
            var type = p.ParamArray ? new VbType(VbTypeKind.Variant) : p.Type;
            var csType = p.ParamArray ? "params object[]"
                : variantArrays.TryGetValue(p.Name, out var tParam)
                    ? $"VB7.VBArray<{tParam}>"
                    : CsType(type, dims);
            var code = ParamNeedsRef(proc, module, p)
                ? $"ref {csType} {p.Name}" : $"{csType} {p.Name}";
            if (!forInterface && p.Optional && !p.ByRef)
                code += " = " + (p.Default is null ? DefaultValue(p.Type) : GenConstExpr(p.Default, module));
            codes.Add(code);
        }
        return string.Join(", ", codes);
    }

    // ---- modules ---------------------------------------------------------
    private void GenModule(StringBuilder sb, ModuleAst module)
    {
        var isStatic = module.Kind == ModuleKind.Standard;
        var interfaces = new List<string>();
        if (module.Kind == ModuleKind.Class && _implemented.Contains(module.Name))
            interfaces.Add("I" + module.Name);
        foreach (var impl in module.Implements ?? new List<string>())
            interfaces.Add("I" + impl);

        var baseList = new List<string>();
        if (WinForms && module.Kind == ModuleKind.Form)
            baseList.Add("VB7.WinForms.VbForm");
        baseList.AddRange(interfaces);
        sb.AppendLine($"public {(isStatic ? "static " : "")}class {module.Name}" +
                      (baseList.Count > 0 ? " : " + string.Join(", ", baseList) : ""));
        sb.AppendLine("{");

        var ctx = EmptyCtx(module);

        if (module.Kind == ModuleKind.Form && WinForms)
        {
            GenWinFormsFormMembers(sb, module);
        }
        else if (module.Kind == ModuleKind.Form)
        {
            // Headless form (phase 2): VBControl stubs + default
            // instance, so form logic runs without a display.
            sb.AppendLine($"    public static {module.Name} Default {{ get; }} = new {module.Name}();");
            sb.AppendLine("    public bool Visible { get; set; }");
            sb.AppendLine("    public string Caption { get; set; } = \"\";");
            sb.AppendLine("    public string Name { get; set; } = \"" + module.Name + "\";");
            sb.AppendLine("    public int Left { get; set; }");
            sb.AppendLine("    public int Top { get; set; }");
            sb.AppendLine("    public int Width { get; set; }");
            sb.AppendLine("    public int Height { get; set; }");
            sb.AppendLine("    public int ScaleWidth { get; set; }");
            sb.AppendLine("    public int ScaleHeight { get; set; }");
            sb.AppendLine("    public int BackColor { get; set; }");
            sb.AppendLine("    public int ForeColor { get; set; }");
            sb.AppendLine("    public int WindowState { get; set; }");
            sb.AppendLine("    public int MousePointer { get; set; }");
            sb.AppendLine("    public bool KeyPreview { get; set; }");
            sb.AppendLine("    public bool Enabled { get; set; } = true;");
            sb.AppendLine("    public object? Tag { get; set; }");
            sb.AppendLine("    public void Show() { Visible = true; }");
            sb.AppendLine("    public void Show(object? modal) { Visible = true; }");
            sb.AppendLine("    public void Hide() { Visible = false; }");
            sb.AppendLine("    public void Unload() { Visible = false; }");
            sb.AppendLine("    public void Refresh() { }");
            sb.AppendLine("    public void SetFocus() { }");
            sb.AppendLine("    public void Cls() { }");
            sb.AppendLine("    public void Print(params object?[] args) { }");
            sb.AppendLine("    public void Move(params object?[] args) { }");
            foreach (var (controlName, _) in module.Controls ?? new())
            {
                var arraySize = ControlArraySize(module, controlName);
                if (arraySize > 0)
                {
                    var elements = string.Join(", ", Enumerable.Range(0, arraySize)
                        .Select(i => $"new VB7.VBControl {{ Name = \"{controlName}\", Index = {i} }}"));
                    sb.AppendLine($"    public VB7.VBControl[] {controlName} = " +
                                  $"new VB7.VBControl[] {{ {elements} }};");
                }
                else
                {
                    sb.AppendLine($"    public VB7.VBControl {controlName} = new VB7.VBControl {{ Name = \"{controlName}\" }};");
                }
            }
            sb.AppendLine();
        }

        // Events: delegate + event field.
        foreach (var ev in module.Events ?? new List<EventDecl>())
        {
            var paramCodes = ev.Params.Select(p =>
                $"{(p.ByRef ? "ref " : "")}{CsType(p.Type, p.IsArray ? 1 : 0)} {p.Name}");
            sb.AppendLine($"    public delegate void {ev.Name}EventHandler({string.Join(", ", paramCodes)});");
            sb.AppendLine($"    public {(isStatic ? "static " : "")}event {ev.Name}EventHandler? {ev.Name};");
        }
        if ((module.Events?.Count ?? 0) > 0) sb.AppendLine();

        // Constants.
        foreach (var c in module.Consts)
        {
            var type = c.Type ?? InferConstType(c.Value);
            var access = isStatic || c.IsPublic ? "public" : "private";
            var isConst = c.Value is LiteralExpr;
            sb.AppendLine(isConst
                ? $"    {access} {(isStatic ? "" : "static ")}const {CsType(type)} {c.Name} = {GenConstExpr(c.Value, module)};"
                : $"    {access} static readonly {CsType(type)} {c.Name} = {ConvertCode(GenExpr(c.Value, ctx), Infer(c.Value, ctx), type)};");
        }

        // Fields.
        foreach (var f in module.Fields)
            GenField(sb, module, f, isStatic, ctx);
        if (module.Fields.Count > 0 || module.Consts.Count > 0) sb.AppendLine();

        // Constructor: Class_Initialize / Form_Load is NOT auto-called
        // for forms (the harness/IDE drives it); class Initialize runs
        // at construction, as in VB6.
        if (module.Kind == ModuleKind.Class)
        {
            var init = module.Procs.FirstOrDefault(p =>
                p.Kind == ProcKind.Sub &&
                string.Equals(p.Name, "Class_Initialize", StringComparison.OrdinalIgnoreCase));
            if (init is not null)
            {
                sb.AppendLine($"    public {module.Name}()");
                sb.AppendLine("    {");
                sb.AppendLine("        Class_Initialize();");
                sb.AppendLine("    }");
                sb.AppendLine();
            }
        }

        // Properties (grouped Get/Let/Set).
        foreach (var group in PropertyGroups(module))
            GenProperty(sb, module, group, isStatic);

        // Procedures.
        foreach (var proc in module.Procs.Where(p =>
                     p.Kind is ProcKind.Sub or ProcKind.Function))
            GenProc(sb, module, proc, isStatic);

        // Implements forwarding: explicit interface implementation
        // delegating to <Interface>_<Member> procedures.
        foreach (var impl in module.Implements ?? new List<string>())
            GenImplementsForwarding(sb, module, _classes[impl]);

        sb.AppendLine("}");
        sb.AppendLine();
    }

    private void GenField(StringBuilder sb, ModuleAst module, FieldDecl f, bool isStatic, Ctx ctx)
    {
        var dims = DimsOf(f.Bounds, f.Type);
        // Standard-module fields are public static (VB6 Public, and Dim
        // is leniently visible too — the samples rely on it; documented).
        var access = isStatic || f.IsPublic ? "public" : "private";
        var staticKw = isStatic ? "static " : "";
        var csType = CsType(f.Type, dims);

        if (f.WithEvents)
        {
            if (f.AsNew)
                throw new CompileException(
                    $"WithEvents variable '{f.Name}' cannot be As New (VB6 rule)");
            var classModule = IsClassType(f.Type.Name) ? _classes[f.Type.Name!]
                : throw new CompileException(
                    $"WithEvents variable '{f.Name}' must be typed as a class module");
            var fieldType = f.Type.Name!;
            sb.AppendLine($"    private {staticKw}{fieldType}? __we_{f.Name};");
            sb.AppendLine($"    {access} {staticKw}{fieldType}? {f.Name}");
            sb.AppendLine("    {");
            sb.AppendLine($"        get => __we_{f.Name};");
            sb.AppendLine("        set");
            sb.AppendLine("        {");
            foreach (var ev in classModule.Events ?? new List<EventDecl>())
            {
                var handler = $"{f.Name}_{ev.Name}";
                if (!module.Procs.Any(p => string.Equals(p.Name, handler, StringComparison.OrdinalIgnoreCase)))
                    continue;
                sb.AppendLine($"            if (__we_{f.Name} is not null) __we_{f.Name}.{ev.Name} -= {handler};");
            }
            sb.AppendLine($"            __we_{f.Name} = value;");
            foreach (var ev in classModule.Events ?? new List<EventDecl>())
            {
                var handler = $"{f.Name}_{ev.Name}";
                if (!module.Procs.Any(p => string.Equals(p.Name, handler, StringComparison.OrdinalIgnoreCase)))
                    continue;
                sb.AppendLine($"            if (__we_{f.Name} is not null) __we_{f.Name}.{ev.Name} += {handler};");
            }
            sb.AppendLine("        }");
            sb.AppendLine("    }");
            return;
        }

        string init;
        if (dims > 0)
            init = NewArray(f.Type, f.Bounds ?? new List<(Expr?, Expr)>(), ctx);
        else if (f.AsNew)
            init = $"new {CsType(f.Type)}()";
        else
            init = DefaultValue(f.Type);
        var nullable = dims == 0 && (IsClassType(f.Type.Name) || IsFormType(f.Type.Name) ||
                                     IsAdoType(f.Type.Name)) && !f.AsNew;
        sb.AppendLine($"    {access} {staticKw}{csType}{(nullable ? "?" : "")} {f.Name} = {init};");
    }

    private void GenProperty(StringBuilder sb, ModuleAst module,
        List<ProcDecl> group, bool isStatic)
    {
        var get = group.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
        var let = group.FirstOrDefault(p => p.Kind == ProcKind.PropertyLet);
        var set = group.FirstOrDefault(p => p.Kind == ProcKind.PropertySet);
        var name = group[0].Name;
        var access = group.Any(p => p.IsPublic) ? "public" : "private";
        var staticKw = isStatic ? "static " : "";
        var indexed = (get?.Params.Count ?? 0) > 0 ||
                      ((let ?? set)?.Params.Count ?? 0) > 1;

        if (indexed)
        {
            // Indexed properties become get_/set_ methods.
            if (get is not null) GenProc(sb, module, get, isStatic, nameOverride: "get_" + name);
            if (let is not null) GenProc(sb, module, let, isStatic, nameOverride: "set_" + name);
            if (set is not null) GenProc(sb, module, set, isStatic, nameOverride: "setobj_" + name);
            return;
        }

        var type = get?.ReturnType ?? (let ?? set)!.Params[^1].Type;
        sb.AppendLine($"    {access} {staticKw}{CsType(type)} {name}");
        sb.AppendLine("    {");
        if (get is not null)
        {
            sb.AppendLine("        get");
            sb.AppendLine("        {");
            GenProcBody(sb, module, get, indent: 3);
            sb.AppendLine("        }");
        }
        var setter = let ?? set;
        if (setter is not null)
        {
            sb.AppendLine("        set");
            sb.AppendLine("        {");
            GenProcBody(sb, module, setter, indent: 3, setterValueName: setter.Params[^1].Name);
            sb.AppendLine("        }");
        }
        sb.AppendLine("    }");
        sb.AppendLine();
        // When both Let and Set exist, Set gets its own method so
        // `Set obj.Prop = x` keeps VB6 semantics.
        if (let is not null && set is not null)
            GenProc(sb, module, set, isStatic, nameOverride: "setobj_" + name);
    }

    private void GenImplementsForwarding(StringBuilder sb, ModuleAst module, ModuleAst iface)
    {
        var missing = new List<string>();
        foreach (var group in PropertyGroups(iface).Where(g => g.Any(p => p.IsPublic)))
        {
            var name = group[0].Name;
            var implGet = module.Procs.FirstOrDefault(p =>
                p.Kind == ProcKind.PropertyGet &&
                string.Equals(p.Name, $"{iface.Name}_{name}", StringComparison.OrdinalIgnoreCase));
            var implLet = module.Procs.FirstOrDefault(p =>
                p.Kind == ProcKind.PropertyLet &&
                string.Equals(p.Name, $"{iface.Name}_{name}", StringComparison.OrdinalIgnoreCase));
            var implSet = module.Procs.FirstOrDefault(p =>
                p.Kind == ProcKind.PropertySet &&
                string.Equals(p.Name, $"{iface.Name}_{name}", StringComparison.OrdinalIgnoreCase));
            var get = group.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
            var indexed = (get?.Params.Count ?? 0) > 0;
            if (get is not null && implGet is null) missing.Add($"{iface.Name}_{name} (Property Get)");
            if (group.Any(p => p.Kind == ProcKind.PropertyLet) && implLet is null)
                missing.Add($"{iface.Name}_{name} (Property Let)");
            if (group.Any(p => p.Kind == ProcKind.PropertySet) && implSet is null && implLet is null)
                missing.Add($"{iface.Name}_{name} (Property Set)");
            if (missing.Count > 0) continue;

            if (indexed)
            {
                if (implGet is not null)
                    sb.AppendLine($"    {CsType(get!.ReturnType)} I{iface.Name}.get_{name}({ParamList(get, iface, true)}) => {iface.Name}_{name}({ArgNames(get)});");
                var setter = group.FirstOrDefault(p => p.Kind is ProcKind.PropertyLet or ProcKind.PropertySet);
                var implSetter = implLet ?? implSet;
                if (setter is not null && implSetter is not null)
                    sb.AppendLine($"    void I{iface.Name}.set_{name}({ParamList(setter, iface, true)}) => {iface.Name}_{name}({ArgNames(setter)});");
            }
            else
            {
                var type = get?.ReturnType ??
                           group.First(p => p.Kind is ProcKind.PropertyLet or ProcKind.PropertySet).Params[^1].Type;
                sb.AppendLine($"    {CsType(type)} I{iface.Name}.{name}");
                sb.AppendLine("    {");
                if (implGet is not null)
                    sb.AppendLine($"        get => {iface.Name}_{name};");
                if (implLet is not null || implSet is not null)
                    sb.AppendLine($"        set => {iface.Name}_{name} = value;");
                sb.AppendLine("    }");
            }
        }
        foreach (var proc in iface.Procs.Where(p =>
                     p.IsPublic && p.Kind is ProcKind.Sub or ProcKind.Function))
        {
            var implName = $"{iface.Name}_{proc.Name}";
            var impl = module.Procs.FirstOrDefault(p =>
                string.Equals(p.Name, implName, StringComparison.OrdinalIgnoreCase));
            if (impl is null)
            {
                missing.Add(implName);
                continue;
            }
            var returnType = proc.Kind == ProcKind.Function ? CsType(proc.ReturnType) : "void";
            var callArgs = string.Join(", ", proc.Params.Select(p =>
                p.ByRef && !p.ParamArray ? $"ref {p.Name}" : p.Name));
            sb.AppendLine(proc.Kind == ProcKind.Function
                ? $"    {returnType} I{iface.Name}.{proc.Name}({ParamList(proc, iface, true)}) => {implName}({callArgs});"
                : $"    void I{iface.Name}.{proc.Name}({ParamList(proc, iface, true)}) => {implName}({callArgs});");
        }
        if (missing.Count > 0)
            throw new CompileException(
                $"Class {module.Name} Implements {iface.Name} but is missing: {string.Join(", ", missing)}");
        sb.AppendLine();
    }

    private static string ArgNames(ProcDecl proc) =>
        string.Join(", ", proc.Params.Select(p =>
            p.ByRef && !p.ParamArray ? $"ref {p.Name}" : p.Name));

    // ---- procedures ------------------------------------------------------
    private void GenProc(StringBuilder sb, ModuleAst module, ProcDecl proc,
        bool isStatic, string? nameOverride = null)
    {
        var access = proc.IsPublic ? "public" : "private";
        var staticKw = isStatic ? "static " : "";
        var returnType = proc.IsFunction ? CsType(proc.ReturnType) : "void";
        var name = nameOverride ?? proc.Name;
        var variantArrays = VariantArrayParams(proc);
        var generic = variantArrays.Count > 0
            ? "<" + string.Join(", ", variantArrays.Values) + ">"
            : "";
        sb.AppendLine($"    {access} {staticKw}{returnType} {name}{generic}({ParamList(proc, module)})");
        sb.AppendLine("    {");
        GenProcBody(sb, module, proc, indent: 2);
        sb.AppendLine("    }");
        sb.AppendLine();

        // ByVal wrapper for ByRef parameters (caller forces ByVal or
        // passes an expression; write-back is discarded), as phase 1.
        if (proc.Params.Any(p => ParamNeedsRef(proc, module, p)))
        {
            var valueParams = new List<string>();
            var callArgs = new List<string>();
            foreach (var p in proc.Params)
            {
                var dims = p.ParamArray ? 1 : p.IsArray ? 1 : 0;
                var csType = p.ParamArray ? "params object[]"
                    : variantArrays.TryGetValue(p.Name, out var tParam)
                        ? $"VB7.VBArray<{tParam}>"
                        : CsType(p.Type, dims);
                var code = $"{csType} {p.Name}";
                if (p.Optional && !p.ByRef)
                    code += " = " + (p.Default is null ? DefaultValue(p.Type) : GenConstExpr(p.Default, module));
                valueParams.Add(code);
                callArgs.Add(p.ParamArray ? p.Name
                    : ParamNeedsRef(proc, module, p) ? $"ref {p.Name}" : p.Name);
            }
            sb.AppendLine($"    {access} {staticKw}{returnType} {name}{generic}({string.Join(", ", valueParams)})");
            sb.AppendLine("    {");
            sb.AppendLine(proc.IsFunction
                ? $"        return {name}({string.Join(", ", callArgs)});"
                : $"        {name}({string.Join(", ", callArgs)});");
            sb.AppendLine("    }");
            sb.AppendLine();
        }
    }

    private Ctx MakeCtx(ModuleAst module, ProcDecl proc, string? setterValueName = null)
    {
        var ctx = new Ctx { Module = module, Proc = proc };
        var variantArrays = VariantArrayParams(proc);
        foreach (var p in proc.Params)
        {
            var isVariantArray = variantArrays.TryGetValue(p.Name, out var tParam);
            var dims = p.ParamArray || isVariantArray ? 1 : p.IsArray ? 1 : 0;
            var type = p.ParamArray ? new VbType(VbTypeKind.Variant) : p.Type;
            ctx.Scope[p.Name] = new Symbol(p.Name, type, dims, "param",
                isVariantArray ? "variantarray:" + tParam : RefTypeOf(p.Type));
        }
        if (setterValueName is not null)
            ctx.Scope[setterValueName] = new Symbol("value",
                proc.Params[^1].Type, 0, "param", RefTypeOf(proc.Params[^1].Type));
        if (proc.IsFunction)
            ctx.Scope[proc.Name] = new Symbol("__ret", proc.ReturnType, 0, "return",
                RefTypeOf(proc.ReturnType));
        // Hoist locals: VB6 Dim is procedure-scoped.
        CollectLocals(proc.Body, ctx);
        TrackRefTypes(proc.Body, ctx);
        TrackVariantArrays(proc.Body, ctx);
        ctx.UsesErrorHandling = ContainsErrorHandling(proc.Body);
        for (var i = 0; i < proc.Body.Count; i++)
            if (proc.Body[i] is LabelStmt label)
                ctx.Labels[label.Name] = i;
        return ctx;
    }

    private string? RefTypeOf(VbType t) =>
        IsAdoType(t.Name) ? "dotnet:" + AdoCsName(t.Name!)
        : t.Name is not null && (IsClassType(t.Name) || IsFormType(t.Name)) ? t.Name : null;

    private void CollectLocals(List<Stmt> body, Ctx ctx)
    {
        foreach (var stmt in body)
        {
            switch (stmt)
            {
                case DimStmt dim:
                    foreach (var d in dim.Decls)
                        if (!ctx.Scope.ContainsKey(d.Name))
                            ctx.Scope[d.Name] = new Symbol(d.Name, d.Type,
                                DimsOf(d.Bounds, d.Type), "local", RefTypeOf(d.Type));
                    break;
                case ConstStmt c:
                    foreach (var decl in c.Decls)
                        if (!ctx.Scope.ContainsKey(decl.Name))
                            ctx.Scope[decl.Name] = new Symbol(decl.Name,
                                decl.Type ?? InferConstType(decl.Value), 0, "const");
                    break;
                case ForStmt f:
                    if (!ctx.Scope.ContainsKey(f.Var))
                        ctx.Scope[f.Var] = new Symbol(f.Var, VbType.Long, 0, "local");
                    CollectLocals(f.Body, ctx);
                    break;
                case IfStmt i:
                    foreach (var (_, b) in i.Branches) CollectLocals(b, ctx);
                    if (i.Else is not null) CollectLocals(i.Else, ctx);
                    break;
                case SelectStmt s:
                    foreach (var clause in s.Cases) CollectLocals(clause.Body, ctx);
                    break;
                case DoStmt d: CollectLocals(d.Body, ctx); break;
                case WhileStmt w: CollectLocals(w.Body, ctx); break;
                case WithStmt w: CollectLocals(w.Body, ctx); break;
            }
        }
    }

    // Track variables holding class/.NET instances so member calls can
    // be lowered directly (Dim list As Object; Set list = DotNet.New(...)).
    private void TrackRefTypes(List<Stmt> body, Ctx ctx)
    {
        foreach (var stmt in body)
        {
            Expr? target = null;
            Expr? value = null;
            switch (stmt)
            {
                case AssignStmt a: target = a.Target; value = a.Value; break;
                case SetStmt s: target = s.Target; value = s.Value; break;
                case IfStmt i:
                    foreach (var (_, b) in i.Branches) TrackRefTypes(b, ctx);
                    if (i.Else is not null) TrackRefTypes(i.Else, ctx);
                    break;
                case ForStmt f: TrackRefTypes(f.Body, ctx); break;
                case DoStmt d: TrackRefTypes(d.Body, ctx); break;
                case WhileStmt w: TrackRefTypes(w.Body, ctx); break;
                case WithStmt w: TrackRefTypes(w.Body, ctx); break;
                case SelectStmt s:
                    foreach (var clause in s.Cases) TrackRefTypes(clause.Body, ctx);
                    break;
            }
            if (target is NameExpr name && value is not null &&
                ctx.Scope.TryGetValue(name.Name, out var sym) &&
                sym.RefType is null)
            {
                var refType = value switch
                {
                    NewExpr n when IsAdoType(n.TypeName) =>
                        "dotnet:" + AdoCsName(n.TypeName),
                    NewExpr n => n.TypeName,
                    CallExpr c when IsDotNetCall(c, "New") &&
                                    LiteralString(c.Args.ElementAtOrDefault(0)?.Value) is { } tn
                        => "dotnet:" + tn,
                    _ => null,
                };
                if (refType is not null)
                    ctx.Scope[name.Name] = sym with { RefType = refType };
            }
        }
    }

    /// <summary>
    /// Dim parts (Variant) assigned Split(...) is a String array in
    /// VB6; retype the local so parts(i) and UBound(parts) compile.
    /// </summary>
    private void TrackVariantArrays(List<Stmt> body, Ctx ctx)
    {
        foreach (var stmt in body)
        {
            switch (stmt)
            {
                case AssignStmt { Target: NameExpr name } assign
                    when ctx.Scope.TryGetValue(name.Name, out var sym) &&
                         sym.Kind == "local" && sym.Dims == 0 &&
                         sym.Type.Kind == VbTypeKind.Variant:
                {
                    var elemType = assign.Value switch
                    {
                        CallExpr { Target: NameExpr fn }
                            when fn.Name.Equals("Split", StringComparison.OrdinalIgnoreCase)
                            => VbType.String,
                        CallExpr { Target: NameExpr fn }
                            when fn.Name.Equals("Array", StringComparison.OrdinalIgnoreCase)
                            => VbType.Variant,
                        CallExpr c when IsDotNetCall(c, "JsonDeserialize")
                            => InferJsonDeserialize(c) with { IsArray = false },
                        _ => null,
                    };
                    if (elemType is not null)
                        ctx.Scope[name.Name] = sym with
                        {
                            Type = elemType with { IsArray = true },
                            Dims = 1,
                        };
                    break;
                }
                case IfStmt i:
                    foreach (var (_, b) in i.Branches) TrackVariantArrays(b, ctx);
                    if (i.Else is not null) TrackVariantArrays(i.Else, ctx);
                    break;
                case ForStmt f: TrackVariantArrays(f.Body, ctx); break;
                case DoStmt d: TrackVariantArrays(d.Body, ctx); break;
                case WhileStmt w: TrackVariantArrays(w.Body, ctx); break;
                case SelectStmt sel:
                    foreach (var clause in sel.Cases) TrackVariantArrays(clause.Body, ctx);
                    break;
                case WithStmt w: TrackVariantArrays(w.Body, ctx); break;
            }
        }
    }

    private static bool ContainsErrorHandling(List<Stmt> body)
    {
        foreach (var stmt in body)
        {
            switch (stmt)
            {
                case OnErrorStmt or ResumeStmt: return true;
                case IfStmt i:
                    if (i.Branches.Any(b => ContainsErrorHandling(b.Body))) return true;
                    if (i.Else is not null && ContainsErrorHandling(i.Else)) return true;
                    break;
                case ForStmt f: if (ContainsErrorHandling(f.Body)) return true; break;
                case DoStmt d: if (ContainsErrorHandling(d.Body)) return true; break;
                case WhileStmt w: if (ContainsErrorHandling(w.Body)) return true; break;
                case WithStmt w: if (ContainsErrorHandling(w.Body)) return true; break;
                case SelectStmt s:
                    if (s.Cases.Any(c => ContainsErrorHandling(c.Body))) return true;
                    break;
            }
        }
        return false;
    }

    private void GenProcBody(StringBuilder sb, ModuleAst module, ProcDecl proc,
        int indent, string? setterValueName = null)
    {
        var ctx = MakeCtx(module, proc, setterValueName);
        var pad = Pad(indent);
        if (proc.IsFunction)
            sb.AppendLine($"{pad}{CsType(proc.ReturnType)} __ret = {DefaultValue(proc.ReturnType)};");
        // Hoisted local declarations (Dim statements become inits).
        foreach (var sym in ctx.Scope.Values.Where(s => s.Kind is "local" or "const"))
        {
            var decl = FindLocalDecl(proc.Body, sym.Name);
            var init = sym.Dims > 0 && (decl is null || DimsOf(decl.Bounds, decl.Type) == 0)
                ? NewArray(sym.Type, new List<(Expr?, Expr)>(), ctx)
                : decl is not null && DimsOf(decl.Bounds, decl.Type) > 0
                ? NewArray(decl.Type, decl.Bounds ?? new List<(Expr?, Expr)>(), ctx)
                : decl is { AsNew: true }
                    ? $"new {CsType(decl.Type)}()"
                    : DefaultValue(sym.Type);
            var nullable = sym.Dims == 0 && sym.RefType is not null &&
                           decl is not { AsNew: true };
            sb.AppendLine($"{pad}{CsType(sym.Type, sym.Dims)}{(nullable ? "?" : "")} {sym.Name} = {init};");
        }

        if (!ctx.UsesErrorHandling)
        {
            GenBlock(sb, proc.Body, ctx, indent);
        }
        else
        {
            GenErrorStateMachine(sb, proc, ctx, indent);
        }
        if (proc.IsFunction)
            sb.AppendLine($"{pad}return __ret;");
    }

    private static FieldDecl? FindLocalDecl(List<Stmt> body, string name)
    {
        foreach (var stmt in body)
        {
            switch (stmt)
            {
                case DimStmt dim:
                    var found = dim.Decls.FirstOrDefault(d =>
                        string.Equals(d.Name, name, StringComparison.OrdinalIgnoreCase));
                    if (found is not null) return found;
                    break;
                case IfStmt i:
                    foreach (var (_, b) in i.Branches)
                        if (FindLocalDecl(b, name) is { } f1) return f1;
                    if (i.Else is not null && FindLocalDecl(i.Else, name) is { } f2) return f2;
                    break;
                case ForStmt f: if (FindLocalDecl(f.Body, name) is { } f3) return f3; break;
                case DoStmt d: if (FindLocalDecl(d.Body, name) is { } f4) return f4; break;
                case WhileStmt w: if (FindLocalDecl(w.Body, name) is { } f5) return f5; break;
                case WithStmt w: if (FindLocalDecl(w.Body, name) is { } f6) return f6; break;
                case SelectStmt s:
                    foreach (var clause in s.Cases)
                        if (FindLocalDecl(clause.Body, name) is { } f7) return f7;
                    break;
            }
        }
        return null;
    }

    /// <summary>
    /// On Error lowering: a state machine over top-level statements
    /// (same granularity as the interpreter spec). __handler: -1 none,
    /// -2 Resume Next, >= 0 handler state index. __inHandler blocks
    /// re-entry until Resume / a new On Error statement, as in VB6.
    /// </summary>
    private void GenErrorStateMachine(StringBuilder sb, ProcDecl proc, Ctx ctx, int indent)
    {
        var pad = Pad(indent);
        sb.AppendLine($"{pad}int __state = 0;");
        sb.AppendLine($"{pad}int __errState = -1;");
        sb.AppendLine($"{pad}int __handler = -1;");
        sb.AppendLine($"{pad}bool __inHandler = false;");
        sb.AppendLine($"{pad}while (true)");
        sb.AppendLine($"{pad}{{");
        sb.AppendLine($"{pad}    try");
        sb.AppendLine($"{pad}    {{");
        sb.AppendLine($"{pad}    __dispatch:");
        sb.AppendLine($"{pad}        switch (__state)");
        sb.AppendLine($"{pad}        {{");
        for (var i = 0; i < proc.Body.Count; i++)
        {
            sb.AppendLine($"{pad}            case {i}:");
            sb.AppendLine($"{pad}            {{");
            GenStmt(sb, proc.Body[i], ctx, indent + 4);
            sb.AppendLine($"{pad}                __state = {i + 1};");
            sb.AppendLine($"{pad}                goto case {i + 1};");
            sb.AppendLine($"{pad}            }}");
        }
        sb.AppendLine($"{pad}            case {proc.Body.Count}:");
        sb.AppendLine($"{pad}                goto __done;");
        sb.AppendLine($"{pad}        }}");
        sb.AppendLine($"{pad}    }}");
        sb.AppendLine($"{pad}    catch (System.Exception __ex)");
        sb.AppendLine($"{pad}    {{");
        sb.AppendLine($"{pad}        var __vbex = VB7.VB.MapError(__ex);");
        sb.AppendLine($"{pad}        VB7.VB.Err.Set(__vbex);");
        sb.AppendLine($"{pad}        if (__handler == -2)");
        sb.AppendLine($"{pad}        {{");
        sb.AppendLine($"{pad}            __errState = __state;");
        sb.AppendLine($"{pad}            __state = __state + 1;");
        sb.AppendLine($"{pad}        }}");
        sb.AppendLine($"{pad}        else if (__handler >= 0 && !__inHandler)");
        sb.AppendLine($"{pad}        {{");
        sb.AppendLine($"{pad}            __errState = __state;");
        sb.AppendLine($"{pad}            __inHandler = true;");
        sb.AppendLine($"{pad}            __state = __handler;");
        sb.AppendLine($"{pad}        }}");
        sb.AppendLine($"{pad}        else throw __vbex;");
        sb.AppendLine($"{pad}    }}");
        sb.AppendLine($"{pad}}}");
        sb.AppendLine($"{pad}__done: ;");
    }

    private static string Pad(int indent) => new(' ', indent * 4);

    private Symbol? Lookup(string name, Ctx ctx)
    {
        if (ctx.Scope.TryGetValue(name, out var local)) return local;
        return LookupModuleMember(ctx.Module, name, includePrivate: true)
               ?? LookupPublicStandard(name);
    }

    private Symbol? LookupModuleMember(ModuleAst module, string name, bool includePrivate)
    {
        foreach (var f in module.Fields)
            if (string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase) &&
                (includePrivate || f.IsPublic || module.Kind == ModuleKind.Standard))
                return new Symbol(f.Name, f.Type, DimsOf(f.Bounds, f.Type), "field",
                    RefTypeOf(f.Type), module, f.IsPublic);
        foreach (var c in module.Consts)
            if (string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase))
                return new Symbol(c.Name, c.Type ?? InferConstType(c.Value), 0, "const",
                    null, module, c.IsPublic);
        foreach (var e in module.Enums)
            foreach (var (mName, _) in e.Members)
                if (string.Equals(mName, name, StringComparison.OrdinalIgnoreCase))
                    return new Symbol(mName, new VbType(VbTypeKind.EnumType, e.Name), 0,
                        "enummember", null, module);
        if (module.Kind == ModuleKind.Form)
        {
            foreach (var (controlName, controlType) in module.Controls ?? new())
                if (string.Equals(controlName, name, StringComparison.OrdinalIgnoreCase))
                    return new Symbol(controlName, new VbType(VbTypeKind.Object),
                        ControlArraySize(module, controlName) > 0 ? 1 : 0,
                        "control", "control:" + controlType, module);
            // VB6 form intrinsic members, usable unqualified inside the
            // form (Caption = "...", Width, ...) and via Me./Form2.
            if (FormMemberType(name) is { } formMemberType)
                return new Symbol(CanonicalFormMember(name), formMemberType, 0,
                    "formmember", null, module);
        }
        return null;
    }

    /// <summary>Control-array size (max Index + 1), or 0 when the
    /// named control is not a control array.</summary>
    private static int ControlArraySize(ModuleAst module, string controlName)
    {
        if (module.Designer is null) return 0;
        var indices = module.Designer.AllControls()
            .Where(c => string.Equals(c.Name, controlName,
                        StringComparison.OrdinalIgnoreCase) && c.Index is not null)
            .Select(c => c.Index!.Value)
            .ToList();
        return indices.Count == 0 ? 0 : indices.Max() + 1;
    }

    private static bool IsControlRef(string? refType) =>
        refType is not null && refType.StartsWith("control", StringComparison.Ordinal);

    private static string ControlTypeOf(string? refType) =>
        refType is not null && refType.StartsWith("control:")
            ? refType["control:".Length..] : "";

    /// <summary>VB6 form intrinsic property types (Caption, Width in
    /// twips, WindowState, ...). Null when not a form member.</summary>
    private static VbType? FormMemberType(string name) => name.ToLowerInvariant() switch
    {
        "caption" or "name" => VbType.String,
        "visible" or "enabled" or "keypreview" or "controlbox" or
        "minbutton" or "maxbutton" or "showintaskbar" => VbType.Boolean,
        "left" or "top" or "width" or "height" or "scalewidth" or
        "scaleheight" or "scaleleft" or "scaletop" or "scalemode" or
        "backcolor" or "forecolor" or "windowstate" or "mousepointer" or
        "currentx" or "currenty" or "drawwidth" or "borderstyle" =>
            VbType.Long,
        "tag" or "picture" or "icon" or "font" => VbType.Object,
        _ => null,
    };

    private static string CanonicalFormMember(string name) => name.ToLowerInvariant() switch
    {
        "caption" => "Caption", "name" => "Name", "visible" => "Visible",
        "enabled" => "Enabled", "keypreview" => "KeyPreview",
        "left" => "Left", "top" => "Top", "width" => "Width",
        "height" => "Height", "scalewidth" => "ScaleWidth",
        "scaleheight" => "ScaleHeight", "scaleleft" => "ScaleLeft",
        "scaletop" => "ScaleTop", "scalemode" => "ScaleMode",
        "backcolor" => "BackColor", "forecolor" => "ForeColor",
        "windowstate" => "WindowState", "mousepointer" => "MousePointer",
        "currentx" => "CurrentX", "currenty" => "CurrentY",
        "drawwidth" => "DrawWidth", "tag" => "Tag",
        _ => name,
    };

    /// <summary>VB6 form intrinsic methods (Show/Hide/Unload/...).</summary>
    private static readonly HashSet<string> FormMethods =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "Show", "Hide", "Unload", "Refresh", "SetFocus", "Cls",
            "Print", "Move", "Line", "Circle", "PSet", "Point",
        };

    private Symbol? LookupPublicStandard(string name)
    {
        foreach (var module in _standard.Values)
        {
            var sym = LookupModuleMember(module, name, includePrivate: false);
            if (sym is not null) return sym;
        }
        return null;
    }

    private (ModuleAst Module, ProcDecl Proc)? FindProc(string name, Ctx ctx)
    {
        var own = ctx.Module.Procs.FirstOrDefault(p =>
            string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase));
        if (own is not null) return (ctx.Module, own);
        foreach (var module in _standard.Values)
        {
            if (module == ctx.Module) continue;
            var proc = module.Procs.FirstOrDefault(p =>
                p.IsPublic && string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase));
            if (proc is not null) return (module, proc);
        }
        return null;
    }

    private void GenBlock(StringBuilder sb, List<Stmt> body, Ctx ctx, int indent)
    {
        foreach (var stmt in body)
        {
            // Resume Next granularity inside nested blocks: when the
            // procedure uses error handling, wrap nested statements so
            // a failure is skipped per-statement in Resume Next mode
            // and rethrown to the state machine otherwise.
            if (ctx.UsesErrorHandling && indent > 2 &&
                stmt is not (DimStmt or ConstStmt or LabelStmt))
            {
                var pad = Pad(indent);
                sb.AppendLine($"{pad}try");
                sb.AppendLine($"{pad}{{");
                GenStmt(sb, stmt, ctx, indent + 1);
                sb.AppendLine($"{pad}}}");
                sb.AppendLine($"{pad}catch (System.Exception __nex)");
                sb.AppendLine($"{pad}{{");
                sb.AppendLine($"{pad}    if (__handler != -2) throw;");
                sb.AppendLine($"{pad}    VB7.VB.Err.Set(VB7.VB.MapError(__nex));");
                sb.AppendLine($"{pad}}}");
            }
            else
            {
                GenStmt(sb, stmt, ctx, indent);
            }
        }
    }

    private void GenStmt(StringBuilder sb, Stmt stmt, Ctx ctx, int indent)
    {
        var pad = Pad(indent);
        switch (stmt)
        {
            case DimStmt dim:
                // Declarations hoisted; Dim re-initializes (array bounds
                // re-allocate, As New re-creates), matching VB6 closely
                // enough and making Resume retry well-defined.
                foreach (var d in dim.Decls)
                {
                    var dims = DimsOf(d.Bounds, d.Type);
                    if (dims > 0)
                        sb.AppendLine($"{pad}{d.Name} = {NewArray(d.Type, d.Bounds ?? new List<(Expr?, Expr)>(), ctx)};");
                    else if (d.AsNew)
                        sb.AppendLine(
                            $"{pad}{d.Name} = new {CsType(d.Type)}();");
                }
                break;
            case ConstStmt c:
                foreach (var decl in c.Decls)
                {
                    var type = decl.Type ?? InferConstType(decl.Value);
                    sb.AppendLine($"{pad}{decl.Name} = {ConvertCode(GenExpr(decl.Value, ctx), Infer(decl.Value, ctx), type)};");
                }
                break;
            case AssignStmt assign:
                GenAssign(sb, assign.Target, assign.Value, ctx, indent, isSet: false);
                break;
            case SetStmt set:
                GenAssign(sb, set.Target, set.Value, ctx, indent, isSet: true);
                break;
            case CallStmt call:
                GenCallStatement(sb, call.Call, ctx, indent);
                break;
            case DebugPrintStmt print:
                sb.AppendLine($"{pad}VB7.VB.DebugPrint({string.Join(", ", print.Args.Select(a => GenExpr(a, ctx)))});");
                break;
            case LabelStmt:
                if (!ctx.UsesErrorHandling)
                    sb.AppendLine($"{pad}__label_{((LabelStmt)stmt).Name}: ;");
                break;
            case GoToStmt goTo:
                if (ctx.UsesErrorHandling)
                {
                    if (!ctx.Labels.TryGetValue(goTo.Label, out var idx))
                        throw new CompileException($"Label '{goTo.Label}' is not defined");
                    sb.AppendLine($"{pad}__state = {idx};");
                    sb.AppendLine($"{pad}goto __dispatch;");
                }
                else
                {
                    sb.AppendLine($"{pad}goto __label_{goTo.Label};");
                }
                break;
            case OnErrorStmt onError:
                if (!ctx.UsesErrorHandling)
                    throw new CompileException("On Error outside procedure body");
                switch (onError.Mode)
                {
                    case OnErrorMode.ResumeNext:
                        sb.AppendLine($"{pad}__handler = -2;");
                        sb.AppendLine($"{pad}__inHandler = false;");
                        break;
                    case OnErrorMode.GoToZero:
                        sb.AppendLine($"{pad}__handler = -1;");
                        sb.AppendLine($"{pad}__inHandler = false;");
                        break;
                    case OnErrorMode.GoToMinusOne:
                        sb.AppendLine($"{pad}__handler = -1;");
                        sb.AppendLine($"{pad}__inHandler = false;");
                        sb.AppendLine($"{pad}VB7.VB.Err.Clear();");
                        break;
                    case OnErrorMode.GoToLabel:
                        if (!ctx.Labels.TryGetValue(onError.Label!, out var handlerIdx))
                            throw new CompileException($"Label '{onError.Label}' is not defined");
                        sb.AppendLine($"{pad}__handler = {handlerIdx};");
                        sb.AppendLine($"{pad}__inHandler = false;");
                        break;
                }
                break;
            case ResumeStmt resume:
            {
                if (!ctx.UsesErrorHandling)
                    throw new CompileException("Resume without On Error");
                sb.AppendLine($"{pad}if (!__inHandler || __errState < 0)");
                sb.AppendLine($"{pad}    throw new VB7.VBRuntimeException(20);");
                sb.AppendLine($"{pad}VB7.VB.Err.Clear();");
                sb.AppendLine($"{pad}__inHandler = false;");
                switch (resume.Mode)
                {
                    case ResumeMode.Retry:
                        sb.AppendLine($"{pad}__state = __errState;");
                        break;
                    case ResumeMode.Next:
                        sb.AppendLine($"{pad}__state = __errState + 1;");
                        break;
                    case ResumeMode.Label:
                        if (!ctx.Labels.TryGetValue(resume.Label!, out var resumeIdx))
                            throw new CompileException($"Label '{resume.Label}' is not defined");
                        sb.AppendLine($"{pad}__state = {resumeIdx};");
                        break;
                }
                sb.AppendLine($"{pad}__errState = -1;");
                sb.AppendLine($"{pad}goto __dispatch;");
                break;
            }
            case ErrorStmt error:
                sb.AppendLine($"{pad}VB7.VB.RaiseError({GenExpr(error.Number, ctx)});");
                break;
            case OpenStmt open:
                sb.AppendLine($"{pad}VB7.VBFile.Open({GenExpr(open.Path, ctx)}, \"{open.Mode}\", {GenExpr(open.FileNumber, ctx)});");
                break;
            case CloseStmt close:
                sb.AppendLine(close.FileNumbers.Count == 0
                    ? $"{pad}VB7.VBFile.Close();"
                    : $"{pad}VB7.VBFile.Close({string.Join(", ", close.FileNumbers.Select(e => GenExpr(e, ctx)))});");
                break;
            case ResetStmt:
                sb.AppendLine($"{pad}VB7.VBFile.CloseAll();");
                break;
            case PrintFileStmt printFile:
            {
                var items = string.Join(", ", printFile.Items.Select(i =>
                    i.Value is null ? "null" : GenExpr(i.Value, ctx)));
                if (printFile.IsWrite)
                {
                    sb.AppendLine($"{pad}VB7.VBFile.Write({GenExpr(printFile.FileNumber, ctx)}, new object?[] {{ {items} }});");
                }
                else
                {
                    var seps = new string(printFile.Items.Select(i => i.Sep).ToArray());
                    sb.AppendLine($"{pad}VB7.VBFile.Print({GenExpr(printFile.FileNumber, ctx)}, new object?[] {{ {items} }}, \"{seps}\");");
                }
                break;
            }
            case InputFileStmt input:
            {
                var tmp = $"__input{++_temp}";
                sb.AppendLine($"{pad}var {tmp} = VB7.VBFile.Input({GenExpr(input.FileNumber, ctx)}, {input.Targets.Count});");
                for (var i = 0; i < input.Targets.Count; i++)
                {
                    var targetType = Infer(input.Targets[i], ctx);
                    sb.AppendLine($"{pad}{GenTarget(input.Targets[i], ctx)} = {ConvertCode($"{tmp}[{i}]", VbType.Variant, targetType)};");
                }
                break;
            }
            case LineInputStmt lineInput:
            {
                var targetType = Infer(lineInput.Target, ctx);
                var code = $"VB7.VBFile.LineInput({GenExpr(lineInput.FileNumber, ctx)})";
                sb.AppendLine($"{pad}{GenTarget(lineInput.Target, ctx)} = {ConvertCode(code, VbType.String, targetType)};");
                break;
            }
            case EraseStmt erase:
                foreach (var target in erase.Targets)
                {
                    if (target is not NameExpr name)
                        throw new CompileException("Erase target must be an array variable");
                    var sym = Lookup(name.Name, ctx)
                        ?? throw new CompileException($"Undeclared array '{name.Name}'");
                    if (sym.Dims == 0)
                    {
                        sb.AppendLine($"{pad}throw new VB7.VBRuntimeException(13);");
                        continue;
                    }
                    var decl = FindLocalDecl(ctx.Proc.Body, name.Name);
                    var isDynamic = decl is not null && (decl.Bounds is null || decl.Bounds.Count == 0);
                    sb.AppendLine(isDynamic
                        ? $"{pad}{name.Name} = new {CsType(sym.Type, 1)}(0, -1, false);"
                        : $"{pad}{name.Name}.Erase();");
                }
                break;
            case WithStmt with:
            {
                var tmp = $"__with{++_temp}";
                Symbol sym;
                if (with.NewType is not null)
                {
                    if (!IsClassType(with.NewType))
                        throw new CompileException($"With New {with.NewType}: no such class module");
                    sb.AppendLine($"{pad}var {tmp} = new {with.NewType}();");
                    sym = new Symbol(tmp, new VbType(VbTypeKind.UserType, with.NewType),
                        0, "with", with.NewType);
                }
                else if (with.Target is NameExpr debugName &&
                    string.Equals(debugName.Name, "Debug", StringComparison.OrdinalIgnoreCase) &&
                    Lookup(debugName.Name, ctx) is null)
                {
                    // With Debug ... .Print "x" (interpreter shape).
                    sb.AppendLine($"{pad}var {tmp} = VB7.VBDebug.Instance;");
                    sym = new Symbol(tmp, VbType.Object, 0, "with", "debug");
                }
                else
                {
                    var targetType = Infer(with.Target!, ctx);
                    var refType = RefTypeOfExpr(with.Target!, ctx);
                    sb.AppendLine($"{pad}var {tmp} = {GenExpr(with.Target!, ctx)};");
                    sym = new Symbol(tmp, targetType, 0, "with", refType);
                }
                ctx.WithStack.Add((tmp, sym));
                GenBlock(sb, with.Body, ctx, indent);
                ctx.WithStack.RemoveAt(ctx.WithStack.Count - 1);
                // UDTs are value types: copy the temp back so
                // .Field assignments take effect.
                if (sym.Type.Kind == VbTypeKind.UserType &&
                    with.Target is NameExpr or MemberExpr)
                    sb.AppendLine($"{pad}{GenTarget(with.Target, ctx)} = {tmp};");
                break;
            }
            case RaiseEventStmt raise:
                GenRaiseEvent(sb, raise, ctx, indent);
                break;
            case RandomizeStmt randomize:
                sb.AppendLine(randomize.Seed is null
                    ? $"{pad}VB7.VB.Randomize();"
                    : $"{pad}VB7.VB.Randomize({GenExpr(randomize.Seed, ctx)});");
                break;
            case UnloadStmt unload:
                sb.AppendLine(WinForms
                    ? $"{pad}VB7.WinForms.VbForms.Unload({GenExpr(unload.Target, ctx)});"
                    : $"{pad}VB7.VB.Unload({GenExpr(unload.Target, ctx)});");
                break;
            case IfStmt ifStmt:
                for (var i = 0; i < ifStmt.Branches.Count; i++)
                {
                    var (cond, body) = ifStmt.Branches[i];
                    sb.AppendLine($"{pad}{(i == 0 ? "if" : "else if")} ({BoolCode(cond, ctx)})");
                    sb.AppendLine($"{pad}{{");
                    GenBlock(sb, body, ctx, indent + 1);
                    sb.AppendLine($"{pad}}}");
                }
                if (ifStmt.Else is not null)
                {
                    sb.AppendLine($"{pad}else");
                    sb.AppendLine($"{pad}{{");
                    GenBlock(sb, ifStmt.Else, ctx, indent + 1);
                    sb.AppendLine($"{pad}}}");
                }
                break;
            case SelectStmt select:
            {
                var tmp = $"__sel{++_temp}";
                var selType = Infer(select.Value, ctx);
                sb.AppendLine($"{pad}var {tmp} = {GenExpr(select.Value, ctx)};");
                var first = true;
                List<Stmt>? elseBody = null;
                foreach (var clause in select.Cases)
                {
                    if (clause.Conds is null) { elseBody = clause.Body; continue; }
                    var conds = clause.Conds.Select(c => c switch
                    {
                        CaseValue v => CompareCode("=", new NameExpr(tmp), v.Value, ctx, selType),
                        CaseRange r => $"({CompareCode(">=", new NameExpr(tmp), r.From, ctx, selType)} && {CompareCode("<=", new NameExpr(tmp), r.To, ctx, selType)})",
                        CaseIs ci => CompareCode(ci.Op, new NameExpr(tmp), ci.Value, ctx, selType),
                        _ => throw new CompileException("Bad Case condition"),
                    });
                    sb.AppendLine($"{pad}{(first ? "if" : "else if")} ({string.Join(" || ", conds)})");
                    sb.AppendLine($"{pad}{{");
                    GenBlock(sb, clause.Body, ctx, indent + 1);
                    sb.AppendLine($"{pad}}}");
                    first = false;
                }
                if (elseBody is not null)
                {
                    if (!first) sb.AppendLine($"{pad}else");
                    sb.AppendLine($"{pad}{{");
                    GenBlock(sb, elseBody, ctx, indent + 1);
                    sb.AppendLine($"{pad}}}");
                }
                break;
            }
            case ForStmt forStmt:
            {
                var varType = Lookup(forStmt.Var, ctx)?.Type ?? VbType.Long;
                var toTmp = $"__to{++_temp}";
                var stepTmp = $"__step{++_temp}";
                sb.AppendLine($"{pad}{forStmt.Var} = {ConvertCode(GenExpr(forStmt.From, ctx), Infer(forStmt.From, ctx), varType)};");
                sb.AppendLine($"{pad}var {toTmp} = {ConvertCode(GenExpr(forStmt.To, ctx), Infer(forStmt.To, ctx), VbType.Double)};");
                sb.AppendLine($"{pad}var {stepTmp} = {(forStmt.Step is null ? "1.0" : ConvertCode(GenExpr(forStmt.Step, ctx), Infer(forStmt.Step, ctx), VbType.Double))};");
                sb.AppendLine($"{pad}for (; {stepTmp} >= 0 ? {forStmt.Var} <= {toTmp} : {forStmt.Var} >= {toTmp}; " +
                              $"{forStmt.Var} = {ConvertCode($"{forStmt.Var} + {stepTmp}", VbType.Double, varType)})");
                sb.AppendLine($"{pad}{{");
                GenBlock(sb, forStmt.Body, ctx, indent + 1);
                sb.AppendLine($"{pad}}}");
                break;
            }
            case DoStmt doStmt:
            {
                if (doStmt.PreCond is not null)
                {
                    var cond = BoolCode(doStmt.PreCond, ctx);
                    if (doStmt.PreUntil) cond = $"!({cond})";
                    sb.AppendLine($"{pad}while ({cond})");
                    sb.AppendLine($"{pad}{{");
                    GenBlock(sb, doStmt.Body, ctx, indent + 1);
                    sb.AppendLine($"{pad}}}");
                }
                else if (doStmt.PostCond is not null)
                {
                    var cond = BoolCode(doStmt.PostCond, ctx);
                    if (doStmt.PostUntil) cond = $"!({cond})";
                    sb.AppendLine($"{pad}do");
                    sb.AppendLine($"{pad}{{");
                    GenBlock(sb, doStmt.Body, ctx, indent + 1);
                    sb.AppendLine($"{pad}}} while ({cond});");
                }
                else
                {
                    sb.AppendLine($"{pad}while (true)");
                    sb.AppendLine($"{pad}{{");
                    GenBlock(sb, doStmt.Body, ctx, indent + 1);
                    sb.AppendLine($"{pad}}}");
                }
                break;
            }
            case WhileStmt whileStmt:
                sb.AppendLine($"{pad}while ({BoolCode(whileStmt.Cond, ctx)})");
                sb.AppendLine($"{pad}{{");
                GenBlock(sb, whileStmt.Body, ctx, indent + 1);
                sb.AppendLine($"{pad}}}");
                break;
            case ExitStmt exit:
                sb.AppendLine(exit.What switch
                {
                    "For" or "Do" => $"{pad}break;",
                    "Sub" => $"{pad}return;",
                    "Function" or "Property" => ctx.Proc.IsFunction
                        ? $"{pad}return __ret;"
                        : $"{pad}return;",
                    _ => throw new CompileException($"Unsupported Exit {exit.What}"),
                });
                break;
            case ReDimStmt redim:
            {
                var sym = Lookup(redim.Name, ctx)
                    ?? throw new CompileException($"ReDim of undeclared array '{redim.Name}'");
                var decl = FindLocalDecl(ctx.Proc.Body, redim.Name);
                var isFixed = decl is not null && decl.Bounds is { Count: > 0 };
                if (isFixed)
                {
                    sb.AppendLine($"{pad}throw new VB7.VBRuntimeException(10);");
                    break;
                }
                if (redim.Preserve && sym.Dims > 0 && redim.Bounds.Count != sym.Dims)
                {
                    sb.AppendLine($"{pad}throw new VB7.VBRuntimeException(9);");
                    break;
                }
                var args = new List<string>();
                foreach (var (lo, hi) in redim.Bounds)
                {
                    args.Add(lo is null ? ctx.Module.OptionBase.ToString() : BoundCode(lo, ctx));
                    args.Add(BoundCode(hi, ctx));
                }
                args.Add(redim.Preserve ? "true" : "false");
                sb.AppendLine($"{pad}{redim.Name}.ReDim({string.Join(", ", args)});");
                break;
            }
            case EndStmt:
                sb.AppendLine($"{pad}System.Environment.Exit(0);");
                break;
            default:
                throw new CompileException($"Unsupported statement {stmt.GetType().Name}");
        }
    }

    private void GenRaiseEvent(StringBuilder sb, RaiseEventStmt raise, Ctx ctx, int indent)
    {
        var pad = Pad(indent);
        var ev = (ctx.Module.Events ?? new List<EventDecl>()).FirstOrDefault(e =>
            string.Equals(e.Name, raise.Name, StringComparison.OrdinalIgnoreCase))
            ?? throw new CompileException(
                $"RaiseEvent {raise.Name}: event is not declared in module {ctx.Module.Name}");
        var argCodes = new List<string>();
        var writeBacks = new List<string>();
        for (var i = 0; i < ev.Params.Count; i++)
        {
            var param = ev.Params[i];
            var arg = i < raise.Args.Count ? raise.Args[i].Value : null;
            if (param.ByRef)
            {
                if (arg is NameExpr or MemberExpr)
                {
                    argCodes.Add($"ref {GenTarget(arg, ctx)}");
                }
                else
                {
                    var tmp = $"__ev{++_temp}";
                    sb.AppendLine($"{pad}{CsType(param.Type)} {tmp} = " +
                        $"{(arg is null ? DefaultValue(param.Type) : ConvertCode(GenExpr(arg, ctx), Infer(arg, ctx), param.Type))};");
                    argCodes.Add($"ref {tmp}");
                }
            }
            else
            {
                argCodes.Add(arg is null
                    ? DefaultValue(param.Type)
                    : ConvertCode(GenExpr(arg, ctx), Infer(arg, ctx), param.Type));
            }
        }
        sb.AppendLine($"{pad}{ev.Name}?.Invoke({string.Join(", ", argCodes)});");
    }

    private void GenAssign(StringBuilder sb, Expr target, Expr value, Ctx ctx,
        int indent, bool isSet)
    {
        var pad = Pad(indent);
        // Direct .NET call with ref/out args needs temps + write-back.
        if (TryGenDirectCallWithWriteBack(sb, value, ctx, indent,
                resultCode =>
                {
                    var targetType = Infer(target, ctx);
                    var converted = ConvertCode(resultCode, Infer(value, ctx), targetType);
                    return $"{GenTarget(target, ctx, isSet)} = {converted};";
                }))
            return;
        // Indexed property assignment: lst.List(0) = "x",
        // lst.Selected(0) = True, obj.Prop(i) = v -> set_X(i, v).
        if (target is CallExpr { Target: MemberExpr indexed } call &&
            IndexedPropertySetter(indexed, ctx) is { } setter)
        {
            var idx = call.Args.Select((a, i) =>
                ConvertCode(GenExpr(a.Value!, ctx), Infer(a.Value!, ctx),
                    setter.Setter is not null && i < setter.Setter.Params.Count - 1
                        ? setter.Setter.Params[i].Type : VbType.Long));
            var converted = ConvertCode(GenExpr(value, ctx), Infer(value, ctx),
                setter.Setter is { Params.Count: > 0 }
                    ? setter.Setter.Params[^1].Type : Infer(target, ctx));
            sb.AppendLine($"{pad}{setter.Code}({string.Join(", ", idx)}, {converted});");
            return;
        }
        // Module-level indexed property assignment: Item(1) = "x".
        if (target is CallExpr { Target: NameExpr propName } propCall
            && Lookup(propName.Name, ctx) is not { Dims: > 0 }
            && FindProperty(propName.Name, ctx) is { } propGroup)
        {
            var setterProc = propGroup.Group.FirstOrDefault(pr =>
                pr.Kind == (isSet ? ProcKind.PropertySet : ProcKind.PropertyLet))
                ?? propGroup.Group.FirstOrDefault(pr =>
                    pr.Kind is ProcKind.PropertyLet or ProcKind.PropertySet);
            if (setterProc is null)
                throw new CompileException(
                    $"Property '{propName.Name}' has no Property Let/Set");
            var synthetic = new CallExpr(propCall.Target,
                propCall.Args.Concat(new[] { new CallArg(value, false) }).ToList());
            var qualifier = propGroup.Module == ctx.Module
                ? null : propGroup.Module.Name;
            var setterName = (setterProc.Kind == ProcKind.PropertySet
                && propGroup.Group.Any(pr => pr.Kind == ProcKind.PropertyLet)
                ? "setobj_" : "set_") + setterProc.Name;
            sb.AppendLine($"{pad}{GenUserCall(propGroup.Module, setterProc, synthetic, ctx, qualifier, setterName)};");
            return;
        }
        // Assigning a get-only property is a VB6 compile error, not C#.
        if (target is NameExpr bareName
            && Lookup(bareName.Name, ctx) is null
            && FindProperty(bareName.Name, ctx) is { } bareGroup
            && !bareGroup.Group.Any(pr =>
                pr.Kind is ProcKind.PropertyLet or ProcKind.PropertySet))
            throw new CompileException(
                $"Property '{bareName.Name}' has no Property Let/Set");
        var targetType2 = Infer(target, ctx);
        var code = ConvertCode(GenExpr(value, ctx), Infer(value, ctx), targetType2,
            allowNull: IsNothingLiteral(value)
                && targetType2.Kind == VbTypeKind.UserType);
        // arr(i) = tmp where arr is a Variant-array (generic) parameter:
        // element type is the type parameter.
        if (target is CallExpr { Target: NameExpr arrName } &&
            Lookup(arrName.Name, ctx)?.RefType is { } rt &&
            rt.StartsWith("variantarray:"))
            code = $"VB7.VB.ConvertTo<{rt["variantarray:".Length..]}>({GenExpr(value, ctx)})";
        sb.AppendLine($"{pad}{GenTarget(target, ctx, isSet)} = {code};");
    }

    private void GenCallStatement(StringBuilder sb, Expr call, Ctx ctx, int indent)
    {
        var pad = Pad(indent);
        if (TryGenDirectCallWithWriteBack(sb, call, ctx, indent,
                resultCode => $"_ = {resultCode};"))
            return;
        var saved = ctx.SubCallAllowed;
        ctx.SubCallAllowed = true;
        try { sb.AppendLine($"{pad}{GenExpr(call, ctx)};"); }
        finally { ctx.SubCallAllowed = saved; }
    }

    private string BoolCode(Expr e, Ctx ctx) =>
        $"VB7.VB.Truthy({GenExpr(e, ctx)})";

    private string CompareCode(string op, Expr left, Expr right, Ctx ctx,
        VbType? leftTypeOverride = null)
    {
        var lt = leftTypeOverride ?? Infer(left, ctx);
        var rt = Infer(right, ctx);
        var l = left is NameExpr n && n.Name.StartsWith("__sel") ? n.Name : GenExpr(left, ctx);
        var r = GenExpr(right, ctx);
        if (lt.Kind is VbTypeKind.String or VbTypeKind.Date or VbTypeKind.Variant ||
            rt.Kind is VbTypeKind.String or VbTypeKind.Date or VbTypeKind.Variant)
        {
            var cmp = ctx.Module.OptionCompareText
                ? $"VB7.VB.Compare({l}, {r}, true)"
                : $"VB7.VB.Compare({l}, {r})";
            return op switch
            {
                "=" => $"{cmp} == 0", "<>" => $"{cmp} != 0",
                "<" => $"{cmp} < 0", ">" => $"{cmp} > 0",
                "<=" => $"{cmp} <= 0", ">=" => $"{cmp} >= 0",
                _ => throw new CompileException($"Bad comparison {op}"),
            };
        }
        // Enum values compare numerically in VB6 (f = 17).
        if (lt.Kind == VbTypeKind.EnumType) l = $"(int)({l})";
        if (rt.Kind == VbTypeKind.EnumType) r = $"(int)({r})";
        var csOp = op switch { "=" => "==", "<>" => "!=", _ => op };
        return $"({l} {csOp} {r})";
    }

    // ---- targets / inference ---------------------------------------------
    private string GenTarget(Expr target, Ctx ctx, bool isSet = false) => target switch
    {
        NameExpr n => GenNameTarget(n, ctx),
        MemberExpr m => GenMemberTarget(m, ctx, isSet),
        CallExpr c => GenArrayIndex(c, ctx),
        _ => throw new CompileException($"Unsupported assignment target: {target}"),
    };

    private string GenNameTarget(NameExpr n, Ctx ctx)
    {
        if (ctx.Scope.TryGetValue(n.Name, out var local))
            return local.Name;
        var sym = Lookup(n.Name, ctx);
        if (sym is not null)
            return Qualify(sym, ctx);
        // Property of own module / public property of standard module.
        var prop = FindProperty(n.Name, ctx);
        if (prop is not null)
            return prop.Value.Module == ctx.Module
                ? n.Name
                : $"{prop.Value.Module.Name}.{n.Name}";
        throw new CompileException($"Undeclared variable '{n.Name}' (Option Explicit)");
    }

    private string Qualify(Symbol sym, Ctx ctx)
    {
        if (sym.Kind == "enummember") return $"{sym.Type.Name}.{sym.Name}";
        if (sym.Owner is not null && sym.Owner != ctx.Module &&
            sym.Owner.Kind == ModuleKind.Standard)
            return $"{sym.Owner.Name}.{sym.Name}";
        return sym.Name;
    }

    private (ModuleAst Module, List<ProcDecl> Group)? FindProperty(string name, Ctx ctx)
    {
        var own = PropertyGroups(ctx.Module).FirstOrDefault(g =>
            string.Equals(g[0].Name, name, StringComparison.OrdinalIgnoreCase));
        if (own is not null) return (ctx.Module, own);
        foreach (var module in _standard.Values)
        {
            if (module == ctx.Module) continue;
            var group = PropertyGroups(module).FirstOrDefault(g =>
                g.Any(p => p.IsPublic) &&
                string.Equals(g[0].Name, name, StringComparison.OrdinalIgnoreCase));
            if (group is not null) return (module, group);
        }
        return null;
    }

    private string GenMemberTarget(MemberExpr m, Ctx ctx, bool isSet)
    {
        // With-block .Name
        if (m.Target is null)
        {
            if (ctx.WithStack.Count == 0)
                throw new CompileException(
                    $"'.{m.Name}' used outside a With block (VB6 error 91 at run time)");
            var (temp, sym) = ctx.WithStack[^1];
            return MemberTargetCode(temp, sym, m.Name, ctx, isSet);
        }
        if (m.Target is NameExpr errName &&
            string.Equals(errName.Name, "Err", StringComparison.OrdinalIgnoreCase))
            return $"VB7.VB.Err.{m.Name}";
        // Module-qualified standard-module member.
        if (m.Target is NameExpr modName && _standard.TryGetValue(modName.Name, out var stdModule))
            return $"{stdModule.Name}.{m.Name}";
        if (m.Target is NameExpr formName && _forms.TryGetValue(formName.Name, out var formModule))
            return $"{formModule.Name}.Default.{m.Name}";
        // Tracked .NET object in an Object variable needs its cast
        // for property assignment too (list.Capacity = 10).
        var targetCode = DotNetCastCode(m.Target, ctx);
        var targetSym = SymbolOfExpr(m.Target, ctx);
        return MemberTargetCode(targetCode, targetSym, m.Name, ctx, isSet);
    }

    private string MemberTargetCode(string targetCode, Symbol? targetSym,
        string member, Ctx ctx, bool isSet)
    {
        // Class property with both Let and Set: Set uses setobj_ method.
        if (isSet && targetSym?.RefType is { } refType && IsClassType(refType))
        {
            var group = PropertyGroups(_classes[refType]).FirstOrDefault(g =>
                string.Equals(g[0].Name, member, StringComparison.OrdinalIgnoreCase));
            if (group is not null &&
                group.Any(p => p.Kind == ProcKind.PropertyLet) &&
                group.Any(p => p.Kind == ProcKind.PropertySet))
                return $"{targetCode}.setobj_{member}";
        }
        return $"{targetCode}.{member}";
    }

    private Symbol? SymbolOfExpr(Expr e, Ctx ctx) => e switch
    {
        NameExpr n => Lookup(n.Name, ctx),
        MemberExpr { Target: null } => ctx.WithStack.Count > 0 ? ctx.WithStack[^1].Sym : null,
        NewExpr n => new Symbol("", new VbType(VbTypeKind.UserType, n.TypeName), 0, "new", n.TypeName),
        // Control-array element: cmd(0).Caption — the element is a control.
        CallExpr { Target: NameExpr n } when Lookup(n.Name, ctx) is { } sym &&
            IsControlRef(sym.RefType) => sym with { Dims = 0 },
        _ => null,
    };

    private string? RefTypeOfExpr(Expr e, Ctx ctx) => SymbolOfExpr(e, ctx)?.RefType;

    /// <summary>
    /// A variable declared As Object/Variant but tracked as holding a
    /// .NET type needs a cast for direct member access in C#.
    /// </summary>
    private string DotNetCastCode(Expr e, Ctx ctx)
    {
        var code = GenExpr(e, ctx);
        var sym = SymbolOfExpr(e, ctx);
        if (sym?.RefType is { } refType && refType.StartsWith("dotnet:") &&
            sym.Type.Kind is VbTypeKind.Object or VbTypeKind.Variant)
        {
            var type = ResolveDotNetType(refType["dotnet:".Length..]);
            return $"(({CsTypeName(type)}){code})";
        }
        return code;
    }

    private string GenArrayIndex(CallExpr c, Ctx ctx)
    {
        if (c.Target is NameExpr n)
        {
            var sym = Lookup(n.Name, ctx)
                ?? throw new CompileException($"Undeclared array '{n.Name}'");
            if (sym.Dims == 0)
                throw new CompileException($"'{n.Name}' is not an array");
            var idx = c.Args.Select(a =>
                ConvertCode(GenExpr(a.Value!, ctx), Infer(a.Value!, ctx), VbType.Long));
            return $"{Qualify(sym, ctx)}[{string.Join(", ", idx)}]";
        }
        if (c.Target is MemberExpr m)
        {
            // Indexed property or control List(i) or array field.
            var memberType = InferMember(m, ctx);
            var targetCode = GenMemberTarget(m, ctx, isSet: false);
            var idx = c.Args.Select(a =>
                ConvertCode(GenExpr(a.Value!, ctx), Infer(a.Value!, ctx), VbType.Long));
            // VBControl.List(i) and indexed class properties use get_/set_.
            if (IsIndexedProperty(m, ctx))
                return $"{targetCode}[{string.Join(", ", idx)}]";
            return $"{targetCode}[{string.Join(", ", idx)}]";
        }
        throw new CompileException("Only named arrays can be indexed");
    }

    /// <summary>VB6 indexed control properties lowered to get_/set_.</summary>
    private static readonly HashSet<string> ControlIndexedProperties =
        new(StringComparer.OrdinalIgnoreCase) { "List", "Selected", "ItemData" };

    /// <summary>Setter call target for an indexed-property assignment
    /// (control List/Selected/ItemData, class indexed Property Let),
    /// or null when the target is a plain array element.</summary>
    private (string Code, ProcDecl? Setter)? IndexedPropertySetter(MemberExpr m, Ctx ctx)
    {
        var sym = m.Target is null
            ? (ctx.WithStack.Count > 0 ? ctx.WithStack[^1].Sym : null)
            : SymbolOfExpr(m.Target, ctx);
        if (IsControlRef(sym?.RefType) && ControlIndexedProperties.Contains(m.Name))
        {
            var canonical = ControlIndexedProperties.First(p =>
                string.Equals(p, m.Name, StringComparison.OrdinalIgnoreCase));
            var targetCode = m.Target is null
                ? ctx.WithStack[^1].Temp
                : GenExpr(m.Target, ctx);
            return ($"{targetCode}.set_{canonical}", null);
        }
        // Indexed OCX property (grid.TextMatrix(r, c) = "x") with a
        // type-library model: same get_/set_ lowering.
        if (IsControlRef(sym?.RefType) &&
            IsOcxIndexedProperty(ControlTypeOf(sym?.RefType), m.Name))
        {
            var targetCode = m.Target is null
                ? ctx.WithStack[^1].Temp
                : GenExpr(m.Target, ctx);
            return ($"{targetCode}.set_{m.Name}", null);
        }
        if (IsIndexedProperty(m, ctx))
        {
            var sym2 = m.Target is null
                ? (ctx.WithStack.Count > 0 ? ctx.WithStack[^1].Sym : null)
                : SymbolOfExpr(m.Target, ctx);
            var setterProc = sym2?.RefType is { } rt && IsClassType(rt)
                ? PropertyGroups(_classes[rt])
                    .FirstOrDefault(g => string.Equals(g[0].Name, m.Name,
                        StringComparison.OrdinalIgnoreCase))
                    ?.FirstOrDefault(pr => pr.Kind is ProcKind.PropertyLet
                        or ProcKind.PropertySet)
                : null;
            return ($"{GenMemberTarget(m, ctx, isSet: false).Replace(
                "." + m.Name, ".set_" + m.Name)}", setterProc);
        }
        return null;
    }

    private bool IsIndexedProperty(MemberExpr m, Ctx ctx)
    {
        var sym = m.Target is null
            ? (ctx.WithStack.Count > 0 ? ctx.WithStack[^1].Sym : null)
            : SymbolOfExpr(m.Target, ctx);
        if (sym?.RefType is { } refType && IsClassType(refType))
        {
            var group = PropertyGroups(_classes[refType]).FirstOrDefault(g =>
                string.Equals(g[0].Name, m.Name, StringComparison.OrdinalIgnoreCase));
            return group is not null &&
                   ((group.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet)?.Params.Count ?? 0) > 0);
        }
        return false;
    }

    private VbType Infer(Expr e, Ctx ctx) => e switch
    {
        LiteralExpr lit => lit.Type,
        NameExpr n => InferName(n, ctx),
        MemberExpr m => InferMember(m, ctx),
        CallExpr c => InferCall(c, ctx),
        NewExpr n => new VbType(VbTypeKind.UserType, n.TypeName),
        UnaryExpr u => u.Op == "Not"
            ? Infer(u.Operand, ctx).Kind switch
              {
                  VbTypeKind.Boolean => VbType.Boolean,
                  VbTypeKind.Variant or VbTypeKind.Object => VbType.Variant,
                  _ => VbType.Long,
              }
            : Infer(u.Operand, ctx).Kind is VbTypeKind.Variant or VbTypeKind.Object
                    or VbTypeKind.String or VbTypeKind.Boolean
                ? VbType.Variant
                : Infer(u.Operand, ctx),
        BinaryExpr b => InferBinary(b, ctx),
        _ => VbType.Variant,
    };

    private VbType InferName(NameExpr n, Ctx ctx)
    {
        if (string.Equals(n.Name, "Me", StringComparison.OrdinalIgnoreCase))
            return new VbType(VbTypeKind.UserType, ctx.Module.Name);
        var sym = Lookup(n.Name, ctx);
        if (sym is not null)
            return sym.Dims == 1 ? sym.Type with { IsArray = true } : sym.Type;
        var prop = FindProperty(n.Name, ctx);
        if (prop is not null)
        {
            var get = prop.Value.Group.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
            if (get is not null) return get.ReturnType;
        }
        if (string.Equals(n.Name, "Empty", StringComparison.OrdinalIgnoreCase))
            return VbType.Variant;
        if (BuiltIns.Contains(n.Name)) return BuiltInReturnType(n.Name);
        if (VbConstants.TryGetValue(n.Name, out var constCode))
            return constCode.StartsWith("\"") ? VbType.String : VbType.Long;
        if (OcxConstantCode(n.Name) is not null)
            return VbType.Long;
        if (_forms.ContainsKey(n.Name))
            return new VbType(VbTypeKind.UserType, n.Name);
        if (FindProc(n.Name, ctx) is { } found
            && found.Proc.Kind == ProcKind.Function
            && found.Proc.Params.All(p => p.Optional || p.ParamArray))
            return found.Proc.ReturnType;
        throw new CompileException($"Undeclared name '{n.Name}'");
    }

    /// <summary>.NET type of an expression when known statically:
    /// dotnet:-tracked variable or ADODB-typed expression.</summary>
    private Type? DotNetTypeOfExpr(Expr? e, Ctx ctx)
    {
        if (e is null) return null;
        var sym = SymbolOfExpr(e, ctx);
        if (sym?.RefType is { } rt && rt.StartsWith("dotnet:"))
            return ResolveDotNetType(rt["dotnet:".Length..]);
        var type = Infer(e, ctx);
        if (type.Kind == VbTypeKind.UserType && IsAdoType(type.Name))
            return ResolveDotNetType(AdoCsName(type.Name!));
        return null;
    }

    private VbType InferMember(MemberExpr m, Ctx ctx)
    {
        if (m.Target is NameExpr ocxQual &&
            Lookup(ocxQual.Name, ctx) is null &&
            OcxQualifiedCode(ocxQual.Name, m.Name) is not null)
            return VbType.Long;
        if (m.Target is NameExpr enumName &&
            _modules.Any(mod => mod.Enums.Any(e =>
                string.Equals(e.Name, enumName.Name, StringComparison.OrdinalIgnoreCase))))
            return new VbType(VbTypeKind.EnumType, enumName.Name);
        if (m.Target is NameExpr errName &&
            string.Equals(errName.Name, "Err", StringComparison.OrdinalIgnoreCase))
            return m.Name.ToLowerInvariant() switch
            {
                "number" or "lastdllerror" => VbType.Long,
                _ => VbType.String,
            };
        if (m.Target is NameExpr modName && _standard.TryGetValue(modName.Name, out var std))
        {
            var sym = LookupModuleMember(std, m.Name, includePrivate: false);
            if (sym is not null) return sym.Type;
            var group = PropertyGroups(std).FirstOrDefault(g =>
                string.Equals(g[0].Name, m.Name, StringComparison.OrdinalIgnoreCase));
            var get = group?.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
            if (get is not null) return get.ReturnType;
            throw new CompileException($"Module {std.Name} has no member '{m.Name}'");
        }

        var targetSym = m.Target is null
            ? (ctx.WithStack.Count > 0 ? ctx.WithStack[^1].Sym : null)
            : SymbolOfExpr(m.Target, ctx);
        var targetType = m.Target is null
            ? targetSym?.Type ?? VbType.Variant
            : Infer(m.Target, ctx);

        if (IsControlRef(targetSym?.RefType))
            return ControlMemberType(m.Name, ControlTypeOf(targetSym?.RefType));
        if (targetType.Kind == VbTypeKind.UserType &&
            targetType.Name is not null &&
            OcxMemberVbType(targetType.Name, m.Name) is { } ocxMember)
            return ocxMember;
        if (targetType.Kind == VbTypeKind.UserType && targetType.Name is not null)
        {
            if (_modules.Any(mod => mod.Types.Any(t =>
                    string.Equals(t.Name, targetType.Name, StringComparison.OrdinalIgnoreCase))))
            {
                var typeDecl = _modules.SelectMany(mod => mod.Types).First(t =>
                    string.Equals(t.Name, targetType.Name, StringComparison.OrdinalIgnoreCase));
                var field = typeDecl.Fields.FirstOrDefault(f =>
                    string.Equals(f.Name, m.Name, StringComparison.OrdinalIgnoreCase));
                if (field.Name is null)
                    throw new CompileException($"Type '{targetType.Name}' has no field '{m.Name}'");
                return field.Type;
            }
            var classModule = IsClassType(targetType.Name) ? _classes[targetType.Name]
                : IsFormType(targetType.Name) ? _forms[targetType.Name]
                : null;
            if (classModule is not null)
            {
                var sym = LookupModuleMember(classModule, m.Name, includePrivate: true);
                if (sym is not null)
                {
                    CheckMemberAccess(classModule, sym.IsPublic, m.Name, ctx);
                    return sym.Type;
                }
                var group = PropertyGroups(classModule).FirstOrDefault(g =>
                    string.Equals(g[0].Name, m.Name, StringComparison.OrdinalIgnoreCase));
                var get = group?.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
                if (get is not null)
                {
                    CheckMemberAccess(classModule,
                        group!.Any(p => p.IsPublic), m.Name, ctx);
                    return get.ReturnType;
                }
                // Interface property through class-typed variable.
                foreach (var impl in classModule.Implements ?? new List<string>())
                {
                    if (!_classes.TryGetValue(impl, out var iface)) continue;
                    var ig = PropertyGroups(iface).FirstOrDefault(g =>
                        string.Equals(g[0].Name, m.Name, StringComparison.OrdinalIgnoreCase));
                    var iget = ig?.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
                    if (iget is not null) return iget.ReturnType;
                }
                if (classModule.Kind == ModuleKind.Form &&
                    FormMemberType(m.Name) is { } formType)
                    return formType;
                throw new CompileException(
                    $"Class {targetType.Name} has no member '{m.Name}' (VB6 error 438)");
            }
        }
        if (targetSym?.RefType is { } refType && refType.StartsWith("dotnet:"))
        {
            var dotNetType = ResolveDotNetType(refType["dotnet:".Length..]);
            var prop = dotNetType.GetProperties().FirstOrDefault(p =>
                string.Equals(p.Name, m.Name, StringComparison.OrdinalIgnoreCase));
            if (prop is not null) return MapDotNetType(prop.PropertyType);
            return VbType.Variant;
        }
        if (targetType.Kind == VbTypeKind.UserType && IsAdoType(targetType.Name))
        {
            var dotNetType = ResolveDotNetType(AdoCsName(targetType.Name!));
            var prop = dotNetType.GetProperties().FirstOrDefault(p =>
                string.Equals(p.Name, m.Name, StringComparison.OrdinalIgnoreCase));
            if (prop is not null) return MapDotNetType(prop.PropertyType);
            return VbType.Variant;
        }
        // Parameterless .NET method used without parentheses
        // (VB6: Set rs = cmd.Execute, Debug.Print cn.BeginTrans).
        if (DotNetTypeOfExpr(m.Target, ctx) is { } methodType)
        {
            var method = methodType.GetMethods().FirstOrDefault(mi =>
                string.Equals(mi.Name, m.Name, StringComparison.OrdinalIgnoreCase) &&
                mi.GetParameters().All(par => par.IsOptional));
            if (method is not null) return MapDotNetType(method.ReturnType);
        }
        if (targetType.Kind == VbTypeKind.Object || targetType.Kind == VbTypeKind.Variant)
            return VbType.Variant;
        throw new CompileException($"Member access '.{m.Name}' is not supported here");
    }

    private VbType ControlMemberType(string name, string controlType = "")
    {
        // OCX member with a type-library model: the real type, so
        // assignments/conversions match the generated facade.
        if (OcxMemberVbType(controlType, name) is { } ocxType)
            return ocxType;
        if (CustomInfoForType(controlType) is { } customInfo)
        {
            var typeName = customInfo.FindProperty(name)?.TypeName ??
                customInfo.FindField(name)?.TypeName ??
                customInfo.FindMethods(name)
                    .FirstOrDefault()?.ReturnTypeName;
            if (typeName is not null)
                return CustomValueCodec.VbTypeNameFor(typeName)
                    .ToLowerInvariant() switch
                {
                    "string" => VbType.String,
                    "boolean" => VbType.Boolean,
                    "integer" => new VbType(VbTypeKind.Integer),
                    "long" => VbType.Long,
                    "single" => new VbType(VbTypeKind.Single),
                    "double" => VbType.Double,
                    "date" => VbType.Date,
                    "byte" => new VbType(VbTypeKind.Byte),
                    "currency" => new VbType(VbTypeKind.Currency),
                    "object" => VbType.Object,
                    _ => VbType.Variant,
                };
        }
        var shortType = controlType[(controlType.LastIndexOf('.') + 1)..];
        // Value differs per control: OptionButton/CommandButton Boolean,
        // CheckBox 0/1/2 and scroll bars Integer/Long. Headless
        // VBControl.Value is one int field, so headless stays Long
        // (True converts to -1, as in VB6).
        if (WinForms && name.Equals("Value", StringComparison.OrdinalIgnoreCase) &&
            shortType is "OptionButton" or "CommandButton")
            return VbType.Boolean;
        if (shortType == "NumericUpDown" &&
            name.ToLowerInvariant() is "value" or "minimum" or
                "maximum" or "increment")
            return VbType.Double;
        return name.ToLowerInvariant() switch
        {
            "text" or "caption" or "seltext" or "name" or "filename" or
            "title" or "filter" or "selectedpath" or "description" or
            "customformat" or "balloontiptitle" or "balloontiptext" or
            "initialdirectory" or "defaultext" or "safefilename"
                => VbType.String,
            "enabled" or "visible" or "locked" or "multiline" or "checked" or
            "tabstop" or "autosize" or "sorted" or "stretch" => VbType.Boolean,
            "tag" or "picture" or "font" or "container" or "datasource" or
            // .NET control collections / sub-objects: member calls on
            // these (TreeView.Nodes.Add …) generate directly.
            "nodes" or "items" or "tabpages" or "columns" or "controls" or
            "dropdownitems" or "selectednode" or "selecteditem" or
            "selectedtab" or "panel1" or "panel2" or "icon" or
            "imagelist" or "contextmenustrip" => VbType.Object,
            _ => VbType.Long,
        };
    }

    private VbType InferCall(CallExpr c, Ctx ctx)
    {
        if (c.Target is NameExpr n)
        {
            var sym = Lookup(n.Name, ctx);
            if (sym is { Dims: > 0 }) return sym.Type;
            var found = FindProc(n.Name, ctx);
            if (found is not null) return found.Value.Proc.ReturnType;
            if (BuiltIns.Contains(n.Name)) return BuiltInReturnType(n.Name);
            var prop = FindProperty(n.Name, ctx);
            var get = prop?.Group.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
            if (get is not null) return get.ReturnType;
        }
        if (c.Target is MemberExpr m)
        {
            if (IsDotNetCall(c, "Call") || IsDotNetCall(c, "Invoke") ||
                IsDotNetCall(c, "CallGeneric"))
                return InferDotNetCall(c, ctx);
            if (IsDotNetCall(c, "New")) return VbType.Object;
            if (IsDotNetCall(c, "JsonSerialize")) return VbType.String;
            if (IsDotNetCall(c, "JsonDeserialize")) return InferJsonDeserialize(c);
            if (IsDotNetCall(c, "HttpGet") || IsDotNetCall(c, "HttpPost")) return VbType.String;
            // Instance method / indexed property / control List(i).
            var targetSym = m.Target is null
                ? (ctx.WithStack.Count > 0 ? ctx.WithStack[^1].Sym : null)
                : SymbolOfExpr(m.Target, ctx);
            if (IsControlRef(targetSym?.RefType))
                return m.Name.ToLowerInvariant() switch
                {
                    "list" => VbType.String,
                    "selected" => VbType.Boolean,
                    "itemdata" => VbType.Long,
                    "point" => VbType.Long,
                    _ => VbType.Variant,
                };
            var targetType = m.Target is null
                ? targetSym?.Type ?? VbType.Variant
                : Infer(m.Target, ctx);
            if (targetType.Kind == VbTypeKind.UserType && targetType.Name is not null &&
                (IsClassType(targetType.Name) || IsFormType(targetType.Name)))
            {
                var classModule = IsClassType(targetType.Name)
                    ? _classes[targetType.Name] : _forms[targetType.Name];
                var proc = classModule.Procs.FirstOrDefault(p =>
                    string.Equals(p.Name, m.Name, StringComparison.OrdinalIgnoreCase));
                if (proc is not null) return proc.ReturnType;
                var group = PropertyGroups(classModule).FirstOrDefault(g =>
                    string.Equals(g[0].Name, m.Name, StringComparison.OrdinalIgnoreCase));
                var get = group?.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
                if (get is not null) return get.ReturnType;
                var sym = LookupModuleMember(classModule, m.Name, includePrivate: true);
                if (sym is { Dims: > 0 }) return sym.Type;
                if (FindImplementedProc(classModule, m.Name) is { } impl)
                    return impl.Proc.ReturnType;
            }
            if (targetSym?.RefType is { } refType && refType.StartsWith("dotnet:"))
            {
                var dotNetType = ResolveDotNetType(refType["dotnet:".Length..]);
                var method = SelectDotNetMethod(dotNetType, m.Name, c.Args, ctx,
                    isStatic: false, genericTypeArgs: null);
                if (method is not null) return MapDotNetType(method.ReturnType);
            }
            return VbType.Variant;
        }
        return VbType.Variant;
    }

    private static VbType BuiltInReturnType(string name) => name.ToLowerInvariant() switch
    {
        "asc" or "ubound" or "lbound" or
        "year" or "month" or "day" or "hour" or "minute" or "second" or "weekday" or "msgbox" or
        "freefile" or "rgb" or "qbcolor"
            => VbType.Long,
        "loadpicture" => VbType.Object,
        "eof" => VbType.Boolean,
        "cint" => VbType.Integer,
        "clng" => VbType.Long,
        "cdbl" or "abs" or "int" or "fix" or "sqr" or "round" or "sgn" or
        "sin" or "cos" or "tan" or "atn" or "exp" or "log" or "rnd" => VbType.Double,
        "csng" => VbType.Single,
        "cbyte" => VbType.Byte,
        "cbool" or "isnumeric" or "isdate" or "isnull" or "isempty" or "isarray" or "isobject" => VbType.Boolean,
        "vartype" => VbType.Long,
        "cdate" or "now" or "date" or "time" or "dateserial" or "timeserial" or "dateadd" => VbType.Date,
        "datediff" => VbType.Long,
        "split" => VbType.String with { IsArray = true },
        "array" => VbType.Variant with { IsArray = true },
        // Null-propagating builtins may yield Null, so they are
        // Variant-typed for codegen (assignment converts, IsNull works).
        "iif" or "choose" or "switch" or "cvar" or "val" or "len"
            or "instr" or "instrrev" or "left" or "right" or "mid"
            or "trim" or "ltrim" or "rtrim" or "ucase" or "lcase"
            or "replace" or "strreverse" => VbType.Variant,
        _ => VbType.String,
    };

    private VbType InferBinary(BinaryExpr b, Ctx ctx)
    {
        if (b.Op == "TypeOfIs") return VbType.Boolean;
        var lt = Infer(b.Left, ctx);
        var rt = Infer(b.Right, ctx);
        var variantish = lt.Kind is VbTypeKind.Variant or VbTypeKind.Object
                         || rt.Kind is VbTypeKind.Variant or VbTypeKind.Object;
        return b.Op switch
        {
            "&" => VbType.Variant, // Concat may yield Null
            "Like" => VbType.Variant,
            "=" or "<>" or "<" or ">" or "<=" or ">=" =>
                variantish ? VbType.Variant : VbType.Boolean,
            "Is" or "TypeOfIs" => VbType.Boolean,
            "And" or "Or" or "Xor" or "Eqv" or "Imp" =>
                variantish ? VbType.Variant
                : lt.Kind == VbTypeKind.Boolean && rt.Kind == VbTypeKind.Boolean ? VbType.Boolean : VbType.Long,
            "+" when lt.Kind == VbTypeKind.String && rt.Kind == VbTypeKind.String
                => VbType.String,
            "+" or "-" or "*" when variantish
                || lt.Kind is VbTypeKind.String or VbTypeKind.Boolean or VbTypeKind.Date
                || rt.Kind is VbTypeKind.String or VbTypeKind.Boolean or VbTypeKind.Date
                => VbType.Variant,
            "/" or "^" or "\\" or "Mod" => variantish ? VbType.Variant : VbType.Double,
            "+" when lt.Kind == VbTypeKind.String && rt.Kind == VbTypeKind.String => VbType.String,
            "+" when lt.Kind == VbTypeKind.Date || rt.Kind == VbTypeKind.Date => VbType.Date,
            _ => lt.Kind == VbTypeKind.Double || rt.Kind == VbTypeKind.Double ||
                 lt.Kind == VbTypeKind.Variant || rt.Kind == VbTypeKind.Variant
                    ? VbType.Double
                    : lt.Kind == VbTypeKind.Single || rt.Kind == VbTypeKind.Single ? VbType.Single
                    : lt.Kind == VbTypeKind.Long || rt.Kind == VbTypeKind.Long ? VbType.Long : VbType.Integer,
        };
    }

    private string ConvertCode(string code, VbType from, VbType to,
        bool allowNull = false)
    {
        if (to.Kind == VbTypeKind.Variant || to.Kind == VbTypeKind.Object) return code;
        if (from.Kind == to.Kind && from.Name == to.Name
            && from.IsArray == to.IsArray) return code;
        // Array variable symbols carry dims separately, so the target
        // type of `parts = Split(...)` is String without IsArray while
        // the value is String[]. Same element kind: identity.
        if (from.IsArray && from.Kind == to.Kind && from.Name == to.Name)
            return code;
        // .NET array return (ToArray/Array.Empty) or Variant array
        // assigned to a typed VB array variable.
        if (to.IsArray || from.IsArray)
            return $"VB7.VB.FromNetArray<{CsType(to with { IsArray = false })}>({code})";
        // Typed target from Variant/Object: Null is error 94 in VB6
        // (Dim x As Long: x = Null), not a silent 0/""/False.
        // allowNull is only for Set x = Nothing / passing Nothing to an
        // object-typed parameter, which is legal VB6.
        if (!allowNull && from.Kind is VbTypeKind.Variant or VbTypeKind.Object)
            code = $"VB7.VB.NonNull({code})";
        return to.Kind switch
        {
            VbTypeKind.Integer => $"VB7.VB.CInt({code})",
            VbTypeKind.Long => $"VB7.VB.CLng({code})",
            VbTypeKind.Double => $"VB7.VB.CDbl({code})",
            VbTypeKind.Single => $"VB7.VB.CSng({code})",
            VbTypeKind.Byte => $"VB7.VB.CByte({code})",
            VbTypeKind.Boolean => $"VB7.VB.CBool({code})",
            VbTypeKind.String => $"VB7.VB.CStr({code})",
            VbTypeKind.Date => $"VB7.VB.CDate({code})",
            VbTypeKind.EnumType => $"({to.Name})VB7.VB.CLng({code})",
            VbTypeKind.Currency => $"(decimal)VB7.VB.CDbl({code})",
            VbTypeKind.UserType => $"({CsType(to)})({code})",
            _ => code,
        };
    }

    // ---- expressions -------------------------------------------------------
    private string GenExpr(Expr e, Ctx ctx) => e switch
    {
        LiteralExpr lit => LiteralCode(lit),
        NameExpr n => GenName(n, ctx),
        MemberExpr m => GenMember(m, ctx),
        CallExpr c => GenCall(c, ctx),
        NewExpr n => IsAdoType(n.TypeName)
            ? $"new {AdoCsName(n.TypeName)}()"
            : OcxWrapperTypeFor(n.TypeName) is { } ocxNew
            ? $"new {ocxNew}()"
            : IsClassType(n.TypeName) || IsFormType(n.TypeName)
            ? $"new {n.TypeName}()"
            : throw new CompileException($"New {n.TypeName}: no such class module"),
        UnaryExpr u => GenUnary(u, ctx),
        BinaryExpr b => GenBinary(b, ctx),
        _ => throw new CompileException($"Unsupported expression {e.GetType().Name}"),
    };

    private static string LiteralCode(LiteralExpr lit) => lit.Value switch
    {
        null => string.Equals(lit.Raw, "Empty", StringComparison.OrdinalIgnoreCase)
            ? "VB7.VB.Empty" : "null",
        bool b => b ? "true" : "false",
        string s => "\"" + s.Replace("\\", "\\\\").Replace("\"", "\\\"")
                              .Replace("\r", "\\r").Replace("\n", "\\n").Replace("\t", "\\t") + "\"",
        DateTime dt => $"new System.DateTime({dt.Year}, {dt.Month}, {dt.Day}, {dt.Hour}, {dt.Minute}, {dt.Second})",
        double d => d.ToString("R", CultureInfo.InvariantCulture),
        long l => l.ToString(CultureInfo.InvariantCulture),
        int i => i.ToString(CultureInfo.InvariantCulture),
        _ => Convert.ToString(lit.Value, CultureInfo.InvariantCulture) ?? "null",
    };

    private string GenName(NameExpr n, Ctx ctx)
    {
        if (string.Equals(n.Name, "Me", StringComparison.OrdinalIgnoreCase))
        {
            if (ctx.Module.Kind == ModuleKind.Standard)
                throw new CompileException("Me is not valid in a standard module");
            return "this";
        }
        if (ctx.Scope.TryGetValue(n.Name, out var local))
            return local.Name;
        var sym = Lookup(n.Name, ctx);
        if (sym is not null)
            return Qualify(sym, ctx);
        var prop = FindProperty(n.Name, ctx);
        if (prop is not null)
            return prop.Value.Module == ctx.Module
                ? n.Name
                : $"{prop.Value.Module.Name}.{n.Name}";
        // Bare zero-argument function call: Debug.Print Answer
        // (inside the function itself the name is the return variable,
        // already handled by the scope lookup above).
        if (FindProc(n.Name, ctx) is { } found
            && found.Proc.Kind == ProcKind.Function
            && found.Proc.Params.All(p => p.Optional || p.ParamArray))
            return GenUserCall(found.Module, found.Proc,
                new CallExpr(n, new List<CallArg>()), ctx, targetCode: null);
        if (string.Equals(n.Name, "Empty", StringComparison.OrdinalIgnoreCase))
            return "VB7.VB.Empty";
        if (VbConstants.TryGetValue(n.Name, out var constant)) return constant;
        if (OcxConstantCode(n.Name) is { } ocxConstant)
            return ocxConstant;
        if (_forms.TryGetValue(n.Name, out var form))
            return $"{form.Name}.Default";
        if (BuiltIns.Contains(n.Name))
        {
            var canon = CanonicalBuiltIn(n.Name);
            return canon is "FreeFile" or "EOF"
                ? $"VB7.VBFile.{canon}()"
                : $"VB7.VB.{canon}()"; // Now/Date/Time/Rnd
        }
        throw new CompileException($"Undeclared name '{n.Name}' (Option Explicit)");
    }

    private string GenMember(MemberExpr m, Ctx ctx)
    {
        if (m.Target is NameExpr ocxQual &&
            Lookup(ocxQual.Name, ctx) is null &&
            OcxQualifiedCode(ocxQual.Name, m.Name) is { } qualified)
            return qualified;
        if (m.Target is NameExpr enumName &&
            _modules.Any(mod => mod.Enums.Any(e =>
                string.Equals(e.Name, enumName.Name, StringComparison.OrdinalIgnoreCase))))
            return $"{enumName.Name}.{m.Name}";
        if (m.Target is NameExpr errName &&
            string.Equals(errName.Name, "Err", StringComparison.OrdinalIgnoreCase))
            return $"VB7.VB.Err.{m.Name}";
        if (m.Target is null)
        {
            if (ctx.WithStack.Count == 0)
                throw new CompileException(
                    $"'.{m.Name}' used outside a With block (VB6 error 91 at run time)");
            var (temp, _) = ctx.WithStack[^1];
            _ = InferMember(m, ctx);
            return $"{temp}.{m.Name}";
        }
        if (m.Target is NameExpr modName && _standard.TryGetValue(modName.Name, out var std))
            return $"{std.Name}.{m.Name}";
        if (m.Target is NameExpr formName && _forms.TryGetValue(formName.Name, out var form))
            return $"{form.Name}.Default.{m.Name}";
        // Control-array Count/LBound/UBound (array field in C#).
        if (m.Target is NameExpr arrayName &&
            Lookup(arrayName.Name, ctx) is { Dims: > 0 } arraySym &&
            IsControlRef(arraySym.RefType))
        {
            return m.Name.ToLowerInvariant() switch
            {
                "count" => $"{arraySym.Name}.Length",
                "lbound" => "0",
                "ubound" => $"({arraySym.Name}.Length - 1)",
                _ => throw new CompileException(
                    $"Control array '{arrayName.Name}' has no member '{m.Name}'"),
            };
        }
        _ = InferMember(m, ctx); // validates
        // Interface property through a class-typed variable needs the
        // interface cast (explicit interface implementation in C#).
        var targetType = Infer(m.Target, ctx);
        if (targetType.Kind == VbTypeKind.UserType && targetType.Name is not null
            && IsClassType(targetType.Name))
        {
            var classModule = _classes[targetType.Name];
            var own = LookupModuleMember(classModule, m.Name, includePrivate: true)
                is not null
                || PropertyGroups(classModule).Any(g =>
                    string.Equals(g[0].Name, m.Name, StringComparison.OrdinalIgnoreCase));
            if (!own)
                foreach (var impl in classModule.Implements ?? new List<string>())
                    if (_classes.TryGetValue(impl, out var iface)
                        && PropertyGroups(iface).Any(g =>
                            string.Equals(g[0].Name, m.Name,
                                StringComparison.OrdinalIgnoreCase)))
                        return $"((I{impl}){GenExpr(m.Target, ctx)}).{m.Name}";
        }
        // Parameterless .NET method without parentheses (VB6 allows
        // Set rs = cmd.Execute): emit the call, not a property get.
        if (DotNetTypeOfExpr(m.Target, ctx) is { } dotNetType &&
            dotNetType.GetProperties().All(p =>
                !string.Equals(p.Name, m.Name, StringComparison.OrdinalIgnoreCase)) &&
            dotNetType.GetMethods().FirstOrDefault(mi =>
                string.Equals(mi.Name, m.Name, StringComparison.OrdinalIgnoreCase) &&
                mi.GetParameters().All(par => par.IsOptional)) is { } method)
            return $"{DotNetCastCode(m.Target, ctx)}.{method.Name}()";
        return $"{DotNetCastCode(m.Target, ctx)}.{m.Name}";
    }

    private static string CanonicalBuiltIn(string name) =>
        BuiltIns.First(b => string.Equals(b, name, StringComparison.OrdinalIgnoreCase));

    private string GenCall(CallExpr c, Ctx ctx)
    {
        if (c.Target is NameExpr n)
        {
            var sym = Lookup(n.Name, ctx);
            if (sym is { Dims: > 0 })
                return GenArrayIndex(c, ctx);
            var found = FindProc(n.Name, ctx);
            if (found is not null
                && found.Value.Proc.Kind is ProcKind.Sub or ProcKind.Function)
                return GenUserCall(found.Value.Module, found.Value.Proc, c, ctx,
                    targetCode: null);
            // Bare form method inside the form: Show / Hide / Cls / ...
            if (ctx.Module.Kind == ModuleKind.Form && FormMethods.Contains(n.Name))
            {
                var canonical = FormMethods.First(m =>
                    string.Equals(m, n.Name, StringComparison.OrdinalIgnoreCase));
                return $"{canonical}({GenPlainArgs(c, ctx)})";
            }
            var prop = FindProperty(n.Name, ctx);
            var get = prop?.Group.FirstOrDefault(p => p.Kind == ProcKind.PropertyGet);
            if (get is not null)
            {
                var qualifier = prop!.Value.Module == ctx.Module
                    ? null : prop.Value.Module.Name;
                return GenUserCall(prop.Value.Module, get, c, ctx,
                    qualifier, nameOverride: "get_" + get.Name);
            }
            if (BuiltIns.Contains(n.Name))
                return GenBuiltInCall(n.Name, c, ctx);
            throw new CompileException($"Unknown procedure or function '{n.Name}'");
        }
        if (c.Target is MemberExpr m)
            return GenMemberCall(m, c, ctx);
        throw new CompileException("Unsupported call target");
    }

    private string GenPlainArgs(CallExpr c, Ctx ctx) =>
        string.Join(", ", c.Args.Select(a => a.Value is null ? "null" : GenExpr(a.Value, ctx)));

    private string GenBuiltInCall(string name, CallExpr c, Ctx ctx)
    {
        var canon = CanonicalBuiltIn(name);
        switch (canon)
        {
            case "Array":
                return $"VB7.VB.ArrayOf({GenPlainArgs(c, ctx)})";
            case "EOF":
                return $"VB7.VBFile.Eof({GenPlainArgs(c, ctx)})";
            case "FreeFile":
                return "VB7.VBFile.FreeFile()";
            case "Tab":
                return $"VB7.VBFile.Tab({GenPlainArgs(c, ctx)})";
            case "Spc":
                return $"VB7.VBFile.Spc({GenPlainArgs(c, ctx)})";
            case "MsgBox" when WinForms:
                return $"VB7.WinForms.VbDialogs.MsgBox({GenPlainArgs(c, ctx)})";
            case "InputBox" when WinForms:
                return $"VB7.WinForms.VbDialogs.InputBox({GenPlainArgs(c, ctx)})";
            case "LoadPicture" when WinForms:
                return $"VB7.WinForms.VbForms.LoadPicture({GenPlainArgs(c, ctx)})";
            case "Len" or "VarType" or "TypeName" when c.Args.Count == 1 && c.Args[0].Value is not null:
            {
                var arg = c.Args[0].Value!;
                var argType = Infer(arg, ctx);
                var cast = argType.IsArray ? "" : argType.Kind switch
                {
                    VbTypeKind.Integer => "(short)",
                    VbTypeKind.Long or VbTypeKind.EnumType => "(int)",
                    VbTypeKind.Single => "(float)",
                    VbTypeKind.Double => "(double)",
                    VbTypeKind.Boolean => "(bool)",
                    VbTypeKind.Byte => "(byte)",
                    VbTypeKind.Date => "(System.DateTime)",
                    VbTypeKind.Currency => "(decimal)",
                    _ => "",
                };
                return $"VB7.VB.{canon}({cast}({GenExpr(arg, ctx)}))";
            }
            // Explicit VB6 conversion of Null is error 94 (CInt(Null),
            // CStr(Null), ...); internal lenient conversions stay as-is.
            case "CInt" or "CLng" or "CDbl" or "CSng" or "CByte"
                or "CBool" or "CStr" or "CDate" when c.Args.Count == 1:
                return $"VB7.VB.{canon}(VB7.VB.NonNull({GenPlainArgs(c, ctx)}))";
            case "InStr" when ctx.Module.OptionCompareText:
                return $"VB7.VB.InStrCmp(true, {GenPlainArgs(c, ctx)})";
            case "UBound":
            case "LBound":
            {
                // UBound(arr) / UBound(arr, dim): pass the array itself.
                var args = c.Args.Select(a => GenExpr(a.Value!, ctx));
                return $"VB7.VB.{canon}({string.Join(", ", args)})";
            }
            default:
                return $"VB7.VB.{canon}({GenPlainArgs(c, ctx)})";
        }
    }

    private string GenUserCall(ModuleAst owner, ProcDecl proc, CallExpr c, Ctx ctx,
        string? targetCode, string? nameOverride = null)
    {
        if (proc.Kind == ProcKind.Sub)
        {
            if (!ctx.SubCallAllowed)
                throw new CompileException(
                    $"Sub '{proc.Name}' cannot be used as a value");
            ctx.SubCallAllowed = false; // nested Sub calls in args still error
        }
        var codes = new List<string>();
        var argIndex = 0;
        foreach (var param in proc.Params)
        {
            if (param.ParamArray)
            {
                while (argIndex < c.Args.Count)
                {
                    var a = c.Args[argIndex++];
                    codes.Add(a.Value is null ? "null" : GenExpr(a.Value, ctx));
                }
                break;
            }
            if (argIndex >= c.Args.Count || c.Args[argIndex].Value is null)
            {
                if (!param.Optional)
                    throw new CompileException($"Missing argument '{param.Name}' for '{proc.Name}'");
                argIndex++;
                continue;
            }
            var arg = c.Args[argIndex++];
            var isLValue = arg.Value is NameExpr ||
                           (arg.Value is CallExpr ac && ac.Target is NameExpr an &&
                            Lookup(an.Name, ctx) is { Dims: > 0 });
            if (ParamNeedsRef(proc, owner, param) && !arg.ForceByVal && isLValue)
            {
                var argType = Infer(arg.Value!, ctx);
                var argSym = arg.Value is NameExpr argName
                    ? Lookup(argName.Name, ctx) : null;
                var isArrayArg = argSym is { Dims: > 0 };
                if (!isArrayArg &&
                    (argType.Kind != param.Type.Kind || argType.Name != param.Type.Name))
                    throw new CompileException(
                        $"ByRef argument for '{param.Name}' must be a {param.Type.Kind} variable");
                codes.Add($"ref {GenTarget(arg.Value!, ctx)}");
            }
            else
            {
                var dims = param.IsArray ? 1 : 0;
                codes.Add(dims > 0
                    ? GenExpr(arg.Value!, ctx)
                    : ConvertCode(GenExpr(arg.Value!, ctx), Infer(arg.Value!, ctx), param.Type,
                        allowNull: IsNothingLiteral(arg.Value!)
                            && param.Type.Kind == VbTypeKind.UserType));
            }
        }
        if (argIndex < c.Args.Count)
            throw new CompileException($"Too many arguments for '{proc.Name}'");
        var qualifier = targetCode is not null
            ? targetCode + "."
            : owner != ctx.Module && owner.Kind == ModuleKind.Standard
                ? owner.Name + "."
                : "";
        return $"{qualifier}{nameOverride ?? proc.Name}({string.Join(", ", codes)})";
    }

    private string GenMemberCall(MemberExpr m, CallExpr c, Ctx ctx)
    {
        // DotNet.* bridge lowering.
        if (m.Target is NameExpr dn &&
            string.Equals(dn.Name, "DotNet", StringComparison.OrdinalIgnoreCase))
            return GenDotNetCall(m.Name, c, ctx);
        // Err.Clear / Err.Raise
        if (m.Target is NameExpr errName &&
            string.Equals(errName.Name, "Err", StringComparison.OrdinalIgnoreCase))
            return $"VB7.VB.Err.{m.Name}({GenPlainArgs(c, ctx)})";
        // Module-qualified procedure (a variable of the same name wins).
        if (m.Target is NameExpr modName && Lookup(modName.Name, ctx) is null &&
            _standard.TryGetValue(modName.Name, out var std))
        {
            var proc = std.Procs.FirstOrDefault(p =>
                string.Equals(p.Name, m.Name, StringComparison.OrdinalIgnoreCase))
                ?? throw new CompileException($"Module {std.Name} has no procedure '{m.Name}'");
            return GenUserCall(std, proc, c, ctx, targetCode: std.Name);
        }
        if (m.Target is NameExpr formName && _forms.TryGetValue(formName.Name, out var form))
            return GenInstanceCall($"{form.Name}.Default", form, m.Name, c, ctx);

        var targetSym = m.Target is null
            ? (ctx.WithStack.Count > 0 ? ctx.WithStack[^1].Sym : null)
            : SymbolOfExpr(m.Target, ctx);
        if (targetSym?.RefType == "debug" &&
            string.Equals(m.Name, "Print", StringComparison.OrdinalIgnoreCase))
            return $"VB7.VB.DebugPrint({GenPlainArgs(c, ctx)})";
        var targetCode = m.Target is null
            ? (ctx.WithStack.Count > 0
                ? ctx.WithStack[^1].Temp
                : throw new CompileException(
                    $"'.{m.Name}' used outside a With block (VB6 error 91 at run time)"))
            : DotNetCastCode(m.Target, ctx);

        if (IsControlRef(targetSym?.RefType))
        {
            if (ControlIndexedProperties.Contains(m.Name))
            {
                var canonical = ControlIndexedProperties.First(p =>
                    string.Equals(p, m.Name, StringComparison.OrdinalIgnoreCase));
                return $"{targetCode}.get_{canonical}({GenPlainArgs(c, ctx)})";
            }
            if (IsOcxIndexedProperty(
                    ControlTypeOf(targetSym?.RefType), m.Name))
                return $"{targetCode}.get_{m.Name}({GenPlainArgs(c, ctx)})";
            return $"{targetCode}.{m.Name}({GenPlainArgs(c, ctx)})";
        }
        var targetType = m.Target is null
            ? targetSym?.Type ?? VbType.Variant
            : Infer(m.Target, ctx);
        if (targetType.Kind == VbTypeKind.UserType && targetType.Name is not null &&
            (IsClassType(targetType.Name) || IsFormType(targetType.Name)))
        {
            var classModule = IsClassType(targetType.Name)
                ? _classes[targetType.Name] : _forms[targetType.Name];
            return GenInstanceCall(targetCode, classModule, m.Name, c, ctx);
        }
        if (targetSym?.RefType is { } refType && refType.StartsWith("dotnet:"))
        {
            var dotNetType = ResolveDotNetType(refType["dotnet:".Length..]);
            return GenDirectDotNetCall(dotNetType, targetCode, m.Name, c.Args, ctx,
                isStatic: false, genericTypeArgs: null);
        }
        if (targetType.Kind == VbTypeKind.UserType && IsAdoType(targetType.Name))
        {
            var dotNetType = ResolveDotNetType(AdoCsName(targetType.Name!));
            return GenDirectDotNetCall(dotNetType, targetCode, m.Name, c.Args, ctx,
                isStatic: false, genericTypeArgs: null);
        }
        if (targetType.Kind == VbTypeKind.UserType &&
            OcxWrapperTypeFor(targetType.Name) is not null)
        {
            // OCX coclass variable: direct typed wrapper call
            // (indexed property -> get_ when the model says so).
            if (OcxModelForType(targetType.Name!) is { } ocxModel &&
                ocxModel.CoClass.FindProperty(m.Name) is
                    { IsIndexed: true })
                return $"{targetCode}.get_{m.Name}({GenPlainArgs(c, ctx)})";
            return $"{targetCode}.{m.Name}({GenPlainArgs(c, ctx)})";
        }
        if (m.Target is MemberExpr inner &&
            IsControlRef(SymbolOfExpr(inner.Target!, ctx)?.RefType))
        {
            // Control sub-object call: TreeView1.Nodes.Add "root",
            // ListView1.Items.Add "x" — direct WinForms call.
            return $"{targetCode}.{m.Name}({GenPlainArgs(c, ctx)})";
        }
        if (targetType.Kind is VbTypeKind.Object or VbTypeKind.Variant)
        {
            // Unknown object: reflection fallback, interpreter semantics.
            return $"VB7.VBNet.Invoke({targetCode}, \"{m.Name}\"{ArgsSuffix(c, ctx)})";
        }
        throw new CompileException($"Member call '.{m.Name}' is not supported here");
    }

    private string ArgsSuffix(CallExpr c, Ctx ctx) =>
        c.Args.Count == 0 ? "" : ", " + GenPlainArgs(c, ctx);

    /// <summary>Private class members are not accessible from other
    /// modules: VB6 error 438 at compile time, not a C# error.</summary>
    private void CheckMemberAccess(ModuleAst classModule, bool isPublic,
        string member, Ctx ctx)
    {
        if (!isPublic && ctx.Module != classModule
            && classModule.Kind == ModuleKind.Class)
            throw new CompileException(
                $"Class {classModule.Name} has no public member '{member}' (VB6 error 438)");
    }

    /// <summary>Interface member reachable through a class-typed
    /// variable (interpreter leniency; VB6 wants the interface-typed
    /// variable): Dog.Speak() where Dog Implements IAnimal.</summary>
    private (ModuleAst Iface, ProcDecl Proc)? FindImplementedProc(
        ModuleAst classModule, string member)
    {
        foreach (var impl in classModule.Implements ?? new List<string>())
        {
            if (!_classes.TryGetValue(impl, out var iface)) continue;
            var proc = iface.Procs.FirstOrDefault(p => p.IsPublic
                && p.Kind is ProcKind.Sub or ProcKind.Function
                && string.Equals(p.Name, member, StringComparison.OrdinalIgnoreCase));
            if (proc is not null) return (iface, proc);
        }
        return null;
    }

    private string GenInstanceCall(string targetCode, ModuleAst classModule,
        string member, CallExpr c, Ctx ctx)
    {
        var proc = classModule.Procs.FirstOrDefault(p =>
            p.Kind is ProcKind.Sub or ProcKind.Function
            && string.Equals(p.Name, member, StringComparison.OrdinalIgnoreCase));
        if (proc is not null)
        {
            CheckMemberAccess(classModule, proc.IsPublic, member, ctx);
            return GenUserCall(classModule, proc, c, ctx, targetCode);
        }
        var group = PropertyGroups(classModule).FirstOrDefault(g =>
            string.Equals(g[0].Name, member, StringComparison.OrdinalIgnoreCase));
        if (group is not null)
        {
            CheckMemberAccess(classModule, group.Any(p => p.IsPublic), member, ctx);
            return $"{targetCode}.get_{member}({GenPlainArgs(c, ctx)})";
        }
        if (FindImplementedProc(classModule, member) is { } impl)
            return GenUserCall(impl.Iface, impl.Proc, c, ctx,
                $"((I{impl.Iface.Name}){targetCode})");
        var sym = LookupModuleMember(classModule, member, includePrivate: true);
        if (sym is { Dims: > 0 })
        {
            var idx = c.Args.Select(a =>
                ConvertCode(GenExpr(a.Value!, ctx), Infer(a.Value!, ctx), VbType.Long));
            return $"{targetCode}.{member}[{string.Join(", ", idx)}]";
        }
        if (classModule.Kind == ModuleKind.Form && FormMethods.Contains(member))
        {
            var canonical = FormMethods.First(m =>
                string.Equals(m, member, StringComparison.OrdinalIgnoreCase));
            return $"{targetCode}.{canonical}({GenPlainArgs(c, ctx)})";
        }
        throw new CompileException(
            $"Class {classModule.Name} has no member '{member}' (VB6 error 438)");
    }

    private string GenUnary(UnaryExpr u, Ctx ctx)
    {
        var code = GenExpr(u.Operand, ctx);
        var kind = Infer(u.Operand, ctx).Kind;
        return u.Op switch
        {
            "-" => kind is VbTypeKind.Variant or VbTypeKind.Object
                       or VbTypeKind.String or VbTypeKind.Boolean
                ? $"VB7.VB.Neg({code})"
                // C# promotes short/byte arithmetic to int; VB6
                // Integer result must narrow back (overflow = error 6).
                : kind is VbTypeKind.Integer or VbTypeKind.Byte
                    ? $"VB7.VB.CInt(checked(-({code})))"
                    : $"checked(-({code}))",
            "Not" => kind switch
            {
                VbTypeKind.Boolean => $"!({code})",
                VbTypeKind.Variant or VbTypeKind.Object => $"VB7.VB.NotOp({code})",
                _ => $"~(VB7.VB.CLng({code}))",
            },
            _ => throw new CompileException($"Unsupported unary {u.Op}"),
        };
    }

    private static bool IsNothingLiteral(Expr e) =>
        e is LiteralExpr { Value: null } lit
        && string.Equals(lit.Raw, "Nothing", StringComparison.OrdinalIgnoreCase);


    /// <summary>Typed numeric + - *: C# promotes short/byte to int,
    /// so an Integer-typed VB6 result narrows back through CInt
    /// (overflow surfaces as VB6 error 6 via MapError).</summary>
    private string NumericCode(string op, string l, string r, BinaryExpr b, Ctx ctx)
    {
        var code = $"checked({l} {op} {r})";
        return InferBinary(b, ctx).Kind is VbTypeKind.Integer or VbTypeKind.Byte
            ? $"VB7.VB.CInt({code})"
            : code;
    }

    private string GenBinary(BinaryExpr b, Ctx ctx)
    {
        if (b.Op == "TypeOfIs")
        {
            var typeName = (b.Right as NameExpr)?.Name
                ?? throw new CompileException("TypeOf ... Is needs a type name");
            var csName = IsClassType(typeName) && _implemented.Contains(typeName)
                ? "I" + typeName
                : typeName;
            return $"({GenExpr(b.Left, ctx)} is {csName})";
        }
        var lt = Infer(b.Left, ctx);
        var rt = Infer(b.Right, ctx);
        var l = GenExpr(b.Left, ctx);
        var r = GenExpr(b.Right, ctx);
        var variantish = lt.Kind is VbTypeKind.Variant or VbTypeKind.Object
                         || rt.Kind is VbTypeKind.Variant or VbTypeKind.Object;
        switch (b.Op)
        {
            case "&":
                return $"VB7.VB.Concat({l}, {r})";
            case "=" or "<>" or "<" or ">" or "<=" or ">=":
                if (IsNothingLiteral(b.Right) || IsNothingLiteral(b.Left))
                {
                    var other = IsNothingLiteral(b.Right) ? l : r;
                    return b.Op == "=" ? $"({other} is null)" : $"({other} is not null)";
                }
                if (variantish)
                    return ctx.Module.OptionCompareText
                        ? $"VB7.VB.CompareOp(\"{b.Op}\", {l}, {r}, true)"
                        : $"VB7.VB.CompareOp(\"{b.Op}\", {l}, {r})";
                return CompareCode(b.Op, b.Left, b.Right, ctx);
            case "And" or "Or" or "Xor" or "Eqv" or "Imp":
                if (variantish)
                    return $"VB7.VB.Logic(\"{b.Op}\", {l}, {r})";
                if (lt.Kind == VbTypeKind.Boolean && rt.Kind == VbTypeKind.Boolean)
                {
                    return b.Op switch
                    {
                        "And" => $"({l} & {r})",
                        "Or" => $"({l} | {r})",
                        "Xor" => $"({l} ^ {r})",
                        "Eqv" => $"!({l} ^ {r})",
                        _ => $"(!{l} | {r})",
                    };
                }
                return b.Op switch
                {
                    "And" => $"(VB7.VB.CLng({l}) & VB7.VB.CLng({r}))",
                    "Or" => $"(VB7.VB.CLng({l}) | VB7.VB.CLng({r}))",
                    "Xor" => $"(VB7.VB.CLng({l}) ^ VB7.VB.CLng({r}))",
                    "Eqv" => $"~(VB7.VB.CLng({l}) ^ VB7.VB.CLng({r}))",
                    _ => $"(~VB7.VB.CLng({l}) | VB7.VB.CLng({r}))",
                };
            case "+":
                if (lt.Kind == VbTypeKind.String && rt.Kind == VbTypeKind.String)
                    return $"({l} + {r})";
                if (lt.Kind is VbTypeKind.Date or VbTypeKind.Variant or VbTypeKind.Object
                        or VbTypeKind.String or VbTypeKind.Boolean ||
                    rt.Kind is VbTypeKind.Date or VbTypeKind.Variant or VbTypeKind.Object
                        or VbTypeKind.String or VbTypeKind.Boolean)
                    return $"VB7.VB.Add({l}, {r})";
                return NumericCode("+", l, r, b, ctx);
            case "-":
                if (lt.Kind is VbTypeKind.Date or VbTypeKind.Variant or VbTypeKind.Object
                        or VbTypeKind.String or VbTypeKind.Boolean ||
                    rt.Kind is VbTypeKind.Date or VbTypeKind.Variant or VbTypeKind.Object
                        or VbTypeKind.String or VbTypeKind.Boolean)
                    return $"VB7.VB.Sub({l}, {r})";
                return NumericCode("-", l, r, b, ctx);
            case "*":
                if (lt.Kind is VbTypeKind.Variant or VbTypeKind.Object
                        or VbTypeKind.String or VbTypeKind.Boolean ||
                    rt.Kind is VbTypeKind.Variant or VbTypeKind.Object
                        or VbTypeKind.String or VbTypeKind.Boolean)
                    return $"VB7.VB.Mul({l}, {r})";
                return NumericCode("*", l, r, b, ctx);
            // Null-propagating arithmetic returns object?; when neither
            // operand can be Null (typed), unwrap to double for C# typing.
            case "/": return variantish ? $"VB7.VB.Div({l}, {r})"
                : $"VB7.VB.CDbl(VB7.VB.Div({l}, {r}))";
            case "\\": return variantish ? $"VB7.VB.IDiv({l}, {r})"
                : $"VB7.VB.CDbl(VB7.VB.IDiv({l}, {r}))";
            case "Mod": return variantish ? $"VB7.VB.Mod({l}, {r})"
                : $"VB7.VB.CDbl(VB7.VB.Mod({l}, {r}))";
            case "^": return variantish ? $"VB7.VB.Pow({l}, {r})"
                : $"VB7.VB.CDbl(VB7.VB.Pow({l}, {r}))";
            case "Like":
                return ctx.Module.OptionCompareText
                    ? $"VB7.VB.Like({l}, {r}, true)"
                    : $"VB7.VB.Like({l}, {r})";
            case "Is":
                if (IsNothingLiteral(b.Right))
                    return $"({l} is null)";
                return $"object.ReferenceEquals({l}, {r})";
            case "TypeOfIs":
            {
                var typeName = (b.Right as NameExpr)?.Name
                    ?? throw new CompileException("TypeOf ... Is needs a type name");
                return $"({l} is {typeName})";
            }
            default:
                throw new CompileException($"Unsupported operator {b.Op}");
        }
    }

    // ---- DotNet direct-call lowering -------------------------------------
    private static bool IsDotNetCall(CallExpr c, string member) =>
        c.Target is MemberExpr m &&
        m.Target is NameExpr dn &&
        string.Equals(dn.Name, "DotNet", StringComparison.OrdinalIgnoreCase) &&
        string.Equals(m.Name, member, StringComparison.OrdinalIgnoreCase);

    private static string? LiteralString(Expr? e) =>
        e is LiteralExpr { Value: string s } ? s : null;

    private string GenDotNetCall(string member, CallExpr c, Ctx ctx)
    {
        switch (member.ToLowerInvariant())
        {
            case "call":
            {
                var typeName = LiteralString(c.Args.ElementAtOrDefault(0)?.Value);
                var methodName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
                if (typeName is null || methodName is null)
                    return $"VB7.VBNet.Call({GenPlainArgs(c, ctx)})";
                var type = ResolveDotNetType(typeName);
                return GenDirectDotNetCall(type, null, methodName,
                    c.Args.Skip(2).ToList(), ctx, isStatic: true, genericTypeArgs: null);
            }
            case "new":
            {
                var typeName = LiteralString(c.Args.ElementAtOrDefault(0)?.Value);
                if (typeName is null)
                    return $"VB7.VBNet.New({GenPlainArgs(c, ctx)})";
                var type = ResolveDotNetType(typeName);
                var ctor = SelectDotNetConstructor(type, c.Args.Skip(1).ToList(), ctx);
                var argCodes = ConvertDotNetArgs(ctor.GetParameters(),
                    c.Args.Skip(1).ToList(), ctx, out _);
                return $"new {CsTypeName(type)}({string.Join(", ", argCodes)})";
            }
            case "invoke":
            {
                var methodName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
                if (methodName is null || c.Args.Count == 0)
                    return $"VB7.VBNet.Invoke({GenPlainArgs(c, ctx)})";
                var target = c.Args[0].Value!;
                var targetSym = SymbolOfExpr(target, ctx);
                if (targetSym?.RefType is { } refType && refType.StartsWith("dotnet:"))
                {
                    var type = ResolveDotNetType(refType["dotnet:".Length..]);
                    return GenDirectDotNetCall(type, DotNetCastCode(target, ctx), methodName,
                        c.Args.Skip(2).ToList(), ctx, isStatic: false, genericTypeArgs: null);
                }
                return $"VB7.VBNet.Invoke({GenPlainArgs(c, ctx)})";
            }
            case "callgeneric":
            {
                var typeName = LiteralString(c.Args.ElementAtOrDefault(0)?.Value);
                var methodName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
                var typeArgsText = LiteralString(c.Args.ElementAtOrDefault(2)?.Value);
                if (typeName is null || methodName is null || typeArgsText is null)
                    return $"VB7.VBNet.CallGeneric({GenPlainArgs(c, ctx)})";
                var type = ResolveDotNetType(typeName);
                var typeArgs = VBNet.SplitTypeArgs(typeArgsText)
                    .Select(ResolveDotNetType).ToList();
                return GenDirectDotNetCall(type, null, methodName,
                    c.Args.Skip(3).ToList(), ctx, isStatic: true, genericTypeArgs: typeArgs);
            }
            case "jsonserialize":
                return $"VB7.VBNet.JsonSerialize({GenPlainArgs(c, ctx)})";
            case "jsondeserialize":
            {
                var typeName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
                var jsonCode = GenExpr(c.Args[0].Value!, ctx);
                if (typeName is null)
                    throw new CompileException(
                        "DotNet.JsonDeserialize needs a string-literal type name");
                var (elemType, isArray) = JsonTargetShape(typeName);
                return isArray
                    ? $"VB7.VBNet.JsonDeserializeArray<{CsTypeName(elemType)}>({jsonCode})"
                    : $"VB7.VBNet.JsonDeserialize<{CsTypeName(elemType)}>({jsonCode})";
            }
            case "httpget":
                return $"VB7.VBNet.HttpGet({GenPlainArgs(c, ctx)})";
            case "httppost":
                return $"VB7.VBNet.HttpPost({GenPlainArgs(c, ctx)})";
            default:
                throw new CompileException($"DotNet.{member} is not supported");
        }
    }

    private (Type Elem, bool IsArray) JsonTargetShape(string typeName)
    {
        var type = ResolveDotNetType(typeName);
        if (type.IsArray) return (type.GetElementType()!, true);
        if (type.IsGenericType &&
            type.GetGenericTypeDefinition() == typeof(List<>))
            return (type.GetGenericArguments()[0], true);
        return (type, false);
    }

    private VbType InferJsonDeserialize(CallExpr c)
    {
        var typeName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
        if (typeName is null) return VbType.Variant;
        var (elem, isArray) = JsonTargetShape(typeName);
        var elemVb = MapDotNetType(elem);
        return isArray ? elemVb with { IsArray = true } : elemVb;
    }

    private VbType InferDotNetCall(CallExpr c, Ctx ctx)
    {
        try
        {
            if (IsDotNetCall(c, "Call"))
            {
                var typeName = LiteralString(c.Args.ElementAtOrDefault(0)?.Value);
                var methodName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
                if (typeName is null || methodName is null) return VbType.Variant;
                var type = ResolveDotNetType(typeName);
                var method = SelectDotNetMethod(type, methodName,
                    c.Args.Skip(2).ToList(), ctx, isStatic: true, genericTypeArgs: null);
                if (method is not null) return MapDotNetType(method.ReturnType);
                var prop = type.GetProperty(methodName);
                return prop is not null ? MapDotNetType(prop.PropertyType) : VbType.Variant;
            }
            if (IsDotNetCall(c, "CallGeneric"))
            {
                var typeName = LiteralString(c.Args.ElementAtOrDefault(0)?.Value);
                var methodName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
                var typeArgsText = LiteralString(c.Args.ElementAtOrDefault(2)?.Value);
                if (typeName is null || methodName is null || typeArgsText is null)
                    return VbType.Variant;
                var type = ResolveDotNetType(typeName);
                var typeArgs = VBNet.SplitTypeArgs(typeArgsText)
                    .Select(ResolveDotNetType).ToList();
                var method = SelectDotNetMethod(type, methodName,
                    c.Args.Skip(3).ToList(), ctx, isStatic: true, genericTypeArgs: typeArgs);
                return method is not null ? MapDotNetType(method.ReturnType) : VbType.Variant;
            }
            if (IsDotNetCall(c, "Invoke"))
            {
                var methodName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
                if (methodName is null || c.Args.Count == 0) return VbType.Variant;
                var targetSym = SymbolOfExpr(c.Args[0].Value!, ctx);
                if (targetSym?.RefType is { } refType && refType.StartsWith("dotnet:"))
                {
                    var type = ResolveDotNetType(refType["dotnet:".Length..]);
                    var method = SelectDotNetMethod(type, methodName,
                        c.Args.Skip(2).ToList(), ctx, isStatic: false, genericTypeArgs: null);
                    if (method is not null) return MapDotNetType(method.ReturnType);
                }
                return VbType.Variant;
            }
        }
        catch (CompileException)
        {
            return VbType.Variant; // GenDotNetCall will report properly
        }
        return VbType.Variant;
    }

    private string GenDirectDotNetCall(Type type, string? targetCode, string member,
        List<CallArg> args, Ctx ctx, bool isStatic, List<Type>? genericTypeArgs)
    {
        // get_Item(i) / get_Prop() cannot be called explicitly in C#;
        // lower to indexer / property syntax.
        if (!isStatic && member.StartsWith("get_", StringComparison.OrdinalIgnoreCase))
        {
            var propName = member[4..];
            var idx = args.Select(a =>
                ConvertCode(GenExpr(a.Value!, ctx), Infer(a.Value!, ctx), VbType.Long));
            return propName.Equals("Item", StringComparison.OrdinalIgnoreCase)
                ? $"{targetCode}[{string.Join(", ", idx)}]"
                : $"{targetCode}.{propName}";
        }
        if (!isStatic && member.StartsWith("set_", StringComparison.OrdinalIgnoreCase) &&
            args.Count >= 1)
        {
            var propName = member[4..];
            var value = GenExpr(args[^1].Value!, ctx);
            if (propName.Equals("Item", StringComparison.OrdinalIgnoreCase))
            {
                var idx = args.Take(args.Count - 1).Select(a =>
                    ConvertCode(GenExpr(a.Value!, ctx), Infer(a.Value!, ctx), VbType.Long));
                return $"({targetCode}[{string.Join(", ", idx)}] = {value})";
            }
            return $"({targetCode}.{propName} = {value})";
        }
        var method = SelectDotNetMethod(type, member, args, ctx, isStatic, genericTypeArgs);
        if (method is null && !isStatic && args.Count > 0)
        {
            // Collection property called like VB6: rs.Fields("Name"),
            // cn.Errors(0), cmd.Parameters("x") -> .Fields.Item("Name").
            var collProp = type.GetProperties().FirstOrDefault(p =>
                string.Equals(p.Name, member, StringComparison.OrdinalIgnoreCase));
            if (collProp is not null &&
                collProp.PropertyType.GetMethods().Any(mi =>
                    string.Equals(mi.Name, "Item", StringComparison.OrdinalIgnoreCase)))
                return $"{targetCode}.{collProp.Name}.Item({GenPlainArgs(
                    new CallExpr(new NameExpr(member), args), ctx)})";
        }
        if (method is null)
        {
            // Static/instance property get: DotNet.Call("System.Environment", "TickCount")
            if (args.Count == 0)
            {
                var prop = type.GetProperty(member,
                    BindingFlags.Public |
                    (isStatic ? BindingFlags.Static : BindingFlags.Instance));
                if (prop is not null)
                    return isStatic
                        ? $"{CsTypeName(type)}.{prop.Name}"
                        : $"{targetCode}.{prop.Name}";
            }
            throw new CompileException(
                $"DotNet: {type.FullName}.{member} not found or arguments do not match " +
                "(VB6 error 438 at run time in the interpreter)");
        }
        var argCodes = ConvertDotNetArgs(method.GetParameters(), args, ctx, out _);
        var genericSuffix = genericTypeArgs is { Count: > 0 }
            ? "<" + string.Join(", ", genericTypeArgs.Select(CsTypeName)) + ">"
            : "";
        var receiver = isStatic ? CsTypeName(type) : targetCode;
        return $"{receiver}.{method.Name}{genericSuffix}({string.Join(", ", argCodes)})";
    }

    /// <summary>
    /// Statement-context ref/out write-back for direct .NET calls:
    /// declare temps, call, assign back. Returns false when the
    /// expression is not a direct call with ref/out arguments.
    /// </summary>
    private bool TryGenDirectCallWithWriteBack(StringBuilder sb, Expr expr, Ctx ctx,
        int indent, Func<string, string> emitResult)
    {
        var info = AnalyzeDirectCall(expr, ctx);
        if (info is null) return false;
        var (type, targetCode, member, args, isStatic, genericTypeArgs) = info.Value;
        var method = SelectDotNetMethod(type, member, args, ctx, isStatic, genericTypeArgs);
        if (method is null) return false;
        var parms = method.GetParameters();
        if (!parms.Any(p => p.ParameterType.IsByRef)) return false;

        var pad = Pad(indent);
        var argCodes = new List<string>();
        var writeBacks = new List<string>();
        for (var i = 0; i < parms.Length; i++)
        {
            var param = parms[i];
            var arg = i < args.Count ? args[i] : null;
            if (param.ParameterType.IsByRef)
            {
                var elem = param.ParameterType.GetElementType()!;
                var tmp = $"__ref{++_temp}";
                var isOut = param.IsOut;
                var init = !isOut && arg?.Value is not null
                    ? ConvertToDotNet(GenExpr(arg.Value, ctx), Infer(arg.Value, ctx), elem)
                    : DefaultDotNet(elem);
                sb.AppendLine($"{pad}{CsTypeName(elem)} {tmp} = {init};");
                argCodes.Add($"{(isOut ? "out" : "ref")} {tmp}");
                if (arg?.Value is NameExpr or MemberExpr
                    || arg?.Value is CallExpr { Target: NameExpr arrName }
                        && Lookup(arrName.Name, ctx) is { Dims: > 0 })
                {
                    var targetType = Infer(arg!.Value!, ctx);
                    writeBacks.Add(
                        $"{GenTarget(arg.Value!, ctx)} = {ConvertCode(tmp, MapDotNetType(elem), targetType)};");
                }
            }
            else
            {
                argCodes.Add(arg?.Value is null
                    ? DefaultDotNet(param.ParameterType)
                    : ConvertToDotNet(GenExpr(arg.Value, ctx), Infer(arg.Value, ctx),
                        param.ParameterType));
            }
        }
        var genericSuffix = genericTypeArgs is { Count: > 0 }
            ? "<" + string.Join(", ", genericTypeArgs.Select(CsTypeName)) + ">"
            : "";
        var receiver = isStatic ? CsTypeName(type) : targetCode;
        var callCode = $"{receiver}.{method.Name}{genericSuffix}({string.Join(", ", argCodes)})";
        if (method.ReturnType == typeof(void))
        {
            sb.AppendLine($"{pad}{callCode};");
        }
        else
        {
            var resultTmp = $"__result{++_temp}";
            sb.AppendLine($"{pad}var {resultTmp} = {callCode};");
            sb.AppendLine($"{pad}{emitResult(resultTmp)}");
        }
        foreach (var wb in writeBacks)
            sb.AppendLine($"{pad}{wb}");
        return true;
    }

    private (Type Type, string? TargetCode, string Member, List<CallArg> Args,
        bool IsStatic, List<Type>? GenericTypeArgs)? AnalyzeDirectCall(Expr expr, Ctx ctx)
    {
        if (expr is not CallExpr c) return null;
        if (IsDotNetCall(c, "Call"))
        {
            var typeName = LiteralString(c.Args.ElementAtOrDefault(0)?.Value);
            var methodName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
            if (typeName is null || methodName is null) return null;
            return (ResolveDotNetType(typeName), null, methodName,
                c.Args.Skip(2).ToList(), true, null);
        }
        if (IsDotNetCall(c, "CallGeneric"))
        {
            var typeName = LiteralString(c.Args.ElementAtOrDefault(0)?.Value);
            var methodName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
            var typeArgsText = LiteralString(c.Args.ElementAtOrDefault(2)?.Value);
            if (typeName is null || methodName is null || typeArgsText is null) return null;
            return (ResolveDotNetType(typeName), null, methodName,
                c.Args.Skip(3).ToList(), true,
                VBNet.SplitTypeArgs(typeArgsText).Select(ResolveDotNetType).ToList());
        }
        if (IsDotNetCall(c, "Invoke"))
        {
            var methodName = LiteralString(c.Args.ElementAtOrDefault(1)?.Value);
            if (methodName is null || c.Args.Count == 0) return null;
            var target = c.Args[0].Value!;
            var targetSym = SymbolOfExpr(target, ctx);
            if (targetSym?.RefType is { } refType && refType.StartsWith("dotnet:"))
                return (ResolveDotNetType(refType["dotnet:".Length..]),
                    DotNetCastCode(target, ctx), methodName,
                    c.Args.Skip(2).ToList(), false, null);
            return null;
        }
        if (c.Target is MemberExpr m && m.Target is not null &&
            SymbolOfExpr(m.Target, ctx)?.RefType is { } rt && rt.StartsWith("dotnet:"))
        {
            return (ResolveDotNetType(rt["dotnet:".Length..]),
                DotNetCastCode(m.Target, ctx), m.Name, c.Args, false, null);
        }
        return null;
    }

    // ---- .NET type resolution / overload selection -------------------------
    private static readonly Lazy<List<Assembly>> PlatformAssemblies = new(() =>
    {
        var list = new List<Assembly>();
        var tpa = (string?)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES");
        if (tpa is not null)
            foreach (var path in tpa.Split(Path.PathSeparator))
            {
                try { list.Add(Assembly.LoadFrom(path)); }
                catch { /* skip unloadable */ }
            }
        return list;
    });

    // External reference assemblies, loaded into a collectible
    // context from bytes (no file lock, a rebuilt dll is picked up
    // next compile) purely so DotNet.Call/New member selection can
    // reflect over their types. Cataloging/designer work uses
    // metadata only (AssemblyCatalog) and never loads them.
    private List<Assembly>? _referenceAssemblies;
    private System.Runtime.Loader.AssemblyLoadContext? _referenceContext;

    private List<Assembly> ReferenceAssembliesLoaded()
    {
        if (_referenceAssemblies is not null) return _referenceAssemblies;
        _referenceAssemblies = new List<Assembly>();
        var paths = _options.ReferenceAssemblies ??
                    Array.Empty<string>();
        if (paths.Count == 0) return _referenceAssemblies;
        var directories = paths
            .Select(p => Path.GetDirectoryName(Path.GetFullPath(p))!)
            .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        _referenceContext = new System.Runtime.Loader.AssemblyLoadContext(
            "VB7References", isCollectible: true);
        _referenceContext.Resolving += (context, name) =>
        {
            foreach (var dir in directories)
            {
                var candidate = Path.Combine(dir, name.Name + ".dll");
                if (!File.Exists(candidate)) continue;
                using var stream = File.OpenRead(candidate);
                return context.LoadFromStream(stream);
            }
            return null;
        };
        foreach (var path in paths)
        {
            try
            {
                using var stream = File.OpenRead(path);
                _referenceAssemblies.Add(
                    _referenceContext.LoadFromStream(stream));
            }
            catch (Exception ex) when (ex is BadImageFormatException or
                                       IOException)
            {
                throw new CompileException(
                    $"Referenced assembly '{path}' could not be loaded: " +
                    ex.Message);
            }
        }
        return _referenceAssemblies;
    }

    private Type ResolveDotNetType(string name)
    {
        var type = TryResolveDotNetType(name.Trim());
        if (type is null)
            throw new CompileException(
                $"DotNet type '{name}' not found (VB6 error 429 at run time in the interpreter). " +
                "Types from external dlls need a project reference " +
                "(Project > Add Reference).");
        if (!IsAllowedDotNetType(type))
            throw new CompileException(
                $"DotNet type '{name}' is not in the System.* allow-list " +
                "and not in a referenced assembly (VB6 error 429)");
        return type;
    }

    private bool IsAllowedDotNetType(Type type)
    {
        if (type.IsGenericType && !type.IsGenericTypeDefinition)
            return IsAllowedDotNetType(type.GetGenericTypeDefinition()) &&
                   type.GetGenericArguments().All(IsAllowedDotNetType);
        if (type.FullName is not null &&
            type.FullName.StartsWith("System.", StringComparison.Ordinal))
            return true;
        // Built-in ADODB types live in VB7.Runtime.
        if (type.FullName is not null &&
            type.FullName.StartsWith("VB7.Ado.", StringComparison.Ordinal))
            return true;
        // The project explicitly referenced this assembly: its types
        // are allowed, exactly like a VB6/Delphi reference.
        return ReferenceAssembliesLoaded().Any(a =>
            a == type.Assembly ||
            a.GetName().Name == type.Assembly.GetName().Name);
    }

    private Type? TryResolveDotNetType(string name)
    {
        var bracket = name.IndexOf('[');
        if (bracket >= 0 && name.EndsWith(']'))
        {
            var definition = TryResolveDotNetType(name[..bracket]);
            if (definition is null) return null;
            var args = VBNet.SplitTypeArgs(name[(bracket + 1)..^1])
                .Select(TryResolveDotNetType).ToArray();
            if (args.Any(a => a is null)) return null;
            return definition.MakeGenericType(args!);
        }
        var direct = Type.GetType(name);
        if (direct is not null) return direct;
        var runtimeType = typeof(VB7.VB).Assembly.GetType(name);
        if (runtimeType is not null) return runtimeType;
        foreach (var assembly in ReferenceAssembliesLoaded())
        {
            try
            {
                var t = assembly.GetType(name);
                if (t is not null) return t;
            }
            catch (Exception ex) when (ex is TypeLoadException or
                                       FileNotFoundException)
            {
                // e.g. a WinForms control type cataloged on Linux:
                // its base type cannot load here. Custom controls on
                // forms do not need reflection (metadata descriptors
                // drive codegen); DotNet.Call on such a type needs
                // Windows. Keep looking in other assemblies.
            }
        }
        foreach (var assembly in PlatformAssemblies.Value)
        {
            var t = assembly.GetType(name);
            if (t is not null) return t;
        }
        return null;
    }

    private MethodInfo? SelectDotNetMethod(Type type, string member,
        List<CallArg> args, Ctx ctx, bool isStatic, List<Type>? genericTypeArgs)
    {
        var flags = BindingFlags.Public |
                    (isStatic ? BindingFlags.Static : BindingFlags.Instance);
        var candidates = type.GetMethods(flags)
            .Where(m => string.Equals(m.Name, member, StringComparison.OrdinalIgnoreCase))
            .Where(m => genericTypeArgs is null
                ? !m.IsGenericMethodDefinition
                : m.IsGenericMethodDefinition &&
                  m.GetGenericArguments().Length == genericTypeArgs.Count)
            .Select(m => genericTypeArgs is null ? m : m.MakeGenericMethod(genericTypeArgs.ToArray()))
            .ToList();
        MethodInfo? best = null;
        var bestCost = int.MaxValue;
        foreach (var candidate in candidates)
        {
            var cost = ScoreDotNet(candidate.GetParameters(), args, ctx);
            if (cost is not null && cost < bestCost)
            {
                bestCost = cost.Value;
                best = candidate;
            }
        }
        return best;
    }

    private ConstructorInfo SelectDotNetConstructor(Type type, List<CallArg> args, Ctx ctx)
    {
        ConstructorInfo? best = null;
        var bestCost = int.MaxValue;
        foreach (var ctor in type.GetConstructors())
        {
            var cost = ScoreDotNet(ctor.GetParameters(), args, ctx);
            if (cost is not null && cost < bestCost)
            {
                bestCost = cost.Value;
                best = ctor;
            }
        }
        return best ?? throw new CompileException(
            $"DotNet.New: no constructor of {type.FullName} matches the arguments");
    }

    private int? ScoreDotNet(ParameterInfo[] parms, List<CallArg> args, Ctx ctx)
    {
        var hasParams = parms.Length > 0 &&
            parms[^1].GetCustomAttribute<ParamArrayAttribute>() is not null;
        if (!hasParams && parms.Length != args.Count)
        {
            // Allow omitted trailing optional parameters.
            if (args.Count > parms.Length) return null;
            if (parms.Skip(args.Count).Any(p => !p.IsOptional)) return null;
        }
        if (hasParams && args.Count < parms.Length - 1) return null;
        // Prefer fewer parameters (omitted optionals) on ties.
        var cost = parms.Length;
        for (var i = 0; i < args.Count; i++)
        {
            var paramType = i < parms.Length
                ? parms[i].ParameterType
                : parms[^1].ParameterType.GetElementType()!;
            if (paramType.IsByRef) paramType = paramType.GetElementType()!;
            var arg = args[i].Value;
            if (arg is null)
            {
                cost += paramType.IsValueType ? 100 : 1;
                continue;
            }
            var argType = Infer(arg, ctx);
            var c = DotNetArgCost(argType, paramType);
            if (c is null) return null;
            cost += c.Value;
        }
        return cost;
    }

    private static int? DotNetArgCost(VbType argType, Type paramType)
    {
        if (paramType == typeof(object)) return 3;
        // VB array argument to a .NET array / IEnumerable<T> parameter
        // (String.Join("-", parts), Enumerable methods, ...).
        if (argType.IsArray)
        {
            var elem = paramType.IsArray ? paramType.GetElementType()
                : paramType.IsGenericType
                    && paramType.GetGenericTypeDefinition() == typeof(IEnumerable<>)
                    ? paramType.GetGenericArguments()[0]
                    : null;
            if (elem is null) return null;
            return DotNetArgCost(argType with { IsArray = false }, elem) is { } c
                ? c + 1 : null;
        }
        return argType.Kind switch
        {
            VbTypeKind.String => paramType == typeof(string) ? 0 : null,
            VbTypeKind.Boolean => paramType == typeof(bool) ? 0 : null,
            VbTypeKind.Byte or VbTypeKind.Integer or VbTypeKind.Long =>
                paramType == typeof(int) ? 0
                : paramType == typeof(long) ? 1
                : paramType == typeof(double) ? 2
                : paramType == typeof(short) || paramType == typeof(byte) ? 2
                : null,
            VbTypeKind.Double or VbTypeKind.Single or VbTypeKind.Currency =>
                paramType == typeof(double) ? 0
                : paramType == typeof(float) ? 1
                : paramType == typeof(int) || paramType == typeof(long) ? 3
                : null,
            VbTypeKind.Date => paramType == typeof(DateTime) ? 0 : null,
            // Variant/Object can hold anything, but a plain string/
            // numeric/bool parameter is a likelier intent than an
            // exotic reference type (JsonSerializer.Deserialize<T>
            // (string) vs (JsonDocument) for a string expression).
            VbTypeKind.Variant or VbTypeKind.Object =>
                paramType == typeof(string) || paramType == typeof(bool)
                || paramType == typeof(DateTime)
                || paramType == typeof(int) || paramType == typeof(long)
                || paramType == typeof(double) || paramType == typeof(float)
                || paramType == typeof(short) || paramType == typeof(byte)
                    ? 2 : 4,
            VbTypeKind.UserType => paramType.IsAssignableFrom(
                typeof(object)) ? 2 : null,
            _ => null,
        };
    }

    private List<string> ConvertDotNetArgs(ParameterInfo[] parms,
        List<CallArg> args, Ctx ctx, out bool hasRefOut)
    {
        hasRefOut = parms.Any(p => p.ParameterType.IsByRef);
        var codes = new List<string>();
        var hasParams = parms.Length > 0 &&
            parms[^1].GetCustomAttribute<ParamArrayAttribute>() is not null;
        for (var i = 0; i < parms.Length; i++)
        {
            var param = parms[i];
            var paramType = param.ParameterType;
            if (paramType.IsByRef)
            {
                // Expression context: ref/out without write-back.
                // Statement context is handled by
                // TryGenDirectCallWithWriteBack; reaching here means
                // the call is nested — use a discard temp via out var.
                var elem = paramType.GetElementType()!;
                codes.Add(param.IsOut
                    ? $"out {CsTypeName(elem)} _"
                    : $"ref {CsTypeName(elem)} __discard{++_temp}");
                continue;
            }
            if (hasParams && i == parms.Length - 1)
            {
                var elem = paramType.GetElementType()!;
                // Single VB array filling the params array:
                // String.Join("-", parts) passes parts as string[].
                if (args.Count == parms.Length && args[i].Value is not null
                    && Infer(args[i].Value!, ctx).IsArray)
                {
                    codes.Add(ConvertToDotNet(GenExpr(args[i].Value!, ctx),
                        Infer(args[i].Value!, ctx), paramType));
                    break;
                }
                for (var j = i; j < args.Count; j++)
                {
                    var a = args[j].Value;
                    codes.Add(a is null
                        ? DefaultDotNet(elem)
                        : ConvertToDotNet(GenExpr(a, ctx), Infer(a, ctx), elem));
                }
                break;
            }
            if (i >= args.Count)
            {
                // Omit trailing optional parameters instead of filling
                // null: Deserialize<T>(string, null) is ambiguous
                // between JsonSerializerOptions and JsonTypeInfo.
                if (param.IsOptional) break;
                codes.Add(DefaultDotNet(paramType));
                continue;
            }
            if (args[i].Value is null)
            {
                codes.Add(DefaultDotNet(paramType));
                continue;
            }
            var arg = args[i].Value!;
            codes.Add(ConvertToDotNet(GenExpr(arg, ctx), Infer(arg, ctx), paramType));
        }
        return codes;
    }

    private string ConvertToDotNet(string code, VbType from, Type paramType)
    {
        if (paramType == typeof(object)) return code;
        if (from.IsArray && (paramType.IsArray
            || (paramType.IsGenericType
                && paramType.GetGenericTypeDefinition() == typeof(IEnumerable<>))))
        {
            var elem = paramType.IsArray ? paramType.GetElementType()!
                : paramType.GetGenericArguments()[0];
            // VBArray<T> where T already matches the element type.
            var fromElem = CsType(@from with { IsArray = false });
            return fromElem == CsTypeName(elem)
                ? $"VB7.VB.ToNetArray({code})"
                : $"VB7.VB.ConvertArray<{CsTypeName(elem)}>({code})";
        }
        if (paramType == typeof(string)) return $"VB7.VB.CStr({code})";
        if (paramType == typeof(bool)) return $"VB7.VB.CBool({code})";
        if (paramType == typeof(int)) return $"VB7.VB.CLng({code})";
        if (paramType == typeof(long)) return $"(long)VB7.VB.CDbl({code})";
        if (paramType == typeof(double)) return $"VB7.VB.CDbl({code})";
        if (paramType == typeof(float)) return $"VB7.VB.CSng({code})";
        if (paramType == typeof(short)) return $"VB7.VB.CInt({code})";
        if (paramType == typeof(byte)) return $"VB7.VB.CByte({code})";
        if (paramType == typeof(DateTime)) return $"VB7.VB.CDate({code})";
        if (paramType.IsAssignableFrom(typeof(string)) && from.Kind == VbTypeKind.String)
            return code;
        return $"({CsTypeName(paramType)})({code})";
    }

    private static string DefaultDotNet(Type t) =>
        t == typeof(string) ? "\"\""
        : t.IsValueType ? $"default({CsTypeName(t)})"
        : "null";

    private static VbType MapDotNetType(Type t)
    {
        if (t == typeof(string)) return VbType.String;
        if (t == typeof(bool)) return VbType.Boolean;
        if (t == typeof(int) || t == typeof(long)) return VbType.Long;
        if (t == typeof(short)) return VbType.Integer;
        if (t == typeof(byte)) return VbType.Byte;
        if (t == typeof(double)) return VbType.Double;
        if (t == typeof(float)) return VbType.Single;
        if (t == typeof(DateTime)) return VbType.Date;
        if (t == typeof(void)) return VbType.Void;
        if (t.FullName is not null &&
            t.FullName.StartsWith("VB7.Ado.", StringComparison.Ordinal))
            return new VbType(VbTypeKind.UserType,
                "ADODB." + t.Name);
        return VbType.Object;
    }

    private static string CsTypeName(Type t)
    {
        if (t.IsArray) return CsTypeName(t.GetElementType()!) + "[]";
        if (t.IsGenericType)
        {
            var name = t.GetGenericTypeDefinition().FullName!;
            name = name[..name.IndexOf('`')];
            return "global::" + name + "<" +
                   string.Join(", ", t.GetGenericArguments().Select(CsTypeName)) + ">";
        }
        return t.FullName switch
        {
            "System.String" => "string",
            "System.Boolean" => "bool",
            "System.Int32" => "int",
            "System.Int64" => "long",
            "System.Int16" => "short",
            "System.Byte" => "byte",
            "System.Double" => "double",
            "System.Single" => "float",
            "System.Object" => "object",
            "System.Void" => "void",
            _ => "global::" + t.FullName!.Replace('+', '.'),
        };
    }
}
