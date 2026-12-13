using System.Globalization;
using System.Text;

namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// OCX wrapper generation (real hosting, 2026-12-13): per coclass, a
// thin strongly-typed C# facade over VB7.WinForms.VbAxHost (the
// shared AxHost + IDispatch late-binding host), generated into the
// same generated-C# file vb7c writes to obj/ — so publish deployment
// modes recompile the wrapper with the rest, no extra plumbing.
//
//   public sealed class AxMSFlexGrid : VB7.WinForms.VbAxHost
//   {
//       public AxMSFlexGrid() : base("{6266D3A0-...}", "MSFlexGridLib.MSFlexGrid", "{...}") { }
//       public int Rows { get => VbAxConvert.ToInt32(GetOcxProperty("Rows", 13));
//                         set => SetOcxProperty("Rows", 13, value, 3); }
//       public void AddItem(string item, object index = null) => ...
//       public delegate void ClickEventHandler();
//       public new event ClickEventHandler? Click;
//       protected override object?[]? OnOcxEvent(int dispid, object?[] args) { switch... }
//   }
//
// Extender properties (Left/Top/Width/Height in twips, Name, Index,
// TabIndex/TabStop, Enabled/Visible, Tag, Dock/Anchor) live on the
// host/WinForms and are not regenerated. BackColor/ForeColor are the
// host's OLE-color members forwarding to the OCX. Everything else
// from the type library is generated, hidden members included only
// when they are the VB6-visible surface (Hidden ones are skipped).
// ---------------------------------------------------------------------

public static class AxWrapperGenerator
{
    public const string GeneratedNamespace = "VB7.ActiveX.Generated";

    /// <summary>Members provided by VbAxHost/Control with VB6
    /// extender semantics; the facade does not regenerate them.</summary>
    private static readonly HashSet<string> ExtenderMembers =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "Left", "Top", "Width", "Height", "Name", "Index",
            "TabIndex", "TabStop", "Enabled", "Visible", "Tag",
            "BackColor", "ForeColor", "MousePointer", "Dock",
            "Anchor", "Container", "Parent", "hWnd", "HelpContextID",
            "WhatsThisHelpID", "DragMode", "OLEDropMode",
            "ToolTipText", "DataField", "DataMember", "DataSource",
            "CausesValidation", "RightToLeft",
        };

    /// <summary>C# class name for a coclass wrapper (AxImp-style).</summary>
    public static string ClassNameFor(AxCoClass coclass) =>
        "Ax" + SanitizeIdentifier(coclass.Name);

    public static string FullTypeNameFor(AxCoClass coclass) =>
        GeneratedNamespace + "." + ClassNameFor(coclass);

    /// <summary>Facade event member name: the OCX event name, unless
    /// it collides with a generated property/method (then +Event).</summary>
    public static string EventMemberName(AxCoClass coclass, AxEvent ev)
    {
        var collides =
            coclass.Props.Any(p => !p.Hidden &&
                p.Name.Equals(ev.Name, StringComparison.OrdinalIgnoreCase) &&
                !ExtenderMembers.Contains(p.Name)) ||
            coclass.Meths.Any(m => !m.Hidden &&
                m.Name.Equals(ev.Name, StringComparison.OrdinalIgnoreCase));
        return collides ? ev.Name + "Event" : ev.Name;
    }

    public static string Generate(AxTypeLibrary library, AxCoClass coclass)
    {
        var sb = new StringBuilder();
        var className = ClassNameFor(coclass);
        sb.AppendLine($"// ActiveX wrapper for {library.Name}.{coclass.Name} " +
                      $"(CLSID {coclass.Clsid:B}), generated from the type library.");
        sb.AppendLine($"namespace {GeneratedNamespace}");
        sb.AppendLine("{");
        sb.AppendLine($"    public sealed class {className} : VB7.WinForms.VbAxHost");
        sb.AppendLine("    {");
        sb.AppendLine($"        public {className}() : base(" +
                      $"{StrLit(coclass.Clsid.ToString("B"))}, " +
                      $"{StrLit(library.Name + "." + coclass.Name)}, " +
                      (coclass.EventInterfaceId == Guid.Empty
                          ? "null"
                          : StrLit(coclass.EventInterfaceId.ToString("B"))) +
                      ") { }");
        sb.AppendLine();

        var generated = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var property in coclass.Props)
        {
            if (property.Hidden || ExtenderMembers.Contains(property.Name))
                continue;
            if (!generated.Add("P:" + property.Name)) continue;
            GenProperty(sb, property);
        }
        foreach (var method in coclass.Meths)
        {
            if (method.Hidden) continue;
            if (ExtenderMembers.Contains(method.Name)) continue;
            // A method sharing a property's name (get_X style pairs
            // already merged into properties by the reader) would
            // not compile; the property wins.
            if (generated.Contains("P:" + method.Name)) continue;
            if (!generated.Add("M:" + method.Name + "/" +
                               method.Params.Count)) continue;
            GenMethod(sb, method);
        }
        foreach (var ev in coclass.Evts)
            GenEvent(sb, coclass, ev);
        GenEventDispatch(sb, coclass);
        sb.AppendLine("    }");
        sb.AppendLine("}");
        return sb.ToString();
    }

    // ---- properties ----------------------------------------------------

    private static void GenProperty(StringBuilder sb, AxProperty property)
    {
        var name = SanitizeIdentifier(property.Name);
        var type = property.Type.CSharpType;
        var vt = (int)property.Type.Kind;
        var dispid = property.DispId.ToString(CultureInfo.InvariantCulture);
        if (property.IsIndexed)
        {
            // Indexed property: get_X(i, j) / set_X(i, j, value),
            // the shape CodeGen already uses for control List(i).
            var indexParams = ParameterList(property.Index);
            var indexArgs = string.Join(", ",
                property.Index.Select(p => "            " +
                    ParamName(p.Name)));
            if (property.CanGet)
            {
                sb.AppendLine($"        public {type} get_{name}({indexParams}) =>");
                sb.AppendLine($"            {ConvertCall(type, $"GetOcxProperty({StrLit(property.Name)}, {dispid}, new object?[] {{ {ArgList(property.Index)} }})")};");
            }
            if (property.CanPut || property.CanPutRef)
            {
                var setter = property.CanPutRef && !property.CanPut
                    ? "SetOcxPropertyRef" : "SetOcxProperty";
                sb.AppendLine($"        public void set_{name}({indexParams}, {type} value) =>");
                sb.AppendLine($"            {setter}({StrLit(property.Name)}, {dispid}, value, {vt}, new object?[] {{ {ArgList(property.Index)} }});");
            }
            _ = indexArgs;
            sb.AppendLine();
            return;
        }

        var needsNew = NeedsNew(property.Name);
        sb.AppendLine($"        public {(needsNew ? "new " : "")}{type} {name}");
        sb.AppendLine("        {");
        if (property.CanGet)
            sb.AppendLine($"            get => {ConvertCall(type, $"GetOcxProperty({StrLit(property.Name)}, {dispid})")};");
        if (property.CanPut || property.CanPutRef)
        {
            var setter = property.CanPutRef && !property.CanPut
                ? "SetOcxPropertyRef" : "SetOcxProperty";
            sb.AppendLine($"            set => {setter}({StrLit(property.Name)}, {dispid}, value, {vt});");
        }
        sb.AppendLine("        }");
        sb.AppendLine();
    }

    // ---- methods ---------------------------------------------------------

    private static void GenMethod(StringBuilder sb, AxMethod method)
    {
        var name = SanitizeIdentifier(method.Name);
        var returnType = method.ReturnType.CSharpType;
        var needsNew = NeedsNew(method.Name);
        var hints = string.Join(", ",
            method.Params.Select(p =>
                ((int)p.Type.Kind | (p.Type.ByRef ? 0x4000 : 0))
                    .ToString(CultureInfo.InvariantCulture)));
        sb.AppendLine($"        public {(needsNew ? "new " : "")}{returnType} {name}({ParameterList(method.Params)})");
        sb.AppendLine("        {");
        sb.AppendLine($"            var __args = new object?[] {{ {ArgList(method.Params)} }};");
        var invoke = $"InvokeOcxMethod({StrLit(method.Name)}, " +
                     $"{method.DispId.ToString(CultureInfo.InvariantCulture)}, " +
                     $"new int[] {{ {hints} }}, __args)";
        if (returnType == "void")
            sb.AppendLine($"            {invoke};");
        else
            sb.AppendLine($"            var __result = {ConvertCall(returnType, invoke)};");
        for (var i = 0; i < method.Params.Count; i++)
        {
            var param = method.Params[i];
            if (!param.Type.ByRef) continue;
            sb.AppendLine($"            {ParamName(param.Name)} = " +
                          $"{ConvertCall(param.Type.CSharpType, $"__args[{i}]")};");
        }
        if (returnType != "void")
            sb.AppendLine("            return __result;");
        sb.AppendLine("        }");
        sb.AppendLine();
    }

    // ---- events ------------------------------------------------------------

    private static void GenEvent(StringBuilder sb, AxCoClass coclass, AxEvent ev)
    {
        var member = EventMemberName(coclass, ev);
        var delegateName = SanitizeIdentifier(member) + "EventHandler";
        var parameters = string.Join(", ", ev.Params.Select(p =>
            (p.Type.ByRef ? "ref " : "") + p.Type.CSharpType + " " +
            ParamName(p.Name)));
        sb.AppendLine($"        public delegate void {delegateName}({parameters});");
        // OCX Click/DblClick/etc. hide the WinForms events of the
        // same name: VB6 code subscribes to the OCX event.
        var needsNew = NeedsNew(member);
        sb.AppendLine($"        public {(needsNew ? "new " : "")}event {delegateName}? {SanitizeIdentifier(member)};");
        sb.AppendLine();
    }

    private static void GenEventDispatch(StringBuilder sb, AxCoClass coclass)
    {
        if (coclass.Evts.Count == 0) return;
        sb.AppendLine("        protected override object?[]? OnOcxEvent(int dispid, object?[] args)");
        sb.AppendLine("        {");
        sb.AppendLine("            switch (dispid)");
        sb.AppendLine("            {");
        foreach (var ev in coclass.Evts)
        {
            var member = SanitizeIdentifier(EventMemberName(coclass, ev));
            sb.AppendLine($"                case {ev.DispId.ToString(CultureInfo.InvariantCulture)}: // {ev.Name}");
            sb.AppendLine($"                    if ({member} is not null)");
            sb.AppendLine("                    {");
            for (var i = 0; i < ev.Params.Count; i++)
            {
                var param = ev.Params[i];
                sb.AppendLine($"                        var __p{i} = " +
                              $"{ConvertCall(param.Type.CSharpType, $"args.Length > {i} ? args[{i}] : null")};");
            }
            var callArgs = string.Join(", ", ev.Params.Select((p, i) =>
                (p.Type.ByRef ? "ref " : "") + $"__p{i}"));
            sb.AppendLine($"                        {member}({callArgs});");
            if (ev.Params.Any(p => p.Type.ByRef))
            {
                for (var i = 0; i < ev.Params.Count; i++)
                    if (ev.Params[i].Type.ByRef)
                        sb.AppendLine($"                        if (args.Length > {i}) args[{i}] = __p{i};");
                sb.AppendLine("                        return args;");
            }
            sb.AppendLine("                    }");
            sb.AppendLine("                    break;");
        }
        sb.AppendLine("            }");
        sb.AppendLine("            return null;");
        sb.AppendLine("        }");
    }

    // ---- helpers -----------------------------------------------------------

    /// <summary>Names that already exist on Control/VbAxHost and must
    /// be hidden with `new` when the OCX redefines them.</summary>
    private static readonly HashSet<string> BaseMembers =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "Text", "Caption", "Font", "Click", "DoubleClick",
            "DblClick", "MouseDown", "MouseUp", "MouseMove",
            "KeyDown", "KeyUp", "KeyPress", "GotFocus", "LostFocus",
            "Resize", "Paint", "Refresh", "SetFocus", "Move",
            "ZOrder", "Show", "Hide", "Focus", "Dispose", "Site",
            "Cursor", "ContextMenuStrip", "BackgroundImage",
            "AllowDrop", "AutoSize", "BorderStyle", "CausesValidation",
            "ClientSize", "Location", "Size", "Bounds", "Controls",
            "Handle", "IsHandleCreated", "Invoke", "BeginInvoke",
            "CreateControl", "Update", "Invalidate", "Select",
            "GetOcx", "OcxState", "ContainingControl", "EditMode",
            "Index", "OcxTypeName", "Clsid",
        };

    private static bool NeedsNew(string name) => BaseMembers.Contains(name);

    private static string ConvertCall(string csharpType, string expr) =>
        csharpType switch
        {
            "int" => $"VB7.WinForms.VbAxConvert.ToInt32({expr})",
            "long" => $"VB7.WinForms.VbAxConvert.ToInt64({expr})",
            "double" => $"VB7.WinForms.VbAxConvert.ToDouble({expr})",
            "bool" => $"VB7.WinForms.VbAxConvert.ToBoolean({expr})",
            "string" => $"VB7.WinForms.VbAxConvert.ToStringValue({expr})",
            "System.DateTime" =>
                $"VB7.WinForms.VbAxConvert.ToDateTime({expr})",
            "decimal" => $"VB7.WinForms.VbAxConvert.ToDecimal({expr})",
            _ => expr,
        };

    private static string ParameterList(IReadOnlyList<AxParameter> parameters) =>
        string.Join(", ", parameters.Select(p =>
            (p.Type.ByRef ? "ref " : "") + p.Type.CSharpType + " " +
            ParamName(p.Name) +
            (p.Optional && !p.Type.ByRef
                ? " = " + DefaultLiteral(p)
                : "")));

    private static string ArgList(IReadOnlyList<AxParameter> parameters) =>
        string.Join(", ", parameters.Select(p => ParamName(p.Name)));

    private static string DefaultLiteral(AxParameter param)
    {
        if (!param.HasDefault || param.DefaultValue is null)
            return param.Type.CSharpType switch
            {
                "string" => "\"\"",
                "bool" => "false",
                "object" => "null",
                "System.DateTime" => "default",
                "decimal" => "0m",
                _ => "0",
            };
        return param.DefaultValue switch
        {
            string text => StrLit(text),
            bool flag => flag ? "true" : "false",
            double number => number.ToString("R",
                CultureInfo.InvariantCulture),
            float number => number.ToString("R",
                CultureInfo.InvariantCulture),
            decimal number => number.ToString(
                CultureInfo.InvariantCulture) + "m",
            DateTime date => "default",
            _ => Convert.ToString(param.DefaultValue,
                     CultureInfo.InvariantCulture) ?? "0",
        };
    }

    private static readonly HashSet<string> CSharpKeywords = new()
    {
        "abstract", "as", "base", "bool", "break", "byte", "case",
        "catch", "char", "checked", "class", "const", "continue",
        "decimal", "default", "delegate", "do", "double", "else",
        "enum", "event", "explicit", "extern", "false", "finally",
        "fixed", "float", "for", "foreach", "goto", "if", "implicit",
        "in", "int", "interface", "internal", "is", "lock", "long",
        "namespace", "new", "null", "object", "operator", "out",
        "override", "params", "private", "protected", "public",
        "readonly", "ref", "return", "sbyte", "sealed", "short",
        "sizeof", "stackalloc", "static", "string", "struct",
        "switch", "this", "throw", "true", "try", "typeof", "uint",
        "ulong", "unchecked", "unsafe", "ushort", "using", "virtual",
        "void", "volatile", "while",
    };

    public static string SanitizeIdentifier(string name)
    {
        var sb = new StringBuilder();
        foreach (var ch in name)
            sb.Append(char.IsLetterOrDigit(ch) || ch == '_' ? ch : '_');
        var result = sb.ToString();
        if (result.Length == 0 || char.IsDigit(result[0]))
            result = "_" + result;
        return CSharpKeywords.Contains(result) ? "@" + result : result;
    }

    private static string ParamName(string name)
    {
        var sanitized = SanitizeIdentifier(
            name.Length == 0 ? "arg" : name);
        // Lower-case first letter for parameter style, but keep
        // VB6 names recognizable (Row -> row).
        if (sanitized.Length > 1 && char.IsUpper(sanitized[0]) &&
            char.IsLower(sanitized[1]))
            sanitized = char.ToLowerInvariant(sanitized[0]) +
                        sanitized[1..];
        return sanitized;
    }

    private static string StrLit(string value) =>
        "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
}
