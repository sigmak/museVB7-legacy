using System.Globalization;
using System.Text;

namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// OCX wrapper generation (real hosting, 2026-12-13; full-feature
// audit same day): per coclass, a thin strongly-typed C# facade
// over VB7.WinForms.VbAxHost (controls) or VB7.WinForms.VbComObject
// (non-control helper coclasses), generated into the same
// generated-C# file vb7c writes to obj/.
//
// Full-feature rules (user directive: reference controls must
// expose ALL original features, no limiting):
//   * Hidden/restricted members ARE generated (EditorBrowsable
//     Never): VB6 hides them in the Object Browser but they stay
//     callable. Only true plumbing is not a facade member:
//     _NewEnum (-4) becomes GetEnumerator()/IEnumerable, and
//     vtable-only memids (>= 0x60000000, IUnknown/IDispatch) are
//     not dispatch-callable at all.
//   * Enum-typed slots use the generated C# enum (GenerateTypes
//     emits enums/constants/records once per library into
//     VB7.ActiveX.Generated.<Library>); SAFEARRAY slots are typed
//     arrays; dispatch slots typed by a non-control coclass of the
//     same library use that coclass's wrapper (Wrap/DispatchObject).
//   * Optional parameters: with a type-library default, a typed
//     C# optional with that literal; without one, `object x = null`
//     substituted with VbAxMissing.Value (VT_ERROR/
//     DISP_E_PARAMNOTFOUND) so IsMissing branches in the OCX see
//     a truly omitted argument, never 0/"".
//   * ParamArray flattens; ByRef (incl. arrays/enums) writes back;
//     indexed properties get get_/set_ plus a C# indexer when they
//     are the default property; put+putref properties also get a
//     set_<Name>Ref method (VB6 Let vs Set).
//   * Extender members (AxExtender.HostMembers: geometry twips,
//     Name/Index/Tab*, Enabled/Visible/Tag, Container/Parent,
//     ToolTipText, OLE BackColor/ForeColor/MousePointer,
//     Dock/Anchor) are container-provided and never dispatched.
//     Everything else the OCX declares — DataSource, hWnd, ... —
//     is generated.
//
// Parent wiring: call GenerateTypes(library) ONCE per library used
// (or GenerateLibrary), then Generate(library, coclass) per used
// coclass. Enum-typed members reference the GenerateTypes enums.
// Generate() also appends the coclass's early-bound interop
// interfaces (AxInteropGenerator: [ComImport] default + event
// IDispatch interfaces, AxImp pattern) after the facade, so the
// generated file a project compiles always carries both the
// late-binding facade and the early-bound contract.
// ---------------------------------------------------------------------

public static class AxWrapperGenerator
{
    public const string GeneratedNamespace = "VB7.ActiveX.Generated";

    /// <summary>Members the host provides with VB6 extender
    /// semantics (AxExtender is the single routing table); the
    /// facade does not regenerate them, so code access like
    /// fpSpread1.Height resolves to the host bounds in twips and
    /// is never dispatched to the OCX (2026-12-14: Height forwarded
    /// via IDispatch failed activation with DISP_E_UNKNOWNNAME).
    /// Everything else the OCX declares — DataSource, hWnd,
    /// ToolTipText is extender, ... — is generated.</summary>
    private static readonly HashSet<string> ExtenderMembers =
        new(AxExtender.HostMembers, StringComparer.OrdinalIgnoreCase);

    public static bool IsExtenderMember(string name) =>
        ExtenderMembers.Contains(name);

    /// <summary>C# class name for a control coclass wrapper.</summary>
    public static string ClassNameFor(AxCoClass coclass) =>
        "Ax" + SanitizeIdentifier(coclass.Name);

    /// <summary>C# class name for a non-control coclass wrapper
    /// (plain name, VB6 Dim x As Lib.Helper shape).</summary>
    public static string ComClassNameFor(AxCoClass coclass) =>
        SanitizeIdentifier(coclass.Name);

    public static string FullTypeNameFor(AxCoClass coclass) =>
        GeneratedNamespace + "." +
        (coclass.IsControl ? ClassNameFor(coclass)
                           : ComClassNameFor(coclass));

    /// <summary>Namespace holding a library's enums/constants/
    /// records: VB7.ActiveX.Generated.&lt;Library&gt;.</summary>
    public static string LibraryNamespaceFor(AxTypeLibrary library) =>
        GeneratedNamespace + "." + SanitizeIdentifier(library.Name);

    /// <summary>Full C# name of a generated enum type.</summary>
    public static string EnumTypeNameFor(
        AxTypeLibrary library, string enumName) =>
        LibraryNamespaceFor(library) + "." +
        SanitizeIdentifier(ShortName(enumName));

    /// <summary>Full C# name of the library constants class (all
    /// module/interface constants and enum members, VB6-unqualified
    /// shape).</summary>
    public static string ConstantClassNameFor(AxTypeLibrary library) =>
        LibraryNamespaceFor(library) + ".Constants";

    public static string RecordTypeNameFor(
        AxTypeLibrary library, string recordName) =>
        LibraryNamespaceFor(library) + "." +
        SanitizeIdentifier(ShortName(recordName));

    private static string ShortName(string name) =>
        name[(name.LastIndexOf('.') + 1)..];

    /// <summary>Facade event member name: the OCX event name, unless
    /// it collides with a generated property/method (then +Event).</summary>
    public static string EventMemberName(AxCoClass coclass, AxEvent ev)
    {
        var collides =
            coclass.Props.Any(p =>
                p.Name.Equals(ev.Name, StringComparison.OrdinalIgnoreCase) &&
                !ExtenderMembers.Contains(p.Name)) ||
            coclass.Meths.Any(m =>
                m.Name.Equals(ev.Name, StringComparison.OrdinalIgnoreCase) &&
                !IsPlumbing(m));
        return collides ? ev.Name + "Event" : ev.Name;
    }

    /// <summary>Generated C# name of a method: its name, or
    /// Name_Method when a property (or get_/set_ accessor) of the
    /// same name wins the plain name.</summary>
    public static string MethodMemberName(
        AxCoClass coclass, AxMethod method)
    {
        var collides = coclass.Props.Any(p =>
            !ExtenderMembers.Contains(p.Name) &&
            (p.Name.Equals(method.Name,
                 StringComparison.OrdinalIgnoreCase) ||
             ("get_" + p.Name).Equals(method.Name,
                 StringComparison.OrdinalIgnoreCase) ||
             ("set_" + p.Name).Equals(method.Name,
                 StringComparison.OrdinalIgnoreCase)));
        return collides ? method.Name + "_Method" : method.Name;
    }

    /// <summary>True for members that are not dispatch-callable
    /// facade surface: _NewEnum (becomes GetEnumerator) and
    /// vtable-only IUnknown/IDispatch entries.</summary>
    public static bool IsPlumbing(AxMethod method) =>
        method.DispId == -4 || method.DispId >= 0x60000000;

    /// <summary>Resolved facade C# type for a slot in this library:
    /// generated enum, typed array, non-control coclass wrapper,
    /// or the scalar mapping. CodeGen must use this (not
    /// AxType.CSharpType) for event lambda parameters and .frm
    /// literals so they match the generated facade exactly.</summary>
    public static string CSharpTypeFor(
        AxTypeLibrary library, AxType type)
    {
        if (type.IsArray)
        {
            var element = type.ElementType is { } e && !e.IsArray
                ? CSharpTypeFor(library, e)
                : "object";
            return element + "[]";
        }
        if (type.EnumName is not null &&
            library.FindEnum(type.EnumName) is not null)
            return EnumTypeNameFor(library, type.EnumName);
        if (type.Kind is AxVarType.Dispatch or AxVarType.Unknown &&
            type.ShortTypeName is { } shortName &&
            library.Classes.FirstOrDefault(c =>
                !c.IsControl && c.Name.Equals(shortName,
                    StringComparison.OrdinalIgnoreCase)) is { } com)
            return FullTypeNameFor(com);
        if (type.Kind == AxVarType.Variant &&
            type.ShortTypeName is { } recordName &&
            library.RecordDefs.Any(r => r.Name.Equals(recordName,
                StringComparison.OrdinalIgnoreCase)))
            return RecordTypeNameFor(library, recordName);
        return type.ScalarCSharpType;
    }

    // ---- library types (enums / constants / records) -------------------

    /// <summary>Emit the library's enum definitions, constants
    /// (module classes + one Constants class with everything), and
    /// record structs. Call ONCE per library used; Generate()
    /// facades reference these types.</summary>
    public static string GenerateTypes(AxTypeLibrary library)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"// ActiveX types for {library.Name} " +
                      "(enums, constants, records), generated " +
                      "from the type library.");
        sb.AppendLine($"namespace {LibraryNamespaceFor(library)}");
        sb.AppendLine("{");
        var typeNames = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase) { "Constants" };
        foreach (var enumDef in library.EnumDefs)
        {
            if (!typeNames.Add(SanitizeIdentifier(enumDef.Name)))
                continue; // duplicate type name: first wins
            if (enumDef.Hidden || enumDef.Restricted)
                sb.AppendLine("    " + EditorBrowsableNever);
            sb.AppendLine(
                $"    public enum {SanitizeIdentifier(enumDef.Name)}");
            sb.AppendLine("    {");
            var seen = new HashSet<string>(
                StringComparer.OrdinalIgnoreCase);
            foreach (var member in enumDef.MemberList)
            {
                var name = SanitizeIdentifier(member.Name);
                if (!seen.Add(name)) name += "_" + member.Value;
                sb.AppendLine($"        {name} = " +
                    member.Value.ToString(
                        CultureInfo.InvariantCulture) + ",");
            }
            sb.AppendLine("    }");
            sb.AppendLine();
        }
        foreach (var record in library.RecordDefs)
        {
            if (!typeNames.Add(SanitizeIdentifier(record.Name)))
                continue;
            sb.AppendLine(
                $"    public struct {SanitizeIdentifier(record.Name)}");
            sb.AppendLine("    {");
            var seen = new HashSet<string>(
                StringComparer.OrdinalIgnoreCase);
            foreach (var field in record.FieldList)
            {
                var name = SanitizeIdentifier(field.Name);
                if (!seen.Add(name)) continue;
                sb.AppendLine(
                    $"        public {CSharpTypeFor(library, field.Type)} {name};");
            }
            sb.AppendLine("    }");
            sb.AppendLine();
        }
        foreach (var module in library.ModuleDefs)
        {
            var moduleName = SanitizeIdentifier(module.Name);
            if (!typeNames.Add(moduleName))
                moduleName += "_Module";
            sb.AppendLine("    public static class " + moduleName);
            sb.AppendLine("    {");
            GenConstants(sb, library, module.Consts, "        ");
            sb.AppendLine("    }");
            sb.AppendLine();
        }
        sb.AppendLine("    public static class Constants");
        sb.AppendLine("    {");
        GenConstants(sb, library, library.AllConstants.ToList(),
            "        ");
        sb.AppendLine("    }");
        sb.AppendLine("}");
        return sb.ToString();
    }

    private static void GenConstants(StringBuilder sb,
        AxTypeLibrary library, IReadOnlyList<AxConstant> constants,
        string pad)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var constant in constants)
        {
            var name = SanitizeIdentifier(constant.Name);
            if (!seen.Add(name))
            {
                sb.AppendLine(pad + "// duplicate constant " +
                    $"{constant.Name} (first definition wins)");
                continue;
            }
            sb.AppendLine(pad + ConstantDeclaration(
                library, constant, name));
        }
    }

    private static string ConstantDeclaration(AxTypeLibrary library,
        AxConstant constant, string name)
    {
        var type = constant.Type is { } t
            ? CSharpTypeFor(library, t)
            : constant.Value switch
            {
                string => "string",
                bool => "bool",
                double or float => "double",
                decimal => "decimal",
                DateTime => "System.DateTime",
                long => "long",
                _ => "int",
            };
        return constant.Value switch
        {
            null => $"public const object {name} = null;",
            DateTime date =>
                $"public static readonly System.DateTime {name} = " +
                $"new System.DateTime({date.Ticks}L);",
            _ when type == "object" =>
                $"public static readonly object {name} = " +
                $"{Literal(library, constant.Type, constant.Value)};",
            _ => $"public const {type} {name} = " +
                 $"{Literal(library, constant.Type, constant.Value)};",
        };
    }

    /// <summary>Types + every coclass wrapper of the library.</summary>
    public static string GenerateLibrary(AxTypeLibrary library)
    {
        var sb = new StringBuilder();
        sb.Append(GenerateTypes(library));
        foreach (var coclass in library.Classes)
            sb.Append(Generate(library, coclass));
        return sb.ToString();
    }

    // ---- coclass facade --------------------------------------------------

    /// <summary>Facade for one coclass (AxHost wrapper for
    /// controls, VbComObject wrapper for non-control coclasses)
    /// plus its early-bound interop interfaces
    /// (AxInteropGenerator), in one generated chunk.</summary>
    public static string Generate(AxTypeLibrary library,
        AxCoClass coclass) =>
        (coclass.IsControl
            ? GenerateControl(library, coclass)
            : GenerateComClass(library, coclass)) +
        AxInteropGenerator.Generate(library, coclass);

    public static string GenerateControl(AxTypeLibrary library,
        AxCoClass coclass) =>
        GenerateFacade(library, coclass, isControl: true);

    /// <summary>Plain COM wrapper for a non-control coclass
    /// (Dim x As New Lib.Class): creation by CLSID, typed members,
    /// events, Wrap() for dispatch results.</summary>
    public static string GenerateComClass(AxTypeLibrary library,
        AxCoClass coclass) =>
        GenerateFacade(library, coclass, isControl: false);

    private sealed record Ctx(
        AxTypeLibrary Library, AxCoClass CoClass, bool IsControl,
        string ClassName);

    private static string GenerateFacade(AxTypeLibrary library,
        AxCoClass coclass, bool isControl)
    {
        var className = isControl ? ClassNameFor(coclass)
                                  : ComClassNameFor(coclass);
        var ctx = new Ctx(library, coclass, isControl, className);
        var sb = new StringBuilder();
        sb.AppendLine($"// ActiveX wrapper for {library.Name}." +
                      $"{coclass.Name} (CLSID {coclass.Clsid:B}), " +
                      "generated from the type library.");
        sb.AppendLine($"namespace {GeneratedNamespace}");
        sb.AppendLine("{");
        var enumerable = coclass.Meths.Any(m => m.DispId == -4) &&
            !coclass.Meths.Any(m => m.Name.Equals("GetEnumerator",
                StringComparison.OrdinalIgnoreCase) && !IsPlumbing(m));
        var baseClass = isControl ? "VB7.WinForms.VbAxHost"
                                  : "VB7.WinForms.VbComObject";
        sb.AppendLine($"    public sealed class {className} : " +
                      baseClass +
                      (enumerable
                          ? ", System.Collections.IEnumerable" : ""));
        sb.AppendLine("    {");
        var eventIid = coclass.EventInterfaceId == Guid.Empty
            ? "null"
            : StrLit(coclass.EventInterfaceId.ToString("B"));
        sb.AppendLine($"        public {className}() : base(" +
                      $"{StrLit(coclass.Clsid.ToString("B"))}, " +
                      $"{StrLit(library.Name + "." + coclass.Name)}, " +
                      $"{eventIid}) {{ }}");
        if (!isControl)
        {
            sb.AppendLine($"        public {className}(object dispatch) " +
                          ": base(dispatch, " +
                          $"{StrLit(library.Name + "." + coclass.Name)}, " +
                          $"{eventIid}) {{ }}");
            sb.AppendLine($"        public static {className} Wrap(" +
                          "object? dispatch) => dispatch is null" +
                          $" ? null! : dispatch is {className} wrapped" +
                          " ? wrapped : " +
                          $"new {className}(dispatch);");
        }
        sb.AppendLine();

        var memberNames = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var constant in coclass.Consts)
        {
            var name = SanitizeIdentifier(constant.Name);
            if (name == className || !memberNames.Add(name) ||
                coclass.Props.Any(p => p.Name.Equals(constant.Name,
                    StringComparison.OrdinalIgnoreCase)) ||
                coclass.Meths.Any(m => m.Name.Equals(constant.Name,
                    StringComparison.OrdinalIgnoreCase)))
                continue;
            sb.AppendLine("        " + ConstantDeclaration(
                library, constant, name));
        }
        if (coclass.Consts.Count > 0) sb.AppendLine();

        var generated = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var property in coclass.Props)
        {
            if (isControl && ExtenderMembers.Contains(property.Name))
                continue;
            if (!generated.Add("P:" + property.Name)) continue;
            GenProperty(sb, ctx, property);
        }
        foreach (var method in coclass.Meths)
        {
            if (IsPlumbing(method)) continue;
            if (isControl && ExtenderMembers.Contains(method.Name))
                continue;
            var signature = "M:" + MethodMemberName(coclass, method) +
                "(" + string.Join(",", method.Params.Select(p =>
                    (p.Type.ByRef ? "ref " : "") +
                    ParamType(ctx, p) +
                    (p.IsParamArray ? "[]" : ""))) + ")";
            if (!generated.Add(signature)) continue;
            GenMethod(sb, ctx, method);
        }
        if (enumerable)
        {
            sb.AppendLine("        public System.Collections." +
                          "IEnumerator GetEnumerator() => " +
                          (isControl ? "GetOcxEnumerator();"
                                     : "GetComEnumerator();"));
            sb.AppendLine();
        }
        var seenEvents = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var ev in coclass.Evts)
        {
            if (!seenEvents.Add(ev.Name)) continue;
            GenEvent(sb, ctx, ev);
        }
        GenEventDispatch(sb, ctx);
        sb.AppendLine("    }");
        sb.AppendLine("}");
        return sb.ToString();
    }

    private const string EditorBrowsableNever =
        "[System.ComponentModel.EditorBrowsable(" +
        "System.ComponentModel.EditorBrowsableState.Never)]";

    private static void GenHidden(StringBuilder sb, bool hidden,
        bool restricted)
    {
        if (hidden || restricted)
            sb.AppendLine("        " + EditorBrowsableNever);
    }

    // ---- properties ----------------------------------------------------

    private static void GenProperty(StringBuilder sb, Ctx ctx,
        AxProperty property)
    {
        var name = MemberName(ctx, property.Name);
        var type = CSharpTypeFor(ctx.Library, property.Type);
        var dispid = property.DispId.ToString(
            CultureInfo.InvariantCulture);
        GenHidden(sb, property.Hidden, property.Restricted);
        if (property.IsIndexed)
        {
            var indexParams = ParameterList(ctx, property.Index);
            var indexArgs = ArgList(ctx, property.Index);
            var indexHints = HintList(property.Index);
            if (property.CanGet)
            {
                sb.AppendLine(
                    $"        public {type} get_{name}({indexParams}) =>");
                sb.AppendLine("            " + ConvertCall(ctx,
                    property.Type,
                    InvokeExpr(ctx, property.Name, dispid,
                        "PropertyGet",
                        $"new object?[] {{ {indexArgs} }}",
                        $"new int[] {{ {indexHints} }}")) + ";");
            }
            if (property.CanPut || property.CanPutRef)
            {
                var kind = property.CanPutRef && !property.CanPut
                    ? "PropertyPutRef" : "PropertyPut";
                var setterParams = ParameterList(ctx, property.Index,
                    forceRequired: true);
                sb.AppendLine(
                    $"        public void set_{name}({setterParams}, {type} value) =>");
                sb.AppendLine("            " + InvokeExpr(ctx,
                    property.Name, dispid, kind,
                    $"new object?[] {{ {indexArgs}, {PassExpr(property.Type, "value")} }}",
                    $"new int[] {{ {indexHints}, {Hint(property.Type)} }}") + ";");
                if (property.CanPut && property.CanPutRef)
                {
                    sb.AppendLine(
                        $"        public void set_{name}Ref({setterParams}, {type} value) =>");
                    sb.AppendLine("            " + InvokeExpr(ctx,
                        property.Name, dispid, "PropertyPutRef",
                        $"new object?[] {{ {indexArgs}, {PassExpr(property.Type, "value")} }}",
                        $"new int[] {{ {indexHints}, {Hint(property.Type)} }}") + ";");
                }
            }
            if (property.IsDefault && property.CanGet)
            {
                var indexerParams = string.Join(", ",
                    property.Index.Select(p =>
                        CSharpTypeFor(ctx.Library, p.Type) + " " +
                        ParamName(p.Name)));
                var callArgs = string.Join(", ",
                    property.Index.Select(p => ParamName(p.Name)));
                sb.AppendLine(
                    $"        public {type} this[{indexerParams}]");
                sb.AppendLine("        {");
                sb.AppendLine(
                    $"            get => get_{name}({callArgs});");
                if (property.CanPut || property.CanPutRef)
                    sb.AppendLine(
                        $"            set => set_{name}({callArgs}, value);");
                sb.AppendLine("        }");
            }
            sb.AppendLine();
            return;
        }

        var needsNew = ctx.IsControl && NeedsNew(property.Name);
        sb.AppendLine(
            $"        public {(needsNew ? "new " : "")}{type} {name}");
        sb.AppendLine("        {");
        if (property.CanGet)
            sb.AppendLine("            get => " + ConvertCall(ctx,
                property.Type, ctx.IsControl
                    ? $"GetOcxProperty({StrLit(property.Name)}, {dispid})"
                    : $"GetMemberByDispId({dispid})") + ";");
        if (property.CanPut || property.CanPutRef)
        {
            var kind = property.CanPutRef && !property.CanPut
                ? "PropertyPutRef" : "PropertyPut";
            sb.AppendLine("            set => " + (ctx.IsControl
                ? $"{(kind == "PropertyPutRef" ? "SetOcxPropertyRef" : "SetOcxProperty")}({StrLit(property.Name)}, {dispid}, {PassExpr(property.Type, "value")}, {Hint(property.Type)})"
                : InvokeExpr(ctx, property.Name, dispid, kind,
                    $"new object?[] {{ {PassExpr(property.Type, "value")} }}",
                    $"new int[] {{ {Hint(property.Type)} }}")) + ";");
        }
        sb.AppendLine("        }");
        if (property.CanPut && property.CanPutRef)
        {
            sb.AppendLine(
                $"        public void set_{name}Ref({type} value) =>");
            sb.AppendLine("            " + (ctx.IsControl
                ? $"SetOcxPropertyRef({StrLit(property.Name)}, {dispid}, {PassExpr(property.Type, "value")}, {Hint(property.Type)})"
                : InvokeExpr(ctx, property.Name, dispid,
                    "PropertyPutRef",
                    $"new object?[] {{ {PassExpr(property.Type, "value")} }}",
                    $"new int[] {{ {Hint(property.Type)} }}")) + ";");
        }
        sb.AppendLine();
    }

    // ---- methods ---------------------------------------------------------

    private static void GenMethod(StringBuilder sb, Ctx ctx,
        AxMethod method)
    {
        var name = MemberName(ctx,
            MethodMemberName(ctx.CoClass, method));
        var returnType = CSharpTypeFor(ctx.Library, method.ReturnType);
        var needsNew = ctx.IsControl && NeedsNew(method.Name) &&
            name == SanitizeIdentifier(method.Name);
        GenHidden(sb, method.Hidden, method.Restricted);
        sb.AppendLine(
            $"        public {(needsNew ? "new " : "")}{returnType} {name}({ParameterList(ctx, method.Params)})");
        sb.AppendLine("        {");
        var paramArray = method.Params.LastOrDefault(
            p => p.IsParamArray);
        if (paramArray is not null)
        {
            var fixedParams = method.Params.Take(
                method.Params.Count - 1).ToList();
            sb.AppendLine(
                "            var __argsList = new " +
                "System.Collections.Generic.List<object?> { " +
                ArgList(ctx, fixedParams) + " };");
            sb.AppendLine(
                $"            foreach (var __item in {ParamName(paramArray.Name)}) __argsList.Add(__item);");
            sb.AppendLine(
                "            var __args = __argsList.ToArray();");
        }
        else
        {
            sb.AppendLine(
                $"            var __args = new object?[] {{ {ArgList(ctx, method.Params)} }};");
        }
        var hints = HintList(method.Params);
        var invoke = ctx.IsControl
            ? $"InvokeOcxMethod({StrLit(method.Name)}, " +
              $"{method.DispId.ToString(CultureInfo.InvariantCulture)}, " +
              $"new int[] {{ {hints} }}, __args)"
            : InvokeExpr(ctx, method.Name,
                method.DispId.ToString(CultureInfo.InvariantCulture),
                "Method", "__args", $"new int[] {{ {hints} }}");
        if (returnType == "void")
            sb.AppendLine($"            {invoke};");
        else
            sb.AppendLine("            var __result = " +
                ConvertCall(ctx, method.ReturnType, invoke) + ";");
        for (var i = 0; i < method.Params.Count; i++)
        {
            var param = method.Params[i];
            if (!param.Type.ByRef || param.IsParamArray) continue;
            sb.AppendLine(
                $"            {ParamName(param.Name)} = " +
                ConvertCall(ctx, param.Type, $"__args[{i}]") + ";");
        }
        if (returnType != "void")
            sb.AppendLine("            return __result;");
        sb.AppendLine("        }");
        sb.AppendLine();
    }

    private static string InvokeExpr(Ctx ctx, string name,
        string dispid, string kind, string args, string hints) =>
        ctx.IsControl
            ? $"InvokeMember({StrLit(name)}, {dispid}, " +
              $"VB7.WinForms.VbAxInvokeKind.{kind}, {args}, {hints})"
            : $"InvokeMember(\"\", {dispid}, " +
              $"VB7.WinForms.VbAxInvokeKind.{kind}, {args}, {hints})";

    // ---- events ------------------------------------------------------------

    private static void GenEvent(StringBuilder sb, Ctx ctx,
        AxEvent ev)
    {
        var member = EventMemberName(ctx.CoClass, ev);
        var delegateName = SanitizeIdentifier(member) + "EventHandler";
        var parameters = string.Join(", ", ev.Params.Select(p =>
            (p.Type.ByRef ? "ref " : "") +
            CSharpTypeFor(ctx.Library, p.Type) + " " +
            ParamName(p.Name)));
        GenHidden(sb, ev.Hidden, ev.Restricted);
        sb.AppendLine(
            $"        public delegate void {delegateName}({parameters});");
        var needsNew = ctx.IsControl && NeedsNew(member);
        GenHidden(sb, ev.Hidden, ev.Restricted);
        sb.AppendLine(
            $"        public {(needsNew ? "new " : "")}event {delegateName}? {SanitizeIdentifier(member)};");
        sb.AppendLine();
    }

    private static void GenEventDispatch(StringBuilder sb, Ctx ctx)
    {
        if (ctx.CoClass.Evts.Count == 0) return;
        var overrideName = ctx.IsControl ? "OnOcxEvent" : "OnComEvent";
        sb.AppendLine(
            $"        protected override object?[]? {overrideName}(int dispid, object?[] args)");
        sb.AppendLine("        {");
        sb.AppendLine("            switch (dispid)");
        sb.AppendLine("            {");
        var seen = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var group in ctx.CoClass.Evts
                     .Where(e => seen.Add(e.Name))
                     .GroupBy(e => e.DispId))
        {
            sb.AppendLine(
                $"                case {group.Key.ToString(CultureInfo.InvariantCulture)}: // {string.Join(", ", group.Select(e => e.Name))}");
            foreach (var ev in group)
            {
                var member = SanitizeIdentifier(
                    EventMemberName(ctx.CoClass, ev));
                sb.AppendLine($"                    if ({member} is not null)");
                sb.AppendLine("                    {");
                for (var i = 0; i < ev.Params.Count; i++)
                {
                    var param = ev.Params[i];
                    sb.AppendLine(
                        $"                        var __p{i} = " +
                        ConvertCall(ctx, param.Type,
                            $"args.Length > {i} ? args[{i}] : null") +
                        ";");
                }
                var callArgs = string.Join(", ",
                    ev.Params.Select((p, i) =>
                        (p.Type.ByRef ? "ref " : "") + $"__p{i}"));
                sb.AppendLine(
                    $"                        {member}({callArgs});");
                if (ev.Params.Any(p => p.Type.ByRef))
                {
                    for (var i = 0; i < ev.Params.Count; i++)
                        if (ev.Params[i].Type.ByRef)
                            sb.AppendLine(
                                $"                        if (args.Length > {i}) args[{i}] = {PassExpr(ev.Params[i].Type, $"__p{i}")};");
                    sb.AppendLine("                        return args;");
                }
                sb.AppendLine("                    }");
            }
            sb.AppendLine("                    break;");
        }
        sb.AppendLine("            }");
        sb.AppendLine("            return null;");
        sb.AppendLine("        }");
    }

    // ---- parameter / argument shaping -------------------------------------

    /// <summary>Generated parameter type: ParamArray element,
    /// object for optional-without-default (Missing semantics) and
    /// for optional defaults C# cannot express as a constant
    /// (Date/Variant), else the resolved facade type.</summary>
    private static string ParamType(Ctx ctx, AxParameter param)
    {
        if (param.IsParamArray)
            return CSharpTypeFor(ctx.Library,
                param.Type.ElementType ?? AxType.Variant);
        if (param.Type.ByRef)
            return CSharpTypeFor(ctx.Library, param.Type);
        if (param.Optional && !param.HasDefault)
            return "object";
        if (param.Optional && param.HasDefault &&
            !IsConstDefault(ctx, param))
            return "object";
        return CSharpTypeFor(ctx.Library, param.Type);
    }

    private static bool IsConstDefault(Ctx ctx, AxParameter param)
    {
        if (param.Type.IsArray) return false;
        if (param.Type.EnumName is not null &&
            ctx.Library.FindEnum(param.Type.EnumName) is not null)
            return param.DefaultValue is not null;
        if (CSharpTypeFor(ctx.Library, param.Type) == "object")
            return param.DefaultValue is null;
        return param.DefaultValue switch
        {
            string or bool or byte or short or ushort or int or
            uint or long or float or double or decimal => true,
            null => true,
            _ => false,
        };
    }

    private static string ParameterList(Ctx ctx,
        IReadOnlyList<AxParameter> parameters,
        bool forceRequired = false)
    {
        // C# optionals must trail required parameters: an
        // optional index parameter before the setter's required
        // value (or any typelib optional before a required one)
        // renders as required typed instead of not compiling.
        var lastRequired = -1;
        for (var i = 0; i < parameters.Count; i++)
            if (!parameters[i].Optional &&
                !parameters[i].IsParamArray)
                lastRequired = i;
        return string.Join(", ", parameters.Select((p, i) =>
        {
            if (p.IsParamArray)
                return $"params {ParamType(ctx, p)}[] {ParamName(p.Name)}";
            if (p.Type.ByRef)
                return $"ref {ParamType(ctx, p)} {ParamName(p.Name)}";
            if (!p.Optional || forceRequired || i < lastRequired)
                return $"{CSharpTypeFor(ctx.Library, p.Type)} {ParamName(p.Name)}";
            return IsConstDefault(ctx, p) && p.HasDefault
                ? $"{ParamType(ctx, p)} {ParamName(p.Name)} = " +
                  Literal(ctx.Library, p.Type, p.DefaultValue)
                : $"object {ParamName(p.Name)} = null";
        }));
    }

    /// <summary>Argument expression placed in the dispatch args
    /// array: Missing substitution for omitted optional-no-default,
    /// default substitution for non-const defaults.</summary>
    private static string ArgExpr(Ctx ctx, AxParameter param)
    {
        var name = ParamName(param.Name);
        if (param.IsParamArray || param.Type.ByRef)
            return PassExpr(param.Type, name);
        if (param.Optional && !param.HasDefault)
            return $"{name} ?? VB7.WinForms.VbAxMissing.Value";
        if (param.Optional && param.HasDefault &&
            !IsConstDefault(ctx, param))
            return $"{name} ?? " +
                   Literal(ctx.Library, param.Type,
                       param.DefaultValue);
        return PassExpr(param.Type, name);
    }

    private static string ArgList(Ctx ctx,
        IReadOnlyList<AxParameter> parameters) =>
        string.Join(", ", parameters
            .Where(p => !p.IsParamArray)
            .Select(p => ArgExpr(ctx, p)));

    /// <summary>Value as handed to dispatch. Enum/array/wrapper
    /// values pass as-is: the host marshals enums to VT_I4,
    /// arrays to SAFEARRAY, and unwraps VbComObject.</summary>
    private static string PassExpr(AxType type, string expr) => expr;

    private static int Hint(AxType type)
    {
        var kind = type.IsArray
            ? (int)(type.ElementType?.Kind ?? AxVarType.Variant)
            : (int)type.Kind;
        return kind |
               (type.ByRef ? 0x4000 : 0) |
               (type.IsArray ? 0x2000 : 0);
    }

    private static string HintList(
        IReadOnlyList<AxParameter> parameters) =>
        string.Join(", ", parameters
            .Where(p => !p.IsParamArray)
            .Select(p => Hint(p.Type).ToString(
                CultureInfo.InvariantCulture)));

    /// <summary>Conversion of a boxed dispatch result to the facade
    /// type (enum cast, typed array, coclass Wrap, scalar).</summary>
    private static string ConvertCall(Ctx ctx, AxType type,
        string expr)
    {
        var resolved = CSharpTypeFor(ctx.Library, type);
        if (type.IsArray)
        {
            var element = type.ElementType ?? AxType.Variant;
            var elementType = CSharpTypeFor(ctx.Library, element);
            if (elementType == "object")
                return $"VB7.WinForms.VbAxConvert.ToObjectArray({expr})";
            return $"VB7.WinForms.VbAxConvert.ToArray<{elementType}>({expr}, __v => {ConvertCall(ctx, element, "__v")})";
        }
        if (type.EnumName is not null &&
            ctx.Library.FindEnum(type.EnumName) is not null)
            return $"({resolved})VB7.WinForms.VbAxConvert.ToInt32({expr})";
        if (resolved != type.ScalarCSharpType &&
            type.Kind is AxVarType.Dispatch or AxVarType.Unknown)
            return $"{resolved}.Wrap({expr})";
        return resolved switch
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
    }

    /// <summary>C# literal for a default/constant value in the
    /// slot's facade type (enum member name when it matches).</summary>
    public static string Literal(AxTypeLibrary library, AxType? type,
        object? value)
    {
        if (value is null)
            return type is { IsArray: true }
                ? $"System.Array.Empty<{CSharpTypeFor(library, type.ElementType ?? AxType.Variant)}>()"
                : "null";
        if (type?.EnumName is { } enumName &&
            library.FindEnum(enumName) is { } enumDef)
        {
            var intValue = Convert.ToInt32(value,
                CultureInfo.InvariantCulture);
            var member = enumDef.MemberList.FirstOrDefault(
                m => m.Value == intValue);
            return member is not null
                ? EnumTypeNameFor(library, enumName) + "." +
                  SanitizeIdentifier(member.Name)
                : $"({EnumTypeNameFor(library, enumName)})" +
                  intValue.ToString(CultureInfo.InvariantCulture);
        }
        return value switch
        {
            string text => StrLit(text),
            bool flag => flag ? "true" : "false",
            float number => number.ToString("R",
                CultureInfo.InvariantCulture) + "f",
            double number => number.ToString("R",
                CultureInfo.InvariantCulture),
            decimal number => number.ToString(
                CultureInfo.InvariantCulture) + "m",
            DateTime date =>
                $"new System.DateTime({date.Ticks}L)",
            byte or short or ushort or int =>
                Convert.ToInt32(value, CultureInfo.InvariantCulture)
                    .ToString(CultureInfo.InvariantCulture),
            uint number => number.ToString(
                CultureInfo.InvariantCulture) + "u",
            long number => number.ToString(
                CultureInfo.InvariantCulture) + "L",
            ulong number => number.ToString(
                CultureInfo.InvariantCulture) + "UL",
            _ => StrLit(value.ToString() ?? ""),
        };
    }

    // ---- names ---------------------------------------------------------------

    /// <summary>Names that already exist on Control/VbAxHost and
    /// must be hidden with `new` when the OCX redefines them.</summary>
    private static readonly HashSet<string> BaseMembers =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "Text", "Caption", "Font", "Click", "DoubleClick",
            "DblClick", "MouseDown", "MouseUp", "MouseMove",
            "KeyDown", "KeyUp", "KeyPress", "GotFocus", "LostFocus",
            "Resize", "Paint", "Refresh", "SetFocus", "Move",
            "ZOrder", "Show", "Hide", "Focus", "Dispose", "Site",
            "Cursor", "ContextMenuStrip", "BackgroundImage",
            "AllowDrop", "AutoSize", "BorderStyle",
            "CausesValidation", "RightToLeft", "Parent",
            "ClientSize", "Location", "Size", "Bounds", "Controls",
            "Handle", "IsHandleCreated", "Invoke", "BeginInvoke",
            "CreateControl", "Update", "Invalidate", "Select",
            "GetOcx", "OcxState", "ContainingControl", "EditMode",
            "Index", "OcxTypeName", "Clsid", "OcxLicenseKey",
            "AmbientUserMode", "AmbientLocaleId",
            "AmbientDisplayName", "AmbientBackColor",
            "AmbientForeColor", "AmbientFont",
            "AmbientSupportsMnemonics", "AmbientMessageReflect",
            "OcxPropertyChanged", "OcxDiagnostic", "OcxApplyFailed",
            "FreezeOcxEventScope", "SuppressOcxPropertyNotify",
            "OcxFreezeDepth", "HasOcxPropertyPages",
            "ShowPropertyPages", "GetPropertyPageClsids",
            "GetOcxProperty", "SetOcxProperty", "SetOcxPropertyRef",
            "InvokeOcxMethod", "TryGetOcxProperty",
            "TrySetOcxProperty", "EnsureOcx", "LoadOcxBlob",
            "SaveOcxBlob", "SetOcxFont", "GetOcxFont",
            "SetOcxPicture", "CallMember", "GetMember",
            "SetMember", "HasMember", "GetDispId",
            "NotifyAmbientPropertyChange", "FreezeOcxEvents",
            "GetOcxEnumerator", "OcxEventReceived", "DataBindings",
            "AccessibilityObject", "AccessibleName", "Region",
            "Margin", "Padding", "MinimumSize", "MaximumSize",
            "AutoScrollOffset", "UseWaitCursor",
        };

    private static bool NeedsNew(string name) =>
        BaseMembers.Contains(name);

    private static string MemberName(Ctx ctx, string name)
    {
        var sanitized = SanitizeIdentifier(name);
        return sanitized == ctx.ClassName
            ? sanitized + "_" : sanitized;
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
        if (sanitized.Length > 1 && char.IsUpper(sanitized[0]) &&
            char.IsLower(sanitized[1]))
            sanitized = char.ToLowerInvariant(sanitized[0]) +
                        sanitized[1..];
        return sanitized;
    }

    private static string StrLit(string value) =>
        "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"")
            .Replace("\r", "\\r").Replace("\n", "\\n") + "\"";
}
