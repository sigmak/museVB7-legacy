using System.Globalization;
using System.Text;

namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// Early-bound COM interop generation (OCX container contract,
// part A): the AxImp/TlbImp pattern Visual Studio uses, generated
// from the same AxTypeLibrary model as the typed facade.
//
// Per coclass, up to two [ComImport] IDispatch interfaces in
// VB7.ActiveX.Generated.<Library>.Interop:
//   * the default (incoming) interface, Guid = coclass
//     DefaultInterfaceId, named after DefaultInterface;
//   * the event (source) interface, Guid = EventInterfaceId,
//     named after EventInterface, methods void with [DispId] and
//     ByRef parameters kept as ref (the Cancel pattern).
// AxWrapperGenerator.Generate appends this after the facade, so
// every project that emits a wrapper also emits its interop
// contract in the same generated file. The facade keeps its
// VbAxHost late-binding dispatch path unchanged; this generator
// only adds the early-bound contract part B can cast to.
//
// Rules (deterministic: model order, first duplicate wins):
//   * Exact COM widths, NOT the facade's VB6 widening: VT_I2 is
//     short, VT_R4 float, VT_UI4 uint (OLE_COLOR), VT_BOOL bool
//     with VariantBool, VT_BSTR string/BStr, VT_CY decimal/
//     Currency, VT_DATE DateTime (OADate on the wire; there is
//     no UnmanagedType.Date, the runtime default is VT_DATE),
//     VT_VARIANT object/Struct, VT_DISPATCH object/IDispatch,
//     VT_UNKNOWN object/IUnknown, VT_ERROR int/Error,
//     VT_DECIMAL decimal (no UnmanagedType exists; the runtime
//     default is VT_DECIMAL). SAFEARRAYs are typed arrays with
//     SafeArraySubType. Enum slots use the GenerateTypes enum
//     (so GenerateTypes(library) must precede, as for facades).
//     Dispatch slots typed by another coclass/interface (Font,
//     Picture, helper objects) stay object/IDispatch with the
//     typelib name in a comment: the referenced interface may
//     belong to a coclass this project does not emit, and an
//     unresolved type would break the whole generated file.
//   * Indexed properties are get_/set_ methods (AxImp shape);
//     put+putref also gets set_<Name>Ref, putref-only is the
//     property setter (Font/Picture shape). Write-only and
//     read-only properties keep only their accessor.
//   * Optional parameters: with a typelib default C# can express
//     as a constant, a typed parameter with that literal as its
//     C# default (the compiler emits Optional +
//     DefaultParameterValue metadata; spelling [Optional] too
//     is CS1745). Without one (or a Date/record default), an
//     [Optional] object marshaled as VARIANT: pass
//     System.Type.Missing to omit it (DISP_E_PARAMNOTFOUND, the
//     IsMissing case), or a boxed value of the typelib type.
//     ByRef optionals stay typed ref (Missing cannot travel
//     through a ref). Event-interface parameters always stay
//     typed: a sink implements them, it does not omit them.
//     ParamArray is a plain SAFEARRAY parameter (no params).
//   * Extender members (AxExtender.HostMembers, controls only)
//     and plumbing (_NewEnum -4, vtable-only memids
//     >= 0x60000000) are skipped, mirroring the facade: the
//     container provides the former, the latter is not
//     dispatch-callable. Hidden/restricted members ARE emitted
//     (EditorBrowsable Never), as in the facade.
//   * An interface whose IID is Guid.Empty (model read before
//     DefaultInterfaceId existed, or no such interface) is
//     skipped with an explanatory comment rather than emitting
//     Guid.Empty, which would QueryInterface for nothing.
//   * Interface names are uniquified within the library: when
//     two coclasses share a default/event interface name, each
//     generated interface gets a _<CoClass> suffix so emitting
//     both wrappers in one file cannot duplicate a type. Always
//     resolve names through InterfaceNameFor/EventInterfaceNameFor
//     (or the Full* forms), never by guessing.
// ---------------------------------------------------------------------

public static class AxInteropGenerator
{
    private const string Rt = "System.Runtime.InteropServices.";
    private const string EditorBrowsableNever =
        "[System.ComponentModel.EditorBrowsable(" +
        "System.ComponentModel.EditorBrowsableState.Never)]";

    /// <summary>Namespace holding a library's interop interfaces:
    /// VB7.ActiveX.Generated.&lt;Library&gt;.Interop.</summary>
    public static string NamespaceFor(AxTypeLibrary library) =>
        AxWrapperGenerator.LibraryNamespaceFor(library) + ".Interop";

    /// <summary>Generated name of the default-interface interop
    /// type for this coclass in this library.</summary>
    public static string InterfaceNameFor(
        AxTypeLibrary library, AxCoClass coclass) =>
        UniqueInterfaceName(library, coclass, isEvent: false);

    /// <summary>Generated name of the event-interface interop
    /// type for this coclass in this library.</summary>
    public static string EventInterfaceNameFor(
        AxTypeLibrary library, AxCoClass coclass) =>
        UniqueInterfaceName(library, coclass, isEvent: true);

    public static string FullInterfaceNameFor(
        AxTypeLibrary library, AxCoClass coclass) =>
        NamespaceFor(library) + "." +
        InterfaceNameFor(library, coclass);

    public static string FullEventInterfaceNameFor(
        AxTypeLibrary library, AxCoClass coclass) =>
        NamespaceFor(library) + "." +
        EventInterfaceNameFor(library, coclass);

    private static string BaseInterfaceName(
        AxCoClass coclass, bool isEvent)
    {
        var declared = isEvent ? coclass.EventInterface
                               : coclass.DefaultInterface;
        if (!string.IsNullOrWhiteSpace(declared))
            return AxWrapperGenerator.SanitizeIdentifier(
                declared[(declared.LastIndexOf('.') + 1)..]);
        var coclassName =
            AxWrapperGenerator.SanitizeIdentifier(coclass.Name);
        return isEvent ? coclassName + "Events" : "I" + coclassName;
    }

    private static string UniqueInterfaceName(
        AxTypeLibrary library, AxCoClass coclass, bool isEvent)
    {
        var baseName = BaseInterfaceName(coclass, isEvent);
        // Every interface name this library could emit; a name
        // claimed by more than one (coclass, kind) pair gets a
        // per-coclass suffix on all claimants (deterministic,
        // independent of which coclasses the project uses).
        var claims = 0;
        foreach (var other in library.Classes)
        {
            if (BaseInterfaceName(other, isEvent: false).Equals(
                    baseName, StringComparison.OrdinalIgnoreCase))
                claims++;
            if (BaseInterfaceName(other, isEvent: true).Equals(
                    baseName, StringComparison.OrdinalIgnoreCase))
                claims++;
        }
        if (claims <= 1) return baseName;
        var suffix = "_" +
            AxWrapperGenerator.SanitizeIdentifier(coclass.Name) +
            (isEvent ? "Events" : "");
        return baseName + suffix;
    }

    /// <summary>Interop interfaces for one coclass (default +
    /// event), or explanatory comments when an IID is unknown.
    /// Enum-typed members reference the GenerateTypes enums.</summary>
    public static string Generate(
        AxTypeLibrary library, AxCoClass coclass)
    {
        var sb = new StringBuilder();
        sb.AppendLine($"// Early-bound COM interop for " +
                      $"{library.Name}.{coclass.Name} " +
                      $"(CLSID {coclass.Clsid:B}), generated " +
                      "from the type library (AxImp pattern).");
        var emitDefault = coclass.DefaultInterfaceId != Guid.Empty;
        var emitEvents = coclass.EventInterfaceId != Guid.Empty &&
                         coclass.Evts.Count > 0;
        if (!emitDefault)
            sb.AppendLine(
                "// Default interface skipped: its IID is not " +
                "in the model (DefaultInterfaceId is empty; " +
                "re-read the type library). The facade's " +
                "late-binding dispatch path is unaffected.");
        if (coclass.Evts.Count > 0 && !emitEvents)
            sb.AppendLine(
                "// Event interface skipped: its IID is not " +
                "in the model (EventInterfaceId is empty).");
        if (!emitDefault && !emitEvents)
            return sb.ToString();

        sb.AppendLine($"namespace {NamespaceFor(library)}");
        sb.AppendLine("{");
        if (emitDefault)
            GenDefaultInterface(sb, library, coclass);
        if (emitEvents)
            GenEventInterface(sb, library, coclass);
        sb.AppendLine("}");
        return sb.ToString();
    }

    private static void GenInterfaceHeader(StringBuilder sb,
        string name, Guid iid, string? declaredName)
    {
        if (declaredName is not null &&
            !declaredName.Equals(name, StringComparison.Ordinal))
            sb.AppendLine($"    // Type-library interface: " +
                          declaredName);
        sb.AppendLine(
            $"    [{Rt}ComImport, {Rt}Guid(\"{iid.ToString("D")
                .ToUpperInvariant()}\"), {Rt}InterfaceType(" +
            $"{Rt}ComInterfaceType.InterfaceIsIDispatch)]");
        sb.AppendLine($"    public interface {name}");
        sb.AppendLine("    {");
    }

    private static void GenDefaultInterface(StringBuilder sb,
        AxTypeLibrary library, AxCoClass coclass)
    {
        var interfaceName = InterfaceNameFor(library, coclass);
        GenInterfaceHeader(sb, interfaceName,
            coclass.DefaultInterfaceId, coclass.DefaultInterface);
        var propertyNames = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        var signatures = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var property in coclass.Props)
        {
            if (coclass.IsControl &&
                AxWrapperGenerator.IsExtenderMember(property.Name))
                continue;
            if (!property.CanGet && !property.CanPut &&
                !property.CanPutRef)
                continue;
            if (property.IsIndexed)
            {
                GenIndexedProperty(sb, library, coclass,
                    interfaceName, property, signatures);
                continue;
            }
            var name = MemberName(property.Name, interfaceName);
            if (!propertyNames.Add(name))
            {
                sb.AppendLine($"        // duplicate property " +
                              $"{property.Name} skipped " +
                              "(first definition wins)");
                continue;
            }
            GenProperty(sb, library, property, name, signatures);
        }
        foreach (var method in coclass.Meths)
        {
            if (AxWrapperGenerator.IsPlumbing(method)) continue;
            if (coclass.IsControl &&
                AxWrapperGenerator.IsExtenderMember(method.Name))
                continue;
            GenMethod(sb, library, coclass, interfaceName,
                method, propertyNames, signatures);
        }
        sb.AppendLine("    }");
        sb.AppendLine();
    }

    private static void GenEventInterface(StringBuilder sb,
        AxTypeLibrary library, AxCoClass coclass)
    {
        var interfaceName = EventInterfaceNameFor(library, coclass);
        GenInterfaceHeader(sb, interfaceName,
            coclass.EventInterfaceId, coclass.EventInterface);
        var signatures = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var ev in coclass.Evts)
        {
            if (ev.DispId >= 0x60000000) continue;
            var name = MemberName(ev.Name, interfaceName);
            var parameters = ParameterList(library, ev.Params,
                eventSink: true, forceRequired: false,
                out var signature);
            if (!signatures.Add(name + "(" + signature + ")"))
            {
                sb.AppendLine($"        // duplicate event " +
                              $"{ev.Name} skipped " +
                              "(first definition wins)");
                continue;
            }
            if (ev.Hidden || ev.Restricted)
                sb.AppendLine("        " + EditorBrowsableNever);
            sb.AppendLine($"        [{Rt}DispId({DispId(ev.DispId)})]");
            sb.AppendLine($"        void {name}({parameters});");
        }
        sb.AppendLine("    }");
        sb.AppendLine();
    }

    // ---- members ---------------------------------------------------------

    private static void GenProperty(StringBuilder sb,
        AxTypeLibrary library, AxProperty property, string name,
        HashSet<string> signatures)
    {
        var (type, marshal, note) = InteropType(library, property.Type);
        if (property.Hidden || property.Restricted)
            sb.AppendLine("        " + EditorBrowsableNever);
        if (note is not null)
            sb.AppendLine($"        // {property.Name}: {note}");
        if (property.CanPutRef && !property.CanPut)
            sb.AppendLine("        // Setter is property-putref " +
                          "(Set semantics).");
        sb.AppendLine(
            $"        [{Rt}DispId({DispId(property.DispId)})]");
        if (marshal is null)
        {
            var accessors =
                (property.CanGet ? "get; " : "") +
                (property.CanPut || property.CanPutRef
                    ? "set; " : "");
            sb.AppendLine(
                $"        {type} {name} {{ {accessors}}}");
        }
        else
        {
            sb.AppendLine($"        {type} {name}");
            sb.AppendLine("        {");
            if (property.CanGet)
            {
                sb.AppendLine(
                    $"            [return: {Rt}MarshalAs({marshal})]");
                sb.AppendLine("            get;");
            }
            if (property.CanPut || property.CanPutRef)
            {
                sb.AppendLine(
                    $"            [param: {Rt}MarshalAs({marshal})]");
                sb.AppendLine("            set;");
            }
            sb.AppendLine("        }");
        }
        if (property.CanPut && property.CanPutRef &&
            signatures.Add("set_" + name + "Ref(" + type + ")"))
        {
            // Both Let and Set exist: the property setter is the
            // put; putref gets its own method (facade naming).
            var valueName = "value";
            sb.AppendLine(
                $"        [{Rt}DispId({DispId(property.DispId)})]");
            sb.AppendLine(
                $"        void set_{name}Ref(" +
                $"{ValueParameter(type, marshal, valueName)}); " +
                "// property-putref (Set semantics)");
        }
    }

    private static void GenIndexedProperty(StringBuilder sb,
        AxTypeLibrary library, AxCoClass coclass,
        string interfaceName, AxProperty property,
        HashSet<string> signatures)
    {
        var baseName = MemberName(property.Name, interfaceName);
        var (type, marshal, note) = InteropType(library, property.Type);
        if (note is not null)
            sb.AppendLine($"        // {property.Name}: {note}");
        if (property.CanGet)
        {
            var parameters = ParameterList(library, property.Index,
                eventSink: false, forceRequired: false,
                out var signature);
            var name = "get_" + baseName;
            if (signatures.Add(name + "(" + signature + ")"))
            {
                if (property.Hidden || property.Restricted)
                    sb.AppendLine("        " + EditorBrowsableNever);
                sb.AppendLine(
                    $"        [{Rt}DispId({DispId(property.DispId)})]");
                if (marshal is not null)
                    sb.AppendLine(
                        $"        [return: {Rt}MarshalAs({marshal})]");
                sb.AppendLine(
                    $"        {type} {name}({parameters});");
            }
            else
                sb.AppendLine($"        // duplicate {name} " +
                              "skipped (first definition wins)");
        }
        if (property.CanPut || property.CanPutRef)
        {
            // Index parameters render without C# defaults: the
            // required value parameter follows them.
            var parameters = ParameterList(library, property.Index,
                eventSink: false, forceRequired: true,
                out var signature);
            var valueName = UniqueParamName("value", property.Index);
            var value = ValueParameter(type, marshal, valueName);
            var all = parameters.Length == 0
                ? value : parameters + ", " + value;
            var allSignature = signature + "," + type;
            var name = "set_" + baseName;
            if (signatures.Add(name + "(" + allSignature + ")"))
            {
                if (property.Hidden || property.Restricted)
                    sb.AppendLine("        " + EditorBrowsableNever);
                sb.AppendLine(
                    $"        [{Rt}DispId({DispId(property.DispId)})]");
                var putrefOnly = property.CanPutRef &&
                                 !property.CanPut;
                sb.AppendLine($"        void {name}({all});" +
                    (putrefOnly
                        ? " // property-putref (Set semantics)"
                        : ""));
            }
            else
                sb.AppendLine($"        // duplicate {name} " +
                              "skipped (first definition wins)");
            if (property.CanPut && property.CanPutRef)
            {
                var refName = "set_" + baseName + "Ref";
                if (signatures.Add(
                        refName + "(" + allSignature + ")"))
                {
                    sb.AppendLine(
                        $"        [{Rt}DispId({DispId(property.DispId)})]");
                    sb.AppendLine(
                        $"        void {refName}({all}); " +
                        "// property-putref (Set semantics)");
                }
            }
        }
    }

    private static void GenMethod(StringBuilder sb,
        AxTypeLibrary library, AxCoClass coclass,
        string interfaceName, AxMethod method,
        HashSet<string> propertyNames, HashSet<string> signatures)
    {
        // A method sharing a property's name (or the interface
        // name) cannot keep it in C#; DispId still drives the
        // dispatch, so the rename loses nothing on the wire.
        var name = MemberName(
            AxWrapperGenerator.MethodMemberName(coclass, method),
            interfaceName);
        if (propertyNames.Contains(name))
            name += "_Method";
        var parameters = ParameterList(library, method.Params,
            eventSink: false, forceRequired: false,
            out var signature);
        if (!signatures.Add(name + "(" + signature + ")"))
        {
            sb.AppendLine($"        // duplicate method " +
                          $"{method.Name} skipped " +
                          "(first definition wins)");
            return;
        }
        var (returnType, marshal, note) =
            InteropType(library, method.ReturnType);
        if (method.Hidden || method.Restricted)
            sb.AppendLine("        " + EditorBrowsableNever);
        if (note is not null)
            sb.AppendLine($"        // {method.Name} return: {note}");
        if (method.Params.Any(p => p.IsParamArray))
            sb.AppendLine("        // ParamArray: pass one " +
                          "SAFEARRAY argument.");
        if (method.Params.Any(IsMissingOptional))
            sb.AppendLine("        // Optional object parameter: " +
                          "pass System.Type.Missing to omit it, " +
                          "or a boxed value of the type-library " +
                          "type.");
        sb.AppendLine($"        [{Rt}DispId({DispId(method.DispId)})]");
        if (marshal is not null && returnType != "void")
            sb.AppendLine(
                $"        [return: {Rt}MarshalAs({marshal})]");
        sb.AppendLine(
            $"        {returnType} {name}({parameters});");
    }

    private static string ValueParameter(
        string type, string? marshal, string name) =>
        (marshal is null ? "" : $"[{Rt}MarshalAs({marshal})] ") +
        $"{type} {name}";

    // ---- parameters ------------------------------------------------------

    /// <summary>True for an optional parameter rendered as
    /// [Optional] object (Missing semantics): no typelib default,
    /// or a default C# cannot express as a constant.</summary>
    private static bool IsMissingOptional(AxParameter param) =>
        param.Optional && !param.Type.ByRef && !param.IsParamArray &&
        (!param.HasDefault ||
         ConstDefaultLiteral(null, param) is null);

    private static string ParameterList(AxTypeLibrary library,
        IReadOnlyList<AxParameter> parameters, bool eventSink,
        bool forceRequired, out string signature)
    {
        // A C# default is only legal when every following
        // parameter also has one.
        var canDefault = new bool[parameters.Count];
        var suffixDefaults = true;
        for (var i = parameters.Count - 1; i >= 0; i--)
        {
            var param = parameters[i];
            canDefault[i] = suffixDefaults && !eventSink &&
                !forceRequired && param.Optional &&
                !param.Type.ByRef && !param.IsParamArray &&
                param.HasDefault &&
                ConstDefaultLiteral(library, param) is not null;
            suffixDefaults = canDefault[i];
        }
        var usedNames = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        var decls = new List<string>();
        var signatureParts = new List<string>();
        for (var i = 0; i < parameters.Count; i++)
        {
            var param = parameters[i];
            var name = ParamName(param.Name);
            if (!usedNames.Add(name))
            {
                var n = 2;
                while (!usedNames.Add(name + "_" + n)) n++;
                name += "_" + n;
            }
            var (decl, sig) = ParameterDecl(library, param, name,
                eventSink, canDefault[i]);
            decls.Add(decl);
            signatureParts.Add(sig);
        }
        signature = string.Join(",", signatureParts);
        return string.Join(", ", decls);
    }

    private static (string Decl, string Signature) ParameterDecl(
        AxTypeLibrary library, AxParameter param, string name,
        bool eventSink, bool withDefault)
    {
        var type = param.Type;
        if (param.IsParamArray && !type.IsArray)
            type = type with
            {
                IsArray = true,
                ElementType = type with
                {
                    IsArray = false, ByRef = false,
                    ElementType = null,
                },
            };
        var missingOptional = !eventSink && IsMissingOptional(param);
        string csType;
        string? marshal;
        if (missingOptional)
        {
            // VARIANT slot: Type.Missing omits, a boxed typelib
            // value supplies. The declared type is named in the
            // method comment's contract, not the signature.
            csType = "object";
            marshal = Rt + "UnmanagedType.Struct";
        }
        else
        {
            (csType, marshal, _) = InteropType(library, type);
            if (csType == "void") csType = "object";
        }
        var attributes = new List<string>();
        if (marshal is not null)
            attributes.Add($"{Rt}MarshalAs({marshal})");
        // [Optional] only without a C# default: with one, the
        // compiler emits the Optional metadata itself (CS1745
        // forbids spelling both).
        if (param.Optional && !withDefault)
            attributes.Add(Rt + "Optional");
        var decl = (attributes.Count == 0
                ? ""
                : "[" + string.Join(", ", attributes) + "] ") +
            (type.ByRef && !param.IsParamArray ? "ref " : "") +
            csType + " " + name;
        if (withDefault)
            decl += " = " + ConstDefaultLiteral(library, param);
        var signature = (type.ByRef && !param.IsParamArray
            ? "ref " : "") + csType;
        return (decl, signature);
    }

    /// <summary>C# constant literal for an optional parameter's
    /// typelib default in its interop type, or null when C#
    /// cannot express it (Date, record, NaN, out-of-range): the
    /// parameter then uses Missing semantics instead.</summary>
    private static string? ConstDefaultLiteral(
        AxTypeLibrary? library, AxParameter param)
    {
        if (!param.HasDefault) return null;
        var value = param.DefaultValue;
        var type = param.Type;
        if (value is null)
            return type.IsArray ||
                   type.Kind is AxVarType.String or
                       AxVarType.Dispatch or AxVarType.Unknown or
                       AxVarType.Variant
                ? "null" : null;
        if (type.IsArray) return null;
        if (type.EnumName is not null && library is not null &&
            library.FindEnum(type.EnumName) is not null)
            return AxWrapperGenerator.Literal(library, type, value);
        var (csType, _, _) = library is null
            ? (ScalarType(type), null, null)
            : InteropType(library, type);
        switch (csType)
        {
            case "string":
                return value is string
                    ? AxWrapperGenerator.Literal(
                        library!, null, value)
                    : null;
            case "bool":
                return value is bool flag
                    ? flag ? "true" : "false" : null;
            case "float":
                if (value is float f)
                    return float.IsFinite(f)
                        ? f.ToString("R",
                            CultureInfo.InvariantCulture) + "f"
                        : null;
                if (IsIntegral(value))
                    return Convert.ToSingle(value,
                        CultureInfo.InvariantCulture)
                        .ToString("R",
                            CultureInfo.InvariantCulture) + "f";
                return null;
            case "double":
                if (value is double d)
                    return double.IsFinite(d)
                        ? d.ToString("R",
                            CultureInfo.InvariantCulture)
                        : null;
                if (value is float sf)
                    return float.IsFinite(sf)
                        ? ((double)sf).ToString("R",
                            CultureInfo.InvariantCulture)
                        : null;
                if (IsIntegral(value))
                    return Convert.ToDouble(value,
                        CultureInfo.InvariantCulture)
                        .ToString("R",
                            CultureInfo.InvariantCulture);
                return null;
            case "decimal":
                return value is decimal or int or long
                    ? Convert.ToDecimal(value,
                        CultureInfo.InvariantCulture)
                        .ToString(CultureInfo.InvariantCulture) + "m"
                    : null;
            case "byte" or "short" or "ushort" or "int" or
                 "uint" or "long" or "ulong":
                if (!IsIntegral(value)) return null;
                var signed = Convert.ToInt64(value,
                    CultureInfo.InvariantCulture);
                var (min, max) = csType switch
                {
                    "byte" => (0L, 255L),
                    "short" => (-32768L, 32767L),
                    "ushort" => (0L, 65535L),
                    "int" => ((long)int.MinValue, int.MaxValue),
                    "uint" => (0L, uint.MaxValue),
                    _ => (long.MinValue, long.MaxValue),
                };
                if (signed < min || signed > max) return null;
                return signed.ToString(
                        CultureInfo.InvariantCulture) +
                    (csType == "uint" ? "u" :
                     csType is "long" or "ulong" ? "L" : "");
            default:
                return null;
        }
    }

    private static bool IsIntegral(object value) =>
        value is byte or sbyte or short or ushort or int or uint
            or long;

    // ---- type mapping ------------------------------------------------------

    /// <summary>Interop C# type + MarshalAs argument (null when
    /// the runtime default is already the typelib type) + an
    /// explanatory note for slots degraded to object.</summary>
    private static (string Type, string? Marshal, string? Note)
        InteropType(AxTypeLibrary library, AxType type)
    {
        if (type.IsArray)
        {
            var element = type.ElementType;
            if (element is null || element.IsArray)
                return ("object[]", SafeArrayMarshal("VT_VARIANT"),
                    "SAFEARRAY element type not in the model");
            var (elementType, _, _) = InteropType(library,
                element with { ByRef = false });
            if (elementType == "void") elementType = "object";
            return (elementType + "[]",
                SafeArrayMarshal(VarEnumName(library, element)),
                null);
        }
        if (type.EnumName is not null &&
            library.FindEnum(type.EnumName) is not null)
            return (AxWrapperGenerator.EnumTypeNameFor(
                library, type.EnumName), null, null);
        var marshal = type.Kind switch
        {
            AxVarType.String => Rt + "UnmanagedType.BStr",
            AxVarType.Currency => Rt + "UnmanagedType.Currency",
            AxVarType.Boolean => Rt + "UnmanagedType.VariantBool",
            AxVarType.Dispatch => Rt + "UnmanagedType.IDispatch",
            AxVarType.Unknown => Rt + "UnmanagedType.IUnknown",
            AxVarType.Variant or AxVarType.Empty or
                AxVarType.Null => Rt + "UnmanagedType.Struct",
            AxVarType.Error => Rt + "UnmanagedType.Error",
            _ => null,
        };
        string? note = null;
        if (type.Kind is AxVarType.Dispatch or AxVarType.Unknown &&
            type.ShortTypeName is { } shortName)
            note = $"type-library type {shortName}, marshaled as " +
                   (type.Kind == AxVarType.Dispatch
                       ? "IDispatch" : "IUnknown");
        else if (type.Kind == AxVarType.Variant &&
                 type.ShortTypeName is { } recordName &&
                 library.RecordDefs.Any(r => r.Name.Equals(
                     recordName, StringComparison.OrdinalIgnoreCase)))
            note = $"record {recordName} travels as a VARIANT " +
                   "(VT_RECORD needs IRecordInfo marshaling)";
        else if (type.Kind == AxVarType.Date)
            note = "VT_DATE (OADate); DateTime marshals as " +
                   "VT_DATE by default";
        else if (type.IsColor)
            note = "OLE_COLOR";
        else if (type.EnumName is not null)
            note = $"enum {type.EnumName} has no definition in " +
                   "the model; marshaled as its integer value";
        return (ScalarType(type), marshal, note);
    }

    private static string ScalarType(AxType type) => type.Kind switch
    {
        AxVarType.Empty => "void",
        AxVarType.Short => "short",
        AxVarType.Long or AxVarType.Int or AxVarType.Error => "int",
        AxVarType.Single => "float",
        AxVarType.Double => "double",
        AxVarType.Currency or AxVarType.Decimal => "decimal",
        AxVarType.Date => "System.DateTime",
        AxVarType.String => "string",
        AxVarType.Boolean => "bool",
        AxVarType.Byte => "byte",
        AxVarType.UInt16 => "ushort",
        AxVarType.UInt32 or AxVarType.UInt => "uint",
        AxVarType.Int64 => "long",
        AxVarType.UInt64 => "ulong",
        _ => "object",
    };

    private static string SafeArrayMarshal(string varEnum) =>
        Rt + "UnmanagedType.SafeArray, SafeArraySubType = " +
        Rt + "VarEnum." + varEnum;

    private static string VarEnumName(
        AxTypeLibrary library, AxType element)
    {
        if (element.EnumName is not null &&
            library.FindEnum(element.EnumName) is not null)
            return "VT_I4";
        return element.Kind switch
        {
            AxVarType.Short => "VT_I2",
            AxVarType.Long or AxVarType.Int => "VT_I4",
            AxVarType.Single => "VT_R4",
            AxVarType.Double => "VT_R8",
            AxVarType.Currency => "VT_CY",
            AxVarType.Date => "VT_DATE",
            AxVarType.String => "VT_BSTR",
            AxVarType.Dispatch => "VT_DISPATCH",
            AxVarType.Error => "VT_ERROR",
            AxVarType.Boolean => "VT_BOOL",
            AxVarType.Unknown => "VT_UNKNOWN",
            AxVarType.Decimal => "VT_DECIMAL",
            AxVarType.Byte => "VT_UI1",
            AxVarType.UInt16 => "VT_UI2",
            AxVarType.UInt32 or AxVarType.UInt => "VT_UI4",
            AxVarType.Int64 => "VT_I8",
            AxVarType.UInt64 => "VT_UI8",
            _ => "VT_VARIANT",
        };
    }

    // ---- names ---------------------------------------------------------------

    private static string MemberName(string name, string interfaceName)
    {
        var sanitized = AxWrapperGenerator.SanitizeIdentifier(name);
        return sanitized.Equals(interfaceName,
                StringComparison.OrdinalIgnoreCase)
            ? sanitized + "_" : sanitized;
    }

    private static string ParamName(string name)
    {
        var sanitized = AxWrapperGenerator.SanitizeIdentifier(
            name.Length == 0 ? "arg" : name);
        if (sanitized.Length > 1 && char.IsUpper(sanitized[0]) &&
            char.IsLower(sanitized[1]))
            sanitized = char.ToLowerInvariant(sanitized[0]) +
                        sanitized[1..];
        return sanitized;
    }

    private static string UniqueParamName(
        string wanted, IReadOnlyList<AxParameter> index)
    {
        var taken = new HashSet<string>(
            index.Select(p => ParamName(p.Name)),
            StringComparer.OrdinalIgnoreCase);
        var name = wanted;
        var n = 2;
        while (taken.Contains(name)) name = wanted + "_" + n++;
        return name;
    }

    private static string DispId(int dispId) =>
        dispId.ToString(CultureInfo.InvariantCulture);
}
