using System.Runtime.InteropServices;

// COM interop below is Windows-only at run time; every public entry
// point guards with OperatingSystem.IsWindows() before touching it.
#pragma warning disable CA1416

namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// IN-PROCESS Windows type-library reader: fills the headless
// AxTypeLibrary model from a real .ocx/.dll/.tlb via COM ITypeLib
// APIs (LoadTypeLibEx + ITypeLib/ITypeInfo manual interop).
//
// NEVER call this directly from the IDE/vb7c: selecting the 32-bit
// Farpoint Spread 8.0 (OLEDB) OCX in the 64-bit IDE threw an
// unrecoverable ExecutionEngineException (2026-12-13) — a bad or
// mismatched-bitness OCX must not be able to take the host process
// down. The public entry point is AxTypeLibReader (TypeLibHelper
// .cs), which checks PE bitness before any COM call and always
// reads the type library in the VB7.TypeLibHelper child process
// running at the OCX's own bitness. This class is linked into that
// helper, where in-process COM is exactly right.
//
// Why in Compiler.Core and not the IDE shell: vb7c is a separate
// process and must read the type library at Make time to generate
// the wrapper and decide win-x86 vs win-x64; the IDE designer needs
// the same model for the canvas/inspector. Core is plain net10.0, so
// the P/Invoke declarations compile on Linux and are only *called*
// on Windows (guarded by OperatingSystem.IsWindows). Everything
// downstream of the model is headless-tested with fixtures; this
// reader itself can only be exercised on Windows with a real OCX
// (see WINDOWS-CHECKLIST.md).
// ---------------------------------------------------------------------

internal static class AxTypeLibReaderInProcess
{
    public static bool IsSupported => OperatingSystem.IsWindows();

    /// <summary>Read a type library from a file (.ocx/.dll/.tlb).
    /// Returns false with a user-readable error instead of throwing:
    /// a missing/unregistered/corrupt OCX is a placeholder-with-reason
    /// in the designer and a warning at Make, not a crash.</summary>
    public static bool TryRead(string path, out AxTypeLibrary? library,
        out string? error)
    {
        library = null;
        error = null;
        if (!IsSupported)
        {
            error = "type libraries can only be read on Windows";
            return false;
        }
        if (!File.Exists(path))
        {
            error = $"OCX file not found: {path}";
            return false;
        }
        try
        {
            library = Read(path);
            return true;
        }
        catch (Exception ex) when (ex is COMException or
                                       InvalidDataException or IOException)
        {
            error = ex.Message;
            return false;
        }
    }

    /// <summary>Read a registered type library by GUID + version
    /// (the VB6 Object={GUID}#2.0#0 form when the .ocx file itself
    /// cannot be located). Bitness stays Unknown (assumed 32-bit by
    /// the decision logic) unless a coclass server path is found in
    /// the registry.</summary>
    public static bool TryReadRegistered(Guid typeLibId, string? version,
        out AxTypeLibrary? library, out string? error)
    {
        library = null;
        error = null;
        if (!IsSupported)
        {
            error = "type libraries can only be read on Windows";
            return false;
        }
        var (major, minor) = ParseVersion(version);
        var hr = LoadRegTypeLib(ref typeLibId, major, minor, 0,
            out var typeLib);
        if (hr < 0 || typeLib is null)
        {
            error = $"type library {typeLibId:B} v{major}.{minor} is " +
                    $"not registered (HRESULT 0x{hr:X8}); register the " +
                    "OCX (regsvr32) or add it by file path";
            return false;
        }
        try
        {
            library = BuildModel(typeLib, path: null,
                AxBitness.Unknown);
            // Recover bitness from the first coclass server path.
            foreach (var coclass in library.Classes)
            {
                if (RegisteredServerPath(coclass.Clsid) is { } server &&
                    PeBitness.ReadFile(server) is var bitness &&
                    bitness != AxBitness.Unknown)
                {
                    library = library with { Bitness = bitness };
                    break;
                }
            }
            return true;
        }
        catch (Exception ex) when (ex is COMException or InvalidDataException)
        {
            error = ex.Message;
            return false;
        }
        finally
        {
            Marshal.ReleaseComObject(typeLib);
        }
    }

    private static (ushort Major, ushort Minor) ParseVersion(string? version)
    {
        if (version is null) return (1, 0);
        var parts = version.Split('.');
        ushort.TryParse(parts.ElementAtOrDefault(0), out var major);
        ushort.TryParse(parts.ElementAtOrDefault(1), out var minor);
        return (major == 0 ? (ushort)1 : major, minor);
    }

    private static AxTypeLibrary Read(string path)
    {
        var hr = LoadTypeLibEx(path, RegKind.None, out var typeLib);
        if (hr < 0 || typeLib is null)
            throw new InvalidDataException(
                $"cannot read type library from {path} " +
                $"(HRESULT 0x{hr:X8}); the file may not contain one " +
                "or may be corrupt");
        try
        {
            return BuildModel(typeLib, path, PeBitness.ReadFile(path));
        }
        finally
        {
            Marshal.ReleaseComObject(typeLib);
        }
    }

    private static AxTypeLibrary BuildModel(
        ITypeLib typeLib, string? path, AxBitness bitness)
    {
        var libName = Documentation(typeLib, -1) ??
                      (path is null ? "ActiveX"
                                    : Path.GetFileNameWithoutExtension(path));
        Guid libId = Guid.Empty;
        string? version = null;
        if (typeLib.GetLibAttr(out var libAttrPtr) >= 0 &&
            libAttrPtr != IntPtr.Zero)
        {
            try
            {
                var attr = Marshal.PtrToStructure<TLibAttr>(libAttrPtr);
                libId = attr.Guid;
                version = $"{attr.MajorVersion}.{attr.MinorVersion}";
            }
            finally { typeLib.ReleaseTLibAttr(libAttrPtr); }
        }

        var coclasses = new List<AxCoClass>();
        var enums = new List<AxEnum>();
        var modules = new List<AxModule>();
        var records = new List<AxRecord>();
        var diagnostics = new List<string>();
        var count = typeLib.GetTypeInfoCount();
        for (var i = 0; i < count; i++)
        {
            if (typeLib.GetTypeInfoType(i, out var kind) < 0)
                continue;
            if (typeLib.GetTypeInfo(i, out var info) < 0 || info is null)
                continue;
            try
            {
                switch (kind)
                {
                    case TypeKind.CoClass:
                        if (BuildCoClass(info, diagnostics)
                                is { } coclass)
                            coclasses.Add(coclass);
                        break;
                    case TypeKind.Enum:
                        if (ReadEnum(info) is { } enumDef)
                            enums.Add(enumDef);
                        break;
                    case TypeKind.Module:
                        if (ReadModule(info, diagnostics)
                                is { } module)
                            modules.Add(module);
                        break;
                    case TypeKind.Record:
                        if (ReadRecord(info) is { } record)
                        {
                            records.Add(record);
                            diagnostics.Add(
                                $"record (UDT) {record.Name}: " +
                                "modeled and generated as a C# " +
                                "struct; passing it to the OCX " +
                                "needs VT_RECORD/IRecordInfo " +
                                "marshaling the late-bound host " +
                                "does not do");
                        }
                        break;
                    case TypeKind.Union:
                        diagnostics.Add(
                            $"union {Documentation(info)}: not " +
                            "modeled (no VB6 equivalent); members " +
                            "typed by it degrade to Variant");
                        break;
                    // Interface/Dispatch/Alias: reached through
                    // coclasses and member types, not standalone.
                }
            }
            finally { Marshal.ReleaseComObject(info); }
        }
        return new AxTypeLibrary(libName, libId, version, path,
            bitness, coclasses, enums, modules, records,
            diagnostics);
    }

    private static TypeAttr? ReadTypeAttr(ITypeInfo info)
    {
        if (info.GetTypeAttr(out var attrPtr) < 0 ||
            attrPtr == IntPtr.Zero)
            return null;
        try { return Marshal.PtrToStructure<TypeAttr>(attrPtr); }
        finally { info.ReleaseTypeAttr(attrPtr); }
    }

    /// <summary>TKIND_ENUM: every member name + value (VAR_CONST
    /// vars whose lpvarValue holds the integer).</summary>
    private static AxEnum? ReadEnum(ITypeInfo info)
    {
        if (ReadTypeAttr(info) is not { } attr) return null;
        var members = new List<AxEnumMember>();
        for (var i = 0; i < attr.Vars; i++)
        {
            if (info.GetVarDesc(i, out var varPtr) < 0 ||
                varPtr == IntPtr.Zero)
                continue;
            try
            {
                var varDesc = Marshal.PtrToStructure<VarDesc>(varPtr);
                var names = Names(info, varDesc.MemId, 1);
                if (names.Count == 0) continue;
                var value = 0;
                if (varDesc.Union != IntPtr.Zero)
                {
                    var variant = Marshal
                        .PtrToStructure<VariantStruct>(varDesc.Union);
                    value = VariantToObject(variant) is { } boxed
                        ? Convert.ToInt32(boxed,
                            System.Globalization
                                .CultureInfo.InvariantCulture)
                        : 0;
                }
                members.Add(new AxEnumMember(names[0], value));
            }
            finally { info.ReleaseVarDesc(varPtr); }
        }
        return new AxEnum(Documentation(info) ?? "", members,
            Hidden: (attr.TypeFlags & TypeFlags.Hidden) != 0,
            Restricted: (attr.TypeFlags & TypeFlags.Restricted) != 0);
    }

    /// <summary>TKIND_MODULE: constants modeled; DLL entry-point
    /// functions named in diagnostics (VB6 Declare territory, not
    /// OCX surface).</summary>
    private static AxModule? ReadModule(ITypeInfo info,
        List<string> diagnostics)
    {
        if (ReadTypeAttr(info) is not { } attr) return null;
        var name = Documentation(info) ?? "";
        var constants = ReadConstants(info, attr, name);
        for (var i = 0; i < attr.Funcs; i++)
        {
            if (info.GetFuncDesc(i, out var funcPtr) < 0 ||
                funcPtr == IntPtr.Zero)
                continue;
            try
            {
                var func = Marshal.PtrToStructure<FuncDesc>(funcPtr);
                var names = Names(info, func.MemId, 1);
                if (names.Count > 0)
                    diagnostics.Add(
                        $"module {name} function {names[0]}: DLL " +
                        "entry point, not modeled as an OCX member " +
                        "(use a VB6 Declare)");
            }
            finally { info.ReleaseFuncDesc(funcPtr); }
        }
        return new AxModule(name, constants);
    }

    /// <summary>VAR_CONST vars of a type info as constants.</summary>
    private static List<AxConstant> ReadConstants(ITypeInfo info,
        TypeAttr attr, string ownerName)
    {
        var constants = new List<AxConstant>();
        for (var i = 0; i < attr.Vars; i++)
        {
            if (info.GetVarDesc(i, out var varPtr) < 0 ||
                varPtr == IntPtr.Zero)
                continue;
            try
            {
                var varDesc = Marshal.PtrToStructure<VarDesc>(varPtr);
                if (varDesc.VarKind != VarKindConst) continue;
                var names = Names(info, varDesc.MemId, 1);
                if (names.Count == 0) continue;
                object? value = null;
                if (varDesc.Union != IntPtr.Zero)
                    value = VariantToObject(Marshal
                        .PtrToStructure<VariantStruct>(varDesc.Union));
                constants.Add(new AxConstant(names[0], value,
                    ResolveType(info,
                        varDesc.ElemDescVar.TypeDesc), ownerName));
            }
            finally { info.ReleaseVarDesc(varPtr); }
        }
        return constants;
    }

    private const int VarKindConst = 2;

    /// <summary>TKIND_RECORD: field names + types.</summary>
    private static AxRecord? ReadRecord(ITypeInfo info)
    {
        if (ReadTypeAttr(info) is not { } attr) return null;
        var fields = new List<AxRecordField>();
        for (var i = 0; i < attr.Vars; i++)
        {
            if (info.GetVarDesc(i, out var varPtr) < 0 ||
                varPtr == IntPtr.Zero)
                continue;
            try
            {
                var varDesc = Marshal.PtrToStructure<VarDesc>(varPtr);
                var names = Names(info, varDesc.MemId, 1);
                if (names.Count == 0) continue;
                fields.Add(new AxRecordField(names[0],
                    ResolveType(info,
                        varDesc.ElemDescVar.TypeDesc)));
            }
            finally { info.ReleaseVarDesc(varPtr); }
        }
        return new AxRecord(Documentation(info) ?? "", fields);
    }

    private static AxCoClass? BuildCoClass(ITypeInfo info,
        List<string> diagnostics)
    {
        if (ReadTypeAttr(info) is not { } attr) return null;
        var name = Documentation(info) ?? attr.Guid.ToString("B");

        // ALL implemented interfaces, default first: VB6 exposes
        // the default interface, but secondary interfaces carry
        // real callable members too (full-feature rule) — merge
        // them, default-interface members winning name clashes.
        // Same for source (event) interfaces.
        var impls = new List<(ITypeInfo Info, ImplTypeFlags Flags)>();
        for (var i = 0; i < attr.ImplTypes; i++)
        {
            if (info.GetImplTypeFlags(i, out var flags) < 0) continue;
            if (info.GetRefTypeOfImplType(i, out var href) < 0) continue;
            if (info.GetRefTypeInfo(href, out var impl) < 0 ||
                impl is null)
                continue;
            var guid = TypeGuid(impl);
            if (guid == IdispatchGuid || guid == IunknownGuid)
            {
                Marshal.ReleaseComObject(impl);
                continue;
            }
            impls.Add((impl, flags));
        }
        try
        {
            var ordered = impls
                .OrderByDescending(x =>
                    (x.Flags & ImplTypeFlags.Default) != 0)
                .ToList();
            var properties = new List<AxProperty>();
            var methods = new List<AxMethod>();
            var events = new List<AxEvent>();
            var constants = new List<AxConstant>();
            string? defaultName = null;
            string? eventName = null;
            var eventId = Guid.Empty;
            var hasSource = false;
            var skippedVtable = 0;
            foreach (var (impl, flags) in ordered)
            {
                var isSource = (flags & ImplTypeFlags.Source) != 0;
                var members = ReadMembers(impl, isSource);
                skippedVtable += members.SkippedVtable;
                if (isSource)
                {
                    hasSource = true;
                    if (eventName is null)
                    {
                        eventName = Documentation(impl);
                        eventId = TypeGuid(impl);
                    }
                    foreach (var ev in members.Events)
                        if (!events.Any(e => e.Name.Equals(ev.Name,
                                StringComparison.OrdinalIgnoreCase)))
                            events.Add(ev);
                }
                else
                {
                    defaultName ??= Documentation(impl);
                    foreach (var property in members.Properties)
                        if (!properties.Any(p => p.Name.Equals(
                                property.Name,
                                StringComparison.OrdinalIgnoreCase)))
                            properties.Add(property);
                    foreach (var method in members.Methods)
                        if (!methods.Any(m => m.Name.Equals(
                                    method.Name,
                                    StringComparison
                                        .OrdinalIgnoreCase) &&
                                m.Params.Count ==
                                    method.Params.Count))
                            methods.Add(method);
                }
                foreach (var constant in members.Consts)
                    if (!constants.Any(c => c.Name.Equals(
                            constant.Name,
                            StringComparison.OrdinalIgnoreCase)))
                        constants.Add(constant);
            }
            if (skippedVtable > 0)
                diagnostics.Add(
                    $"{name}: {skippedVtable} vtable-only " +
                    "IUnknown/IDispatch entries are not " +
                    "dispatch-callable and have no facade member");
            return new AxCoClass(
                name, attr.Guid,
                ProgId: RegisteredProgId(attr.Guid),
                DefaultInterface: defaultName,
                EventInterface: eventName,
                EventInterfaceId: eventId,
                Properties: properties,
                Methods: methods,
                Events: events,
                IsControl: (attr.TypeFlags & TypeFlags.Control) != 0 ||
                           hasSource,
                Constants: constants,
                Hidden: (attr.TypeFlags & TypeFlags.Hidden) != 0,
                Restricted:
                    (attr.TypeFlags & TypeFlags.Restricted) != 0,
                PredeclaredId:
                    (attr.TypeFlags & TypeFlags.PreDeclId) != 0,
                Licensed:
                    (attr.TypeFlags & TypeFlags.Licensed) != 0);
        }
        finally
        {
            foreach (var (impl, _) in impls)
                Marshal.ReleaseComObject(impl);
        }
    }

    private sealed record Members(
        List<AxProperty> Properties,
        List<AxMethod> Methods,
        List<AxEvent> Events,
        List<AxConstant>? Constants = null,
        int SkippedVtable = 0)
    {
        public List<AxConstant> Consts => Constants ?? new();
    }

    /// <summary>Members of a dispatch interface, including inherited
    /// ones (dual interfaces derive from a custom base; IDispatch /
    /// IUnknown bases contribute nothing). The inheritance walk is
    /// bounded by a visited set of interface GUIDs plus the depth
    /// cap: a type library whose interface graph cycles (an
    /// interface implementing itself, directly or through others)
    /// must terminate, not overflow the stack — this runs on the
    /// Add Reference OK path, where a StackOverflowException
    /// killed the IDE (2026-12-13 Windows test).</summary>
    private static Members ReadMembers(
        ITypeInfo info, bool isEventInterface, int depth = 0,
        HashSet<Guid>? visitedInterfaces = null)
    {
        visitedInterfaces ??= new HashSet<Guid>();
        // Empty-GUID interfaces (some dispinterfaces) must not
        // alias each other in the visited set; the depth cap
        // still bounds cycles through them.
        var guid = TypeGuid(info);
        if (guid != Guid.Empty && !visitedInterfaces.Add(guid))
            return new Members(new(), new(), new());
        var properties = new Dictionary<string, AxProperty>(
            StringComparer.OrdinalIgnoreCase);
        var methods = new List<AxMethod>();
        var events = new List<AxEvent>();
        var constants = new List<AxConstant>();
        var skippedVtable = 0;

        if (info.GetTypeAttr(out var attrPtr) < 0 ||
            attrPtr == IntPtr.Zero)
            return new Members(new(), new(), new());
        TypeAttr attr;
        try { attr = Marshal.PtrToStructure<TypeAttr>(attrPtr); }
        finally { info.ReleaseTypeAttr(attrPtr); }

        // Base interface first so derived members override by name.
        if (depth < 8)
        {
            for (var i = 0; i < attr.ImplTypes; i++)
            {
                if (info.GetRefTypeOfImplType(i, out var href) < 0)
                    continue;
                if (info.GetRefTypeInfo(href, out var baseInfo) < 0 ||
                    baseInfo is null)
                    continue;
                try
                {
                    var baseGuid = TypeGuid(baseInfo);
                    if (baseGuid == IdispatchGuid ||
                        baseGuid == IunknownGuid)
                        continue;
                    var inherited = ReadMembers(baseInfo,
                        isEventInterface, depth + 1,
                        visitedInterfaces);
                    foreach (var property in inherited.Properties)
                        properties[property.Name] = property;
                    methods.AddRange(inherited.Methods);
                    events.AddRange(inherited.Events);
                    constants.AddRange(inherited.Consts);
                    skippedVtable += inherited.SkippedVtable;
                }
                finally { Marshal.ReleaseComObject(baseInfo); }
            }
        }

        for (var i = 0; i < attr.Funcs; i++)
        {
            if (info.GetFuncDesc(i, out var funcPtr) < 0 ||
                funcPtr == IntPtr.Zero)
                continue;
            try
            {
                var func = Marshal.PtrToStructure<FuncDesc>(funcPtr);
                // Vtable-only entries (IUnknown/IDispatch slots of
                // a dual interface, memid >= 0x60000000) are not
                // dispatch-callable; count them for diagnostics
                // instead of silently dropping. Negative standard
                // dispids (Caption -518, _NewEnum -4) are real.
                if (func.MemId >= 0x60000000)
                {
                    skippedVtable++;
                    continue;
                }
                var names = Names(info, func.MemId, func.Params + 1);
                if (names.Count == 0) continue;
                var memberName = names[0];
                var hidden = (func.FuncFlags & FuncFlags.Hidden) != 0 ||
                    (func.FuncFlags & FuncFlags.NonBrowsable) != 0;
                var restricted =
                    (func.FuncFlags & FuncFlags.Restricted) != 0;
                var (parameters, retvalType) =
                    ReadParameters(info, func, names);
                if (isEventInterface)
                {
                    events.RemoveAll(e => e.Name.Equals(memberName,
                        StringComparison.OrdinalIgnoreCase));
                    events.Add(new AxEvent(memberName, func.MemId,
                        parameters,
                        IsDefault: (func.FuncFlags &
                            FuncFlags.UiDefault) != 0,
                        Hidden: hidden,
                        Restricted: restricted));
                    continue;
                }
                switch (func.InvokeKind)
                {
                    case InvokeKind.PropertyGet:
                    case InvokeKind.PropertyPut:
                    case InvokeKind.PropertyPutRef:
                    {
                        var existing = properties.GetValueOrDefault(
                            memberName);
                        var isGet = func.InvokeKind ==
                                    InvokeKind.PropertyGet;
                        var type = isGet
                            ? ResolveType(info, func.ElemDescFunc.TypeDesc)
                            : parameters.LastOrDefault()?.Type ??
                              AxType.Variant;
                        var index = isGet
                            ? parameters
                            : parameters.Take(
                                Math.Max(0, parameters.Count - 1))
                                .ToList();
                        properties[memberName] = new AxProperty(
                            memberName, func.MemId,
                            existing?.Type ?? type,
                            CanGet: (existing?.CanGet ?? false) || isGet,
                            CanPut: (existing?.CanPut ?? false) ||
                                func.InvokeKind == InvokeKind.PropertyPut,
                            CanPutRef: (existing?.CanPutRef ?? false) ||
                                func.InvokeKind ==
                                    InvokeKind.PropertyPutRef,
                            IndexParameters: existing is { IsIndexed: true }
                                ? existing.Index : index,
                            IsDefault: func.MemId == 0,
                            Hidden: hidden &&
                                (existing?.Hidden ?? true),
                            Restricted: restricted &&
                                (existing?.Restricted ?? true),
                            Bindable: (existing?.Bindable ?? false) ||
                                (func.FuncFlags &
                                    FuncFlags.Bindable) != 0,
                            RequestEdit:
                                (existing?.RequestEdit ?? false) ||
                                (func.FuncFlags &
                                    FuncFlags.RequestEdit) != 0,
                            DefaultBind:
                                (existing?.DefaultBind ?? false) ||
                                (func.FuncFlags &
                                    FuncFlags.DefaultBind) != 0,
                            DisplayBind:
                                (existing?.DisplayBind ?? false) ||
                                (func.FuncFlags &
                                    FuncFlags.DisplayBind) != 0,
                            NonBrowsable:
                                (existing?.NonBrowsable ?? false) ||
                                (func.FuncFlags &
                                    FuncFlags.NonBrowsable) != 0);
                        break;
                    }
                    case InvokeKind.Func:
                    {
                        // _NewEnum (-4) is kept (hidden): the
                        // facade turns it into GetEnumerator.
                        // Overloads dedupe by full signature, not
                        // just arity.
                        var signature = string.Join(",", parameters
                            .Select(p => p.Type.Kind + "/" +
                                (p.Type.EnumName ??
                                 p.Type.TypeName ?? "") +
                                (p.Type.IsArray ? "[]" : "") +
                                (p.Type.ByRef ? "&" : "")));
                        methods.RemoveAll(m => m.Name.Equals(memberName,
                                StringComparison.OrdinalIgnoreCase) &&
                            string.Join(",", m.Params.Select(p =>
                                p.Type.Kind + "/" +
                                (p.Type.EnumName ??
                                 p.Type.TypeName ?? "") +
                                (p.Type.IsArray ? "[]" : "") +
                                (p.Type.ByRef ? "&" : ""))) ==
                                signature);
                        var returnType = ResolveType(info,
                            func.ElemDescFunc.TypeDesc);
                        if (returnType.Kind == AxVarType.Empty &&
                            retvalType is not null)
                            returnType = retvalType;
                        methods.Add(new AxMethod(memberName, func.MemId,
                            returnType, parameters, hidden,
                            restricted));
                        break;
                    }
                }
            }
            finally { info.ReleaseFuncDesc(funcPtr); }
        }

        // Properties declared as variables (some dispatch interfaces).
        for (var i = 0; i < attr.Vars; i++)
        {
            if (info.GetVarDesc(i, out var varPtr) < 0 ||
                varPtr == IntPtr.Zero)
                continue;
            try
            {
                var varDesc = Marshal.PtrToStructure<VarDesc>(varPtr);
                var names = Names(info, varDesc.MemId, 1);
                if (names.Count == 0) continue;
                if (varDesc.VarKind == VarKindConst)
                {
                    object? value = null;
                    if (varDesc.Union != IntPtr.Zero)
                        value = VariantToObject(Marshal
                            .PtrToStructure<VariantStruct>(
                                varDesc.Union));
                    constants.Add(new AxConstant(names[0], value,
                        ResolveType(info,
                            varDesc.ElemDescVar.TypeDesc),
                        Documentation(info)));
                    continue;
                }
                if (properties.ContainsKey(names[0])) continue;
                properties[names[0]] = new AxProperty(
                    names[0], varDesc.MemId,
                    ResolveType(info, varDesc.ElemDescVar.TypeDesc),
                    CanGet: true,
                    CanPut: (varDesc.VarFlags & VarFlags.ReadOnly) == 0,
                    IsDefault: varDesc.MemId == 0,
                    Hidden: (varDesc.VarFlags &
                        (VarFlags.Hidden |
                         VarFlags.NonBrowsable)) != 0,
                    Restricted: (varDesc.VarFlags &
                        VarFlags.Restricted) != 0,
                    Bindable: (varDesc.VarFlags &
                        VarFlags.Bindable) != 0,
                    RequestEdit: (varDesc.VarFlags &
                        VarFlags.RequestEdit) != 0,
                    DefaultBind: (varDesc.VarFlags &
                        VarFlags.DefaultBind) != 0,
                    DisplayBind: (varDesc.VarFlags &
                        VarFlags.DisplayBind) != 0,
                    NonBrowsable: (varDesc.VarFlags &
                        VarFlags.NonBrowsable) != 0);
            }
            finally { info.ReleaseVarDesc(varPtr); }
        }

        return new Members(properties.Values.ToList(), methods,
            events, constants, skippedVtable);
    }

    /// <summary>Parameters plus the [out, retval] type when the
    /// dual-interface form carries the return as a last parameter.
    /// LCID parameters are dropped (the host supplies locale);
    /// cParamsOpt == -1 marks the last parameter ParamArray.</summary>
    private static (List<AxParameter> Parameters,
        AxType? RetvalType) ReadParameters(
        ITypeInfo info, FuncDesc func, List<string> names)
    {
        var parameters = new List<AxParameter>();
        AxType? retvalType = null;
        var elemSize = Marshal.SizeOf<ElemDesc>();
        for (var i = 0; i < func.Params; i++)
        {
            var elem = Marshal.PtrToStructure<ElemDesc>(
                func.ParamElemDescs + i * elemSize);
            var type = ResolveType(info, elem.TypeDesc);
            var flags = elem.ParamDesc.ParamFlags;
            var optional = (flags & ParamFlags.Opt) != 0 ||
                           func.ParamsOpt > 0 &&
                           i >= func.Params - func.ParamsOpt;
            object? defaultValue = null;
            var hasDefault = false;
            if ((flags & ParamFlags.HasDefault) != 0 &&
                elem.ParamDesc.ParamDescEx != IntPtr.Zero)
            {
                // PARAMDESCEX: ULONG cBytes, then VARIANT at the
                // VARIANT alignment boundary (offset 4 on x86, 8 on
                // x64). Reading at +4 on x64 misaligns every field
                // and can hand PtrToStringBSTR a garbage pointer —
                // a real crash vector with default-valued params
                // (Farpoint Spread, 2026-12-13).
                var variant = Marshal.PtrToStructure<VariantStruct>(
                    elem.ParamDesc.ParamDescEx + IntPtr.Size);
                defaultValue = VariantToObject(variant);
                hasDefault = true;
            }
            if ((flags & ParamFlags.Lcid) != 0)
                continue; // host-supplied locale, not a VB6 argument
            if ((flags & ParamFlags.RetVal) != 0)
            {
                retvalType = type with { ByRef = false };
                continue;
            }
            var paramName = i + 1 < names.Count && names[i + 1].Length > 0
                ? names[i + 1] : "arg" + (i + 1);
            var isParamArray = func.ParamsOpt == -1 &&
                               i == func.Params - 1;
            if (isParamArray && !type.IsArray)
                type = type with
                {
                    IsArray = true,
                    ElementType = type.Kind == AxVarType.Variant
                        ? AxType.Variant : type,
                };
            parameters.Add(new AxParameter(paramName, type, optional,
                defaultValue, hasDefault, isParamArray));
        }
        return (parameters, retvalType);
    }

    /// <summary>TYPEDESC -> AxType, resolving pointers (ByRef),
    /// user-defined types (enum/alias/interface), and arrays.
    /// Pointer and alias hops are bounded by a BoundedChain
    /// (visited alias names + depth cap): a type library with a
    /// cyclic alias chain (alias to itself, directly or through
    /// other aliases) or a self-referential pointer chain must
    /// degrade to Variant, not recurse until StackOverflow —
    /// this runs on the Add Reference OK path (2026-12-13).</summary>
    private static AxType ResolveType(ITypeInfo info, TypeDesc desc) =>
        ResolveType(info, desc, new BoundedChain());

    private static AxType ResolveType(
        ITypeInfo info, TypeDesc desc, BoundedChain chain)
    {
        var resolved = ResolveTypeCore(info, desc, chain);
        // VT_ARRAY|VT_x form: element is the scalar itself.
        if (resolved.IsArray && resolved.ElementType is null)
            resolved = resolved with
            {
                ElementType = resolved with
                {
                    IsArray = false,
                    ByRef = false,
                    ElementType = null,
                },
            };
        return resolved;
    }

    private static AxType ResolveTypeCore(
        ITypeInfo info, TypeDesc desc, BoundedChain chain)
    {
        var vt = desc.VarType;
        var byRef = (vt & VarTypeByRef) != 0;
        var isArray = (vt & VarTypeArray) != 0;
        var baseVt = vt & ~(VarTypeByRef | VarTypeArray);
        switch (baseVt)
        {
            case 26: // VT_PTR
            {
                if (desc.Union == IntPtr.Zero) return AxType.Variant;
                // Pointer chains are finite in a well-formed type
                // library; bound them anyway (a Union that points
                // back at itself would recurse forever).
                if (!chain.TryEnter(
                        "ptr:" + desc.Union.ToInt64()))
                    return AxType.Variant;
                try
                {
                var inner = Marshal.PtrToStructure<TypeDesc>(desc.Union);
                var innerType = ResolveType(info, inner, chain);
                // Pointer to interface/object is the object itself;
                // pointer to a scalar/array is a ByRef parameter.
                var resultArray = isArray || innerType.IsArray;
                return innerType.Kind is AxVarType.Dispatch or
                           AxVarType.Unknown or AxVarType.Variant &&
                       !innerType.IsArray
                    ? innerType with { IsArray = resultArray }
                    : innerType with
                    {
                        ByRef = true,
                        IsArray = resultArray,
                    };
                }
                finally { chain.Exit(); }
            }
            case 29: // VT_USERDEFINED
            {
                if (info.GetRefTypeInfo((int)desc.Union,
                        out var refInfo) < 0 || refInfo is null)
                    return AxType.Variant;
                try
                {
                    var typeName = Documentation(refInfo);
                    if (refInfo.GetTypeAttr(out var attrPtr) >= 0 &&
                        attrPtr != IntPtr.Zero)
                    {
                        TypeAttr attr;
                        try
                        {
                            attr = Marshal.PtrToStructure<TypeAttr>(
                                attrPtr);
                        }
                        finally { refInfo.ReleaseTypeAttr(attrPtr); }
                        if (attr.TypeKind == TypeKind.Alias)
                        {
                            // Alias hop: bound it. An alias chain
                            // that cycles back to a name already on
                            // this chain (or runs past the depth
                            // cap) degrades to Variant instead of
                            // recursing until StackOverflow.
                            var key = "alias:" +
                                (typeName ?? attr.Guid.ToString());
                            if (!chain.TryEnter(key))
                                return AxType.Variant with
                                {
                                    TypeName = typeName,
                                    ByRef = byRef,
                                    IsArray = isArray,
                                };
                            try
                            {
                                var inner = ResolveType(refInfo,
                                    attr.AliasTypeDesc, chain);
                                // Alias name wins for display;
                                // EnumName/ElementType survive.
                                return inner with
                                {
                                    TypeName = typeName,
                                    ByRef = byRef || inner.ByRef,
                                    IsArray = isArray ||
                                              inner.IsArray,
                                };
                            }
                            finally { chain.Exit(); }
                        }
                        return attr.TypeKind switch
                        {
                            TypeKind.Enum => new AxType(
                                AxVarType.Long, typeName, byRef,
                                isArray, EnumName: typeName),
                            TypeKind.Record or TypeKind.Union =>
                                new AxType(AxVarType.Variant,
                                    typeName, byRef, isArray),
                            _ => new AxType(AxVarType.Dispatch,
                                typeName, byRef, isArray),
                        };
                    }
                    return new AxType(AxVarType.Dispatch, typeName,
                        byRef, isArray);
                }
                finally { Marshal.ReleaseComObject(refInfo); }
            }
            case 27: // VT_SAFEARRAY: Union -> element TYPEDESC
            {
                if (desc.Union == IntPtr.Zero ||
                    !chain.TryEnter("sa:" + desc.Union.ToInt64()))
                    return new AxType(AxVarType.Variant, null,
                        byRef, true);
                try
                {
                    var elementDesc = Marshal
                        .PtrToStructure<TypeDesc>(desc.Union);
                    var element = ResolveType(info, elementDesc,
                        chain) with { ByRef = false };
                    return element with
                    {
                        ByRef = byRef,
                        IsArray = true,
                        ElementType = element with
                        {
                            IsArray = false,
                            ElementType = null,
                        },
                    };
                }
                finally { chain.Exit(); }
            }
            case 28: // VT_CARRAY: Union -> ARRAYDESC (element first)
            {
                if (desc.Union == IntPtr.Zero ||
                    !chain.TryEnter("ca:" + desc.Union.ToInt64()))
                    return new AxType(AxVarType.Variant, null,
                        byRef, true);
                try
                {
                    var elementDesc = Marshal
                        .PtrToStructure<TypeDesc>(desc.Union);
                    var element = ResolveType(info, elementDesc,
                        chain) with { ByRef = false };
                    return element with
                    {
                        ByRef = byRef,
                        IsArray = true,
                        ElementType = element with
                        {
                            IsArray = false,
                            ElementType = null,
                        },
                    };
                }
                finally { chain.Exit(); }
            }
            case 30: // VT_LPSTR
            case 31: // VT_LPWSTR
                return new AxType(AxVarType.String, null, byRef, isArray);
            case 36: // VT_RECORD: Union is the record hreftype
            {
                string? recordName = null;
                if (info.GetRefTypeInfo((int)desc.Union,
                        out var recordInfo) >= 0 &&
                    recordInfo is not null)
                {
                    try { recordName = Documentation(recordInfo); }
                    finally
                    {
                        Marshal.ReleaseComObject(recordInfo);
                    }
                }
                return new AxType(AxVarType.Variant, recordName,
                    byRef, isArray);
            }
            default:
                return Enum.IsDefined(typeof(AxVarType), (int)baseVt)
                    ? new AxType((AxVarType)baseVt, null, byRef, isArray)
                    : AxType.Variant;
        }
    }

    private static object? VariantToObject(VariantStruct variant) =>
        variant.VarType switch
        {
            0 or 1 => null, // VT_EMPTY / VT_NULL default
            2 => variant.ShortValue,
            3 or 22 or 10 => variant.LongValue,
            4 => variant.SingleValue,
            5 => variant.DoubleValue,
            6 => variant.Int64Value / 10000m, // VT_CY
            7 => DateTime.FromOADate(variant.DoubleValue),
            11 => variant.ShortValue != 0,
            8 => variant.Pointer == IntPtr.Zero
                ? null : Marshal.PtrToStringBSTR(variant.Pointer),
            17 => variant.ByteValue,
            18 => (ushort)variant.ShortValue,
            19 or 23 => unchecked((uint)variant.LongValue),
            20 => variant.Int64Value,
            21 => unchecked((ulong)variant.Int64Value),
            _ => null,
        };

    private static string? Documentation(ITypeLib typeLib, int index)
    {
        if (typeLib.GetDocumentation(index, out var name, out _,
                out _, out _) < 0 || name == IntPtr.Zero)
            return null;
        try { return Marshal.PtrToStringBSTR(name); }
        finally { Marshal.FreeBSTR(name); }
    }

    private static string? Documentation(ITypeInfo info)
    {
        if (info.GetDocumentation(-1, out var name, out _, out _,
                out _) < 0 || name == IntPtr.Zero)
            return null;
        try { return Marshal.PtrToStringBSTR(name); }
        finally { Marshal.FreeBSTR(name); }
    }

    private static Guid TypeGuid(ITypeInfo info)
    {
        if (info.GetTypeAttr(out var attrPtr) < 0 ||
            attrPtr == IntPtr.Zero)
            return Guid.Empty;
        try { return Marshal.PtrToStructure<TypeAttr>(attrPtr).Guid; }
        finally { info.ReleaseTypeAttr(attrPtr); }
    }

    private static List<string> Names(
        ITypeInfo info, int memId, int max)
    {
        var buffer = new IntPtr[Math.Max(1, max)];
        if (info.GetNames(memId, buffer, buffer.Length,
                out var count) < 0)
            return new List<string>();
        var names = new List<string>();
        for (var i = 0; i < count && i < buffer.Length; i++)
        {
            if (buffer[i] == IntPtr.Zero) { names.Add(""); continue; }
            try { names.Add(Marshal.PtrToStringBSTR(buffer[i]) ?? ""); }
            finally { Marshal.FreeBSTR(buffer[i]); }
        }
        return names;
    }

    // ---- registry (ProgID / server path) via advapi32 -----------------
    // Microsoft.Win32.Registry is not in the plain net10.0 reference
    // pack, and Core must stay headless; two P/Invokes are enough.

    private static string? RegisteredProgId(Guid clsid) =>
        RegistryDefaultValue($@"CLSID\{clsid:B}\ProgID");

    private static string? RegisteredServerPath(Guid clsid) =>
        RegistryDefaultValue($@"CLSID\{clsid:B}\InprocServer32");

    private static string? RegistryDefaultValue(string subKey)
    {
        if (!IsSupported) return null;
        const int hkeyClassesRoot = unchecked((int)0x80000000);
        if (RegOpenKeyEx(new IntPtr(hkeyClassesRoot), subKey, 0,
                0x20019 /* KEY_READ */, out var key) != 0)
            return null;
        try
        {
            uint size = 0;
            if (RegQueryValueEx(key, null, IntPtr.Zero, out _,
                    IntPtr.Zero, ref size) != 0 || size == 0)
                return null;
            var buffer = Marshal.AllocHGlobal((int)size);
            try
            {
                if (RegQueryValueEx(key, null, IntPtr.Zero, out _,
                        buffer, ref size) != 0)
                    return null;
                return Marshal.PtrToStringUni(buffer);
            }
            finally { Marshal.FreeHGlobal(buffer); }
        }
        finally { RegCloseKey(key); }
    }

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)]
    private static extern int RegOpenKeyEx(IntPtr key, string subKey,
        int options, int access, out IntPtr result);

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)]
    private static extern int RegQueryValueEx(IntPtr key, string? name,
        IntPtr reserved, out uint type, IntPtr data, ref uint size);

    [DllImport("advapi32.dll")]
    private static extern int RegCloseKey(IntPtr key);

    // ---- COM interop ---------------------------------------------------

    private static readonly Guid IdispatchGuid =
        new("00020400-0000-0000-C000-000000000046");
    private static readonly Guid IunknownGuid =
        new("00000000-0000-0000-C000-000000000046");

    private const ushort VarTypeArray = 0x2000;
    private const ushort VarTypeByRef = 0x4000;

    private enum RegKind { None = 2 }

    private enum TypeKind
    {
        Enum = 0, Record = 1, Module = 2, Interface = 3,
        Dispatch = 4, CoClass = 5, Alias = 6, Union = 7,
    }

    [Flags]
    private enum TypeFlags
    {
        AppObject = 0x1, CanCreate = 0x2, Licensed = 0x4,
        PreDeclId = 0x8, Hidden = 0x10, Control = 0x20,
        Dual = 0x40, NonExtensible = 0x80, OleAutomation = 0x100,
        Restricted = 0x200, Aggregatable = 0x400,
        Replaceable = 0x800, Dispatchable = 0x1000,
        ReverseBind = 0x2000, Proxy = 0x4000,
    }

    [Flags]
    private enum ImplTypeFlags
    {
        Default = 0x1, Source = 0x2, Restricted = 0x4,
        DefaultVTable = 0x8,
    }

    private enum InvokeKind
    {
        Func = 1, PropertyGet = 2, PropertyPut = 4,
        PropertyPutRef = 8,
    }

    [Flags]
    private enum FuncFlags
    {
        Restricted = 0x1, Source = 0x2, Bindable = 0x4,
        RequestEdit = 0x8, DisplayBind = 0x10, DefaultBind = 0x20,
        Hidden = 0x40, UsesGetLastError = 0x80,
        DefaultColElem = 0x100, UiDefault = 0x200,
        NonBrowsable = 0x400, Replaceable = 0x800,
        ImmediateBind = 0x1000,
    }

    [Flags]
    private enum ParamFlags
    {
        In = 0x1, Out = 0x2, Lcid = 0x4, RetVal = 0x8,
        Opt = 0x10, HasDefault = 0x20,
    }

    [Flags]
    private enum VarFlags
    {
        ReadOnly = 0x1, Source = 0x2, Bindable = 0x4,
        RequestEdit = 0x8, DisplayBind = 0x10, DefaultBind = 0x20,
        Hidden = 0x40, Restricted = 0x80, DefaultColElem = 0x100,
        UiDefault = 0x200, NonBrowsable = 0x400,
        Replaceable = 0x800, ImmediateBind = 0x1000,
    }

    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode)]
    private static extern int LoadTypeLibEx(string file, RegKind regKind,
        [MarshalAs(UnmanagedType.Interface)] out ITypeLib? typeLib);

    [DllImport("oleaut32.dll")]
    private static extern int LoadRegTypeLib(ref Guid guid,
        ushort major, ushort minor, int lcid,
        [MarshalAs(UnmanagedType.Interface)] out ITypeLib? typeLib);

    [ComImport]
    [Guid("00020402-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ITypeLib
    {
        [PreserveSig] int GetTypeInfoCount();
        [PreserveSig] int GetTypeInfo(int index,
            [MarshalAs(UnmanagedType.Interface)] out ITypeInfo? info);
        [PreserveSig] int GetTypeInfoType(int index, out TypeKind kind);
        [PreserveSig] int GetTypeInfoOfGuid(ref Guid guid,
            [MarshalAs(UnmanagedType.Interface)] out ITypeInfo? info);
        [PreserveSig] int GetLibAttr(out IntPtr attr);
        [PreserveSig] int GetTypeComp(out IntPtr comp);
        [PreserveSig] int GetDocumentation(int index, out IntPtr name,
            out IntPtr doc, out int helpContext, out IntPtr helpFile);
        [PreserveSig] int IsName(IntPtr name, uint hash, out int found);
        [PreserveSig] int FindName(IntPtr name, uint hash,
            IntPtr infos, IntPtr memIds, ref ushort found);
        [PreserveSig] void ReleaseTLibAttr(IntPtr attr);
    }

    [ComImport]
    [Guid("00020401-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ITypeInfo
    {
        [PreserveSig] int GetTypeAttr(out IntPtr attr);
        [PreserveSig] int GetTypeComp(out IntPtr comp);
        [PreserveSig] int GetFuncDesc(int index, out IntPtr desc);
        [PreserveSig] int GetVarDesc(int index, out IntPtr desc);
        [PreserveSig] int GetNames(int memId,
            [Out] IntPtr[] names, int maxNames, out int count);
        [PreserveSig] int GetRefTypeOfImplType(int index, out int href);
        [PreserveSig] int GetImplTypeFlags(int index,
            out ImplTypeFlags flags);
        [PreserveSig] int GetIDsOfNames(IntPtr names, int count,
            IntPtr memIds);
        [PreserveSig] int Invoke(IntPtr instance, int memId,
            ushort flags, IntPtr parameters, IntPtr result,
            IntPtr exception, IntPtr argError);
        [PreserveSig] int GetDocumentation(int memId, out IntPtr name,
            out IntPtr doc, out int helpContext, out IntPtr helpFile);
        [PreserveSig] int GetDllEntry(int memId, InvokeKind kind,
            out IntPtr dll, out IntPtr name, out ushort ordinal);
        [PreserveSig] int GetRefTypeInfo(int href,
            [MarshalAs(UnmanagedType.Interface)] out ITypeInfo? info);
        [PreserveSig] int AddressOfMember(int memId, InvokeKind kind,
            out IntPtr address);
        [PreserveSig] int CreateInstance(IntPtr outer, ref Guid iid,
            out IntPtr instance);
        [PreserveSig] int GetMops(int memId, out IntPtr mops);
        [PreserveSig] int GetContainingTypeLib(
            [MarshalAs(UnmanagedType.Interface)] out ITypeLib? lib,
            out int index);
        [PreserveSig] void ReleaseTypeAttr(IntPtr attr);
        [PreserveSig] void ReleaseFuncDesc(IntPtr desc);
        [PreserveSig] void ReleaseVarDesc(IntPtr desc);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct TLibAttr
    {
        public Guid Guid;
        public int Lcid;
        public int SysKind;
        public ushort MajorVersion;
        public ushort MinorVersion;
        public ushort LibFlags;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct TypeDesc
    {
        public IntPtr Union;   // lptdesc / hreftype
        public ushort VarType;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct IdlDesc
    {
        public IntPtr Reserved;
        public ushort IdlFlags;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct TypeAttr
    {
        public Guid Guid;
        public int Lcid;
        public int Reserved;
        public int MemIdConstructor;
        public int MemIdDestructor;
        public IntPtr Schema;
        public int SizeInstance;
        public TypeKind TypeKind;
        public ushort Funcs;
        public ushort Vars;
        public ushort ImplTypes;
        public ushort SizeVft;
        public ushort Alignment;
        public ushort TypeFlagsValue;
        public ushort MajorVersion;
        public ushort MinorVersion;
        public TypeDesc AliasTypeDesc;
        public IdlDesc IdlDesc;

        public TypeFlags TypeFlags => (TypeFlags)TypeFlagsValue;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct ParamDesc
    {
        public IntPtr ParamDescEx;
        public ParamFlags ParamFlags;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct ElemDesc
    {
        public TypeDesc TypeDesc;
        public ParamDesc ParamDesc;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct FuncDesc
    {
        public int MemId;
        public IntPtr Scodes;
        public IntPtr ParamElemDescs;
        public int FuncKind;
        public InvokeKind InvokeKind;
        public int CallConv;
        public short Params;
        public short ParamsOpt;
        public short VftOffset;
        public short ScodesCount;
        public ElemDesc ElemDescFunc;
        public FuncFlags FuncFlags;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct VarDesc
    {
        public int MemId;
        public IntPtr Schema;
        public IntPtr Union;   // oInst / lpvarValue
        public ElemDesc ElemDescVar;
        public VarFlags VarFlags;
        public int VarKind;
    }

    [StructLayout(LayoutKind.Explicit, Size = 16)]
    private struct VariantStruct
    {
        [FieldOffset(0)] public ushort VarType;
        [FieldOffset(8)] public short ShortValue;
        [FieldOffset(8)] public int LongValue;
        [FieldOffset(8)] public float SingleValue;
        [FieldOffset(8)] public double DoubleValue;
        [FieldOffset(8)] public byte ByteValue;
        [FieldOffset(8)] public long Int64Value;
        [FieldOffset(8)] public IntPtr Pointer;
    }
}
