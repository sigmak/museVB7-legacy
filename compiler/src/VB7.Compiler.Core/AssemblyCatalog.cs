using System.Collections.Immutable;
using System.Reflection;
using System.Reflection.Metadata;
using System.Reflection.PortableExecutable;

namespace VB7.Compiler;

// ---------------------------------------------------------------------
// Assembly catalog (external references, 2026-12-13): read a .NET
// assembly's public types from metadata only (PEReader /
// MetadataReader) — the assembly is never loaded into the compiler
// or IDE process for cataloging, so a WinForms control assembly can
// be cataloged on Linux and a broken/hostile dll cannot run code
// just by being browsed. The designer canvas loads the assembly in
// an isolated AssemblyLoadContext only to render a placed control;
// the compiled program references it normally.
//
// Control detection walks the base-type chain through metadata,
// resolving sibling .dll files next to the cataloged assembly, until
// it reaches a System.Windows.Forms / System.ComponentModel base.
// ---------------------------------------------------------------------

/// <summary>One public type of a cataloged assembly.</summary>
public sealed record AssemblyTypeInfo(
    string FullName,
    string Name,
    string Namespace,
    bool IsAbstract,
    bool IsInterface,
    bool IsEnum,
    bool IsControl,
    bool IsComponent,
    bool HasParameterlessConstructor,
    string? BaseTypeName,
    IReadOnlyList<CustomPropertyInfo> Properties,
    IReadOnlyList<string> Events)
{
    /// <summary>Can be placed from the toolbox: concrete WinForms
    /// control/component with a parameterless constructor.</summary>
    public bool IsDesignable =>
        (IsControl || IsComponent) && !IsAbstract && !IsInterface &&
        HasParameterlessConstructor;
}

/// <summary>Metadata catalog of one .NET assembly file.</summary>
public sealed record AssemblyCatalogInfo(
    string Path,
    string AssemblyName,
    string Version,
    IReadOnlyList<AssemblyTypeInfo> Types)
{
    public IReadOnlyList<AssemblyTypeInfo> ControlTypes =>
        Types.Where(t => t.IsDesignable).ToList();

    public AssemblyTypeInfo? FindType(string fullName) =>
        Types.FirstOrDefault(t =>
            t.FullName.Equals(fullName, StringComparison.OrdinalIgnoreCase));

    /// <summary>Designer/compiler descriptor for one control type.</summary>
    public CustomControlInfo? ToCustomControlInfo(string fullTypeName) =>
        FindType(fullTypeName) is { } type
            ? new CustomControlInfo(AssemblyName, type.FullName,
                type.IsControl, type.Properties, type.Events, Path)
            : null;
}

public static class AssemblyCatalog
{
    /// <summary>
    /// Read the catalog of a .NET assembly. Throws
    /// InvalidDataException with a clear message for a native
    /// dll/ocx or a corrupt file (the Add Reference dialog shows it;
    /// COM/OCX files belong on the COM tab).
    /// </summary>
    public static AssemblyCatalogInfo Read(string path)
    {
        var fullPath = System.IO.Path.GetFullPath(path);
        var cache = new Dictionary<string, RawAssembly>(
            StringComparer.OrdinalIgnoreCase);
        var raw = ReadRaw(fullPath, cache)
            ?? throw new InvalidDataException(
                $"'{System.IO.Path.GetFileName(fullPath)}' is not a .NET " +
                "assembly (no CLI metadata). Native DLL/OCX files are " +
                "added as COM/OCX references instead.");
        var types = raw.Types.Values
            .Where(t => t.IsPublic && !t.IsNested && !t.IsGeneric)
            .OrderBy(t => t.FullName, StringComparer.OrdinalIgnoreCase)
            .Select(t => Resolve(raw, t, cache))
            .ToList();
        return new AssemblyCatalogInfo(fullPath, raw.Name, raw.Version, types);
    }

    // ---- raw metadata ---------------------------------------------------

    private sealed class RawType
    {
        public required string FullName;
        public required string Name;
        public required string Namespace;
        public bool IsPublic;
        public bool IsNested;
        public bool IsGeneric;
        public bool IsAbstract;
        public bool IsInterface;
        public bool IsEnum;
        public bool HasParameterlessConstructor;
        public string? BaseFullName;
        public string? BaseScopeAssembly; // null = same assembly
        public List<CustomPropertyInfo> Properties = new();
        public List<string> Events = new();
        public string[]? EnumFields;
    }

    private sealed class RawAssembly
    {
        public required string Path;
        public required string Name;
        public required string Version;
        public Dictionary<string, RawType> Types =
            new(StringComparer.OrdinalIgnoreCase);
    }

    private static RawAssembly? ReadRaw(string path,
        Dictionary<string, RawAssembly> cache)
    {
        if (cache.TryGetValue(path, out var cached)) return cached;
        RawAssembly? result = null;
        try
        {
            using var stream = File.OpenRead(path);
            using var pe = new PEReader(stream);
            if (!pe.HasMetadata) return null;
            var reader = pe.GetMetadataReader();
            if (!reader.IsAssembly) return null;
            var definition = reader.GetAssemblyDefinition();
            result = new RawAssembly
            {
                Path = path,
                Name = reader.GetString(definition.Name),
                Version = definition.Version.ToString(),
            };
            cache[path] = result; // before recursion: cycle-safe
            foreach (var handle in reader.TypeDefinitions)
            {
                var type = ReadType(reader, handle);
                if (type is not null) result.Types[type.FullName] = type;
            }
        }
        catch (Exception ex) when (ex is BadImageFormatException or
                                   IOException or UnauthorizedAccessException)
        {
            return null;
        }
        return result;
    }

    private static RawType? ReadType(MetadataReader reader,
        TypeDefinitionHandle handle)
    {
        var def = reader.GetTypeDefinition(handle);
        var name = reader.GetString(def.Name);
        if (name == "<Module>") return null;
        var ns = reader.GetString(def.Namespace);
        var (baseFull, baseScope) = BaseType(reader, def.BaseType);
        var type = new RawType
        {
            Name = name,
            Namespace = ns,
            FullName = ns.Length > 0 ? ns + "." + name : name,
            IsPublic = (def.Attributes & TypeAttributes.VisibilityMask) ==
                       TypeAttributes.Public,
            IsNested = def.IsNested,
            IsGeneric = def.GetGenericParameters().Count > 0,
            IsAbstract = (def.Attributes & TypeAttributes.Abstract) != 0,
            IsInterface = (def.Attributes & TypeAttributes.Interface) != 0,
            IsEnum = baseFull == "System.Enum",
            BaseFullName = baseFull,
            BaseScopeAssembly = baseScope,
            HasParameterlessConstructor = true, // until a ctor says no
        };

        var sawConstructor = false;
        var hasParameterless = false;
        foreach (var methodHandle in def.GetMethods())
        {
            var method = reader.GetMethodDefinition(methodHandle);
            if (reader.GetString(method.Name) != ".ctor") continue;
            sawConstructor = true;
            if ((method.Attributes & MethodAttributes.MemberAccessMask) !=
                MethodAttributes.Public) continue;
            var signature = method.DecodeSignature(
                SignatureTypeProvider.Instance, null);
            if (signature.ParameterTypes.Length == 0)
                hasParameterless = true;
        }
        // No declared constructor = implicit public parameterless.
        type.HasParameterlessConstructor = !sawConstructor || hasParameterless;

        foreach (var propertyHandle in def.GetProperties())
        {
            var property = reader.GetPropertyDefinition(propertyHandle);
            var accessors = property.GetAccessors();
            string? typeName = null;
            var canWrite = false;
            var isPublic = false;
            var isStatic = false;
            if (!accessors.Getter.IsNil)
            {
                var getter = reader.GetMethodDefinition(accessors.Getter);
                isPublic = (getter.Attributes &
                    MethodAttributes.MemberAccessMask) ==
                    MethodAttributes.Public;
                isStatic = (getter.Attributes &
                    MethodAttributes.Static) != 0;
                typeName = getter.DecodeSignature(
                    SignatureTypeProvider.Instance, null).ReturnType;
            }
            if (!accessors.Setter.IsNil)
            {
                var setter = reader.GetMethodDefinition(accessors.Setter);
                var setterPublic = (setter.Attributes &
                    MethodAttributes.MemberAccessMask) ==
                    MethodAttributes.Public;
                canWrite = setterPublic;
                isPublic = isPublic || setterPublic;
                isStatic = isStatic ||
                    (setter.Attributes & MethodAttributes.Static) != 0;
                typeName ??= setter.DecodeSignature(
                    SignatureTypeProvider.Instance, null)
                    .ParameterTypes.FirstOrDefault();
            }
            if (!isPublic || isStatic || typeName is null) continue;
            // Indexers (Item[...]) are not designable properties.
            var propertyName = reader.GetString(property.Name);
            if (propertyName == "Item") continue;
            type.Properties.Add(new CustomPropertyInfo(
                propertyName, typeName, canWrite));
        }

        foreach (var eventHandle in def.GetEvents())
        {
            var ev = reader.GetEventDefinition(eventHandle);
            var add = ev.GetAccessors().Adder;
            if (add.IsNil) continue;
            var adder = reader.GetMethodDefinition(add);
            if ((adder.Attributes & MethodAttributes.MemberAccessMask) !=
                MethodAttributes.Public ||
                (adder.Attributes & MethodAttributes.Static) != 0)
                continue;
            type.Events.Add(reader.GetString(ev.Name));
        }

        if (type.IsEnum)
        {
            type.EnumFields = def.GetFields()
                .Select(f => reader.GetFieldDefinition(f))
                .Where(f => (f.Attributes & FieldAttributes.Literal) != 0)
                .Select(f => reader.GetString(f.Name))
                .ToArray();
        }
        return type;
    }

    private static (string? FullName, string? ScopeAssembly) BaseType(
        MetadataReader reader, EntityHandle handle)
    {
        switch (handle.Kind)
        {
            case HandleKind.TypeDefinition:
            {
                var def = reader.GetTypeDefinition(
                    (TypeDefinitionHandle)handle);
                var ns = reader.GetString(def.Namespace);
                var name = reader.GetString(def.Name);
                return (ns.Length > 0 ? ns + "." + name : name, null);
            }
            case HandleKind.TypeReference:
            {
                var reference = reader.GetTypeReference(
                    (TypeReferenceHandle)handle);
                var ns = reader.GetString(reference.Namespace);
                var name = reader.GetString(reference.Name);
                string? scope = null;
                if (reference.ResolutionScope.Kind ==
                    HandleKind.AssemblyReference)
                    scope = reader.GetString(reader.GetAssemblyReference(
                        (AssemblyReferenceHandle)reference.ResolutionScope)
                        .Name);
                return (ns.Length > 0 ? ns + "." + name : name, scope);
            }
            case HandleKind.TypeSpecification:
            {
                // Generic base, e.g. MyControl<T>: decode to the
                // generic definition name.
                var spec = reader.GetTypeSpecification(
                    (TypeSpecificationHandle)handle);
                var decoded = spec.DecodeSignature(
                    SignatureTypeProvider.Instance, null);
                var bracket = decoded.IndexOf('[');
                return (bracket > 0 ? decoded[..bracket] : decoded, null);
            }
            default:
                return (null, null);
        }
    }

    // ---- resolution: control/component + inherited members --------------

    private static readonly HashSet<string> ComponentBaseNames =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "Component", "CommonDialog", "FileDialog", "ColorDialog",
            "FontDialog", "FolderBrowserDialog", "OpenFileDialog",
            "SaveFileDialog", "Timer", "NotifyIcon", "ToolTip",
            "ImageList", "ErrorProvider", "HelpProvider",
            "BackgroundWorker", "PrintDocument", "PageSetupDialog",
            "PrintDialog", "PrintPreviewDialog", "ContextMenuStrip",
        };

    // Properties/events every WinForms control inherits; shown in the
    // inspector for custom controls without loading WinForms.
    private static readonly CustomPropertyInfo[] WinFormsControlProperties =
    {
        new("Text", "System.String", true),
        new("Enabled", "System.Boolean", true),
        new("Visible", "System.Boolean", true),
        new("TabIndex", "System.Int32", true),
        new("TabStop", "System.Boolean", true),
        new("BackColor", "System.Drawing.Color", true),
        new("ForeColor", "System.Drawing.Color", true),
        new("Dock", "System.Windows.Forms.DockStyle", true,
            new[] { "None", "Top", "Bottom", "Left", "Right", "Fill" }),
        new("Tag", "System.Object", true),
    };

    private static readonly string[] WinFormsControlEvents =
    {
        "Click", "DoubleClick", "MouseDown", "MouseUp", "MouseMove",
        "KeyDown", "KeyUp", "KeyPress", "GotFocus", "LostFocus",
        "Resize", "Paint", "TextChanged", "EnabledChanged",
        "VisibleChanged",
    };

    private static AssemblyTypeInfo Resolve(RawAssembly assembly,
        RawType type, Dictionary<string, RawAssembly> cache)
    {
        var isControl = false;
        var isComponent = false;
        var properties = new List<CustomPropertyInfo>();
        var events = new List<string>();
        var seenProps = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var seenEvents = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void AddMembers(RawType raw)
        {
            foreach (var property in raw.Properties)
                if (seenProps.Add(property.Name))
                    properties.Add(WithEnumChoices(assembly, property, cache));
            foreach (var ev in raw.Events)
                if (seenEvents.Add(ev)) events.Add(ev);
        }

        // Walk the base chain: own assembly, then sibling dlls, until
        // a framework base decides control/component.
        var currentAssembly = assembly;
        var current = type;
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // Bounded by construction: visited-set cycle break plus a
        // hard iteration cap, so a base chain cycling through
        // sibling assemblies (or a pathologically deep chain in a
        // browsed DLL) terminates instead of overflowing the
        // stack on the Add Reference OK path (2026-12-13).
        for (var step = 0; step < 256; step++)
        {
            AddMembers(current);
            if (!visited.Add(currentAssembly.Name + "|" + current.FullName))
                break;
            if (current.BaseFullName is not { } baseFull) break;

            if (current.BaseScopeAssembly is null &&
                currentAssembly.Types.TryGetValue(baseFull, out var localBase))
            {
                current = localBase;
                continue;
            }

            // External base: try a sibling dll first (custom base
            // class in another referenced assembly).
            RawAssembly? sibling = null;
            if (current.BaseScopeAssembly is { } scopeName)
            {
                var dir = System.IO.Path.GetDirectoryName(
                    currentAssembly.Path)!;
                var candidate = System.IO.Path.Combine(dir, scopeName + ".dll");
                if (File.Exists(candidate))
                    sibling = ReadRaw(candidate, cache);
            }
            if (sibling is not null &&
                sibling.Types.TryGetValue(baseFull, out var siblingBase))
            {
                currentAssembly = sibling;
                current = siblingBase;
                continue;
            }

            // Framework base decides.
            var baseName = baseFull[(baseFull.LastIndexOf('.') + 1)..];
            if (baseFull == "System.ComponentModel.Component" ||
                ComponentBaseNames.Contains(baseName) &&
                baseFull.StartsWith("System.Windows.Forms.",
                    StringComparison.Ordinal))
            {
                isComponent = true;
            }
            else if (baseFull.StartsWith("System.Windows.Forms.",
                         StringComparison.Ordinal))
            {
                isControl = true;
            }
            break;
        }

        if (isControl)
        {
            foreach (var property in WinFormsControlProperties)
                if (seenProps.Add(property.Name)) properties.Add(property);
            foreach (var ev in WinFormsControlEvents)
                if (seenEvents.Add(ev)) events.Add(ev);
        }

        return new AssemblyTypeInfo(
            type.FullName, type.Name, type.Namespace,
            type.IsAbstract, type.IsInterface, type.IsEnum,
            isControl, isComponent, type.HasParameterlessConstructor,
            type.BaseFullName, properties, events);
    }

    private static CustomPropertyInfo WithEnumChoices(
        RawAssembly assembly, CustomPropertyInfo property,
        Dictionary<string, RawAssembly> cache)
    {
        // Enum property whose enum type lives in the same assembly:
        // expose the member names as inspector choices.
        if (assembly.Types.TryGetValue(property.TypeName, out var enumType) &&
            enumType is { IsEnum: true, EnumFields: { } fields })
            return property with { EnumChoices = fields };
        return property;
    }

    /// <summary>Signature decoder producing full type names.</summary>
    private sealed class SignatureTypeProvider
        : ISignatureTypeProvider<string, object?>
    {
        public static readonly SignatureTypeProvider Instance = new();

        public string GetPrimitiveType(PrimitiveTypeCode typeCode) =>
            typeCode switch
            {
                PrimitiveTypeCode.Boolean => "System.Boolean",
                PrimitiveTypeCode.Char => "System.Char",
                PrimitiveTypeCode.SByte => "System.SByte",
                PrimitiveTypeCode.Byte => "System.Byte",
                PrimitiveTypeCode.Int16 => "System.Int16",
                PrimitiveTypeCode.UInt16 => "System.UInt16",
                PrimitiveTypeCode.Int32 => "System.Int32",
                PrimitiveTypeCode.UInt32 => "System.UInt32",
                PrimitiveTypeCode.Int64 => "System.Int64",
                PrimitiveTypeCode.UInt64 => "System.UInt64",
                PrimitiveTypeCode.Single => "System.Single",
                PrimitiveTypeCode.Double => "System.Double",
                PrimitiveTypeCode.String => "System.String",
                PrimitiveTypeCode.Object => "System.Object",
                PrimitiveTypeCode.Void => "System.Void",
                PrimitiveTypeCode.IntPtr => "System.IntPtr",
                PrimitiveTypeCode.UIntPtr => "System.UIntPtr",
                PrimitiveTypeCode.TypedReference => "System.TypedReference",
                _ => "System.Object",
            };

        public string GetTypeFromDefinition(MetadataReader reader,
            TypeDefinitionHandle handle, byte rawTypeKind)
        {
            var def = reader.GetTypeDefinition(handle);
            var ns = reader.GetString(def.Namespace);
            var name = reader.GetString(def.Name);
            return ns.Length > 0 ? ns + "." + name : name;
        }

        public string GetTypeFromReference(MetadataReader reader,
            TypeReferenceHandle handle, byte rawTypeKind)
        {
            var reference = reader.GetTypeReference(handle);
            var ns = reader.GetString(reference.Namespace);
            var name = reader.GetString(reference.Name);
            return ns.Length > 0 ? ns + "." + name : name;
        }

        // Depth guard for specification decoding: a crafted or
        // corrupt signature blob nesting type specifications
        // without bound must fail as InvalidDataException (the
        // dialog shows it; CatalogFor treats it as not-a-.NET-
        // assembly), not recurse until StackOverflow.
        [ThreadStatic] private static int _specDepth;

        public string GetTypeFromSpecification(MetadataReader reader,
            object? genericContext, TypeSpecificationHandle handle,
            byte rawTypeKind)
        {
            if (_specDepth >= 64)
                throw new InvalidDataException(
                    "type signature nested too deeply");
            _specDepth++;
            try
            {
                return reader.GetTypeSpecification(handle)
                    .DecodeSignature(this, genericContext);
            }
            finally { _specDepth--; }
        }

        public string GetSZArrayType(string elementType) => elementType + "[]";
        public string GetArrayType(string elementType, ArrayShape shape) =>
            elementType + "[]";
        public string GetByReferenceType(string elementType) => elementType;
        public string GetPointerType(string elementType) => elementType;
        public string GetPinnedType(string elementType) => elementType;
        public string GetModifiedType(string modifier, string unmodifiedType,
            bool isRequired) => unmodifiedType;
        public string GetGenericInstantiation(string genericType,
            ImmutableArray<string> typeArguments) =>
            genericType + "[" + string.Join(",", typeArguments) + "]";
        public string GetGenericMethodParameter(object? genericContext,
            int index) => "System.Object";
        public string GetGenericTypeParameter(object? genericContext,
            int index) => "System.Object";
        public string GetFunctionPointerType(
            MethodSignature<string> signature) => "System.IntPtr";
    }
}
