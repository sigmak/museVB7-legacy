using System.Collections.Concurrent;
using System.Collections.Immutable;
using System.Globalization;
using System.Reflection;
using System.Reflection.Metadata;
using System.Reflection.PortableExecutable;

namespace VB7.Compiler;

// ---------------------------------------------------------------------
// Assembly catalog (external references, 2026-12-13; full-feature
// audit same day): read a .NET assembly's public types from metadata
// only (PEReader / MetadataReader) — the assembly is never loaded
// into the compiler or IDE process for cataloging, so a WinForms
// control assembly can be cataloged on Linux and a broken/hostile
// dll cannot run code just by being browsed. The designer canvas
// loads the assembly in an isolated AssemblyLoadContext only to
// render a placed control; the compiled program references it
// normally.
//
// No artificial limits (user directive: reference controls must
// expose ALL original features):
//  - every public type, nested-public and generic included
//    (open generics are catalogued, just not toolbox-placeable);
//  - every public property (inherited, read-only, indexed, static,
//    Browsable(false), complex types), event (full delegate
//    signature), method, field and constructor;
//  - design-time metadata Visual Studio reads: Browsable, Category,
//    Description, DisplayName, DefaultValue, ReadOnly,
//    DesignerSerializationVisibility, TypeConverter, UITypeEditor,
//    DefaultEvent/DefaultProperty, Flags enums with actual values;
//  - inherited members resolve through sibling dlls AND the real
//    framework assemblies (shared runtime / targeting pack found
//    on disk, metadata only), so a TextBox-derived control lists
//    the full TextBox + TextBoxBase + Control + Component surface,
//    not a hand-written subset. A small built-in table remains as
//    fallback when no framework assembly can be located.
// ---------------------------------------------------------------------

/// <summary>One public type of a cataloged assembly, with its
/// complete public surface (own + inherited + interface members).</summary>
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
    IReadOnlyList<string> Events,
    IReadOnlyList<CustomEventInfo>? EventInfos = null,
    IReadOnlyList<CustomMethodInfo>? Methods = null,
    IReadOnlyList<CustomFieldInfo>? Fields = null,
    IReadOnlyList<CustomMethodInfo>? Constructors = null,
    string? DefaultEvent = null,
    string? DefaultProperty = null,
    string? Description = null,
    string? Category = null,
    string? DisplayName = null,
    bool Browsable = true,
    bool IsGeneric = false,
    bool IsNested = false,
    bool IsValueType = false,
    bool IsDelegate = false,
    bool IsFlagsEnum = false,
    IReadOnlyList<CustomEnumValue>? EnumValues = null,
    IReadOnlyList<string>? Interfaces = null,
    IReadOnlyList<CustomParameterInfo>? DelegateParameters = null,
    // ToolboxBitmapAttribute (own or inherited): manifest-resource
    // name candidates for the toolbox icon, or the image file of
    // the (string) constructor. Null = no declared bitmap.
    IReadOnlyList<string>? ToolboxBitmapResources = null,
    string? ToolboxBitmapFile = null)
{
    /// <summary>Can be placed from the toolbox: concrete WinForms
    /// control/component with a public parameterless constructor.
    /// Open generic types cannot be instantiated without type
    /// arguments, so they are catalogued but not placeable.</summary>
    public bool IsDesignable =>
        (IsControl || IsComponent) && !IsAbstract && !IsInterface &&
        HasParameterlessConstructor && !IsGeneric;
}

/// <summary>Metadata catalog of one .NET assembly file.</summary>
public sealed record AssemblyCatalogInfo(
    string Path,
    string AssemblyName,
    string Version,
    IReadOnlyList<AssemblyTypeInfo> Types,
    IReadOnlyList<string>? ReferencedAssemblies = null)
{
    public IReadOnlyList<AssemblyTypeInfo> ControlTypes =>
        Types.Where(t => t.IsDesignable).ToList();

    public AssemblyTypeInfo? FindType(string fullName) =>
        Types.FirstOrDefault(t =>
            t.FullName.Equals(fullName, StringComparison.OrdinalIgnoreCase));

    /// <summary>Designer/compiler descriptor for one control type,
    /// with the complete member surface.</summary>
    public CustomControlInfo? ToCustomControlInfo(string fullTypeName) =>
        FindType(fullTypeName) is { } type
            ? new CustomControlInfo(AssemblyName, type.FullName,
                type.IsControl, type.Properties, type.Events, Path,
                type.EventInfos, type.Methods, type.Fields,
                type.DefaultEvent, type.DefaultProperty,
                type.Description, type.Category, type.DisplayName,
                type.BaseTypeName, type.Interfaces,
                type.IsAbstract, type.IsGeneric,
                type.ToolboxBitmapResources, type.ToolboxBitmapFile)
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
            .Where(t => t.IsPublic)
            .OrderBy(t => t.FullName, StringComparer.OrdinalIgnoreCase)
            .Select(t => Resolve(raw, t, cache))
            .ToList();
        return new AssemblyCatalogInfo(fullPath, raw.Name, raw.Version,
            types, raw.ReferencedAssemblies);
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
        public bool IsValueType;
        public bool IsDelegate;
        public bool HasParameterlessConstructor;
        public string? BaseFullName;
        public string? BaseScopeAssembly; // null = same assembly
        public List<(string FullName, string? Scope)> Interfaces = new();
        public List<CustomPropertyInfo> Properties = new();
        public List<RawEvent> Events = new();
        public List<CustomMethodInfo> Methods = new();
        public List<CustomMethodInfo> Constructors = new();
        public List<CustomFieldInfo> Fields = new();
        public List<CustomEnumValue>? EnumValues;
        public bool IsFlagsEnum;
        public string? EnumUnderlyingTypeName;
        public Dictionary<string, RawAttribute> Attributes = new();
    }

    private sealed record RawEvent(
        string Name, string DelegateTypeName, string? DelegateScope,
        bool Browsable, string? Category, string? Description,
        bool IsStatic);

    private sealed class RawAssembly
    {
        public required string Path;
        public required string Name;
        public required string Version;
        public List<string> ReferencedAssemblies = new();
        public Dictionary<string, RawType> Types =
            new(StringComparer.OrdinalIgnoreCase);
    }

    // Raw metadata cache across Read calls: framework assemblies are
    // large and re-read for every referenced control assembly.
    // Keyed by path + length + mtime so a rebuilt dll is re-read.
    private static readonly ConcurrentDictionary<string, RawAssembly?>
        RawCache = new(StringComparer.OrdinalIgnoreCase);

    private static RawAssembly? ReadRaw(string path,
        Dictionary<string, RawAssembly> cache)
    {
        if (cache.TryGetValue(path, out var cached)) return cached;
        string? key = null;
        try
        {
            var info = new FileInfo(path);
            if (info.Exists)
                key = path + "|" + info.Length + "|" +
                      info.LastWriteTimeUtc.Ticks;
        }
        catch { /* fall through uncached */ }
        if (key is not null && RawCache.TryGetValue(key, out var hit))
        {
            if (hit is not null) cache[path] = hit;
            return hit;
        }
        var result = ReadRawUncached(path, cache);
        if (key is not null) RawCache[key] = result;
        return result;
    }

    private static RawAssembly? ReadRawUncached(string path,
        Dictionary<string, RawAssembly> cache)
    {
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
            foreach (var handle in reader.AssemblyReferences)
                result.ReferencedAssemblies.Add(reader.GetString(
                    reader.GetAssemblyReference(handle).Name));
            foreach (var handle in reader.TypeDefinitions)
            {
                // One undecodable type must not lose the whole
                // assembly (framework assemblies contain exotic
                // signatures; a browsed dll may be corrupt).
                try
                {
                    var type = ReadType(reader, handle);
                    if (type is not null)
                        result.Types[type.FullName] = type;
                }
                catch (Exception) when (
                    Environment.GetEnvironmentVariable(
                        "VB7_CATALOG_DEBUG") is null)
                {
                }
            }
        }
        catch (Exception ex) when (ex is BadImageFormatException or
                                   IOException or
                                   UnauthorizedAccessException or
                                   InvalidDataException)
        {
            if (Environment.GetEnvironmentVariable(
                    "VB7_CATALOG_DEBUG") is not null)
                Console.Error.WriteLine(
                    $"catalog read failed for {path}: {ex}");
            return null;
        }
        return result;
    }

    /// <summary>Full metadata name of a type definition, nested
    /// types as Namespace.Outer+Inner (the metadata spelling).</summary>
    private static string DefinitionFullName(MetadataReader reader,
        TypeDefinitionHandle handle)
    {
        var def = reader.GetTypeDefinition(handle);
        var name = reader.GetString(def.Name);
        if (def.IsNested)
            return DefinitionFullName(reader,
                       def.GetDeclaringType()) + "+" + name;
        var ns = reader.GetString(def.Namespace);
        return ns.Length > 0 ? ns + "." + name : name;
    }

    private static bool IsEffectivelyPublic(MetadataReader reader,
        TypeDefinitionHandle handle)
    {
        var def = reader.GetTypeDefinition(handle);
        var visibility = def.Attributes & TypeAttributes.VisibilityMask;
        if (def.IsNested)
            return visibility == TypeAttributes.NestedPublic &&
                   IsEffectivelyPublic(reader, def.GetDeclaringType());
        return visibility == TypeAttributes.Public;
    }

    // ---- custom attributes (design-time metadata) ------------------------

    // Attributes whose values the catalog reads. Everything else is
    // recorded by name only (decoding every attribute of a
    // framework assembly is the catalog's hot spot).
    private static readonly HashSet<string> RelevantAttributes = new(
        StringComparer.OrdinalIgnoreCase)
    {
        "System.ComponentModel.BrowsableAttribute",
        "System.ComponentModel.CategoryAttribute",
        "System.ComponentModel.DescriptionAttribute",
        "System.ComponentModel.DisplayNameAttribute",
        "System.ComponentModel.DefaultValueAttribute",
        "System.ComponentModel.ReadOnlyAttribute",
        "System.ComponentModel.DesignerSerializationVisibilityAttribute",
        "System.ComponentModel.TypeConverterAttribute",
        "System.ComponentModel.EditorAttribute",
        "System.ComponentModel.DefaultEventAttribute",
        "System.ComponentModel.DefaultPropertyAttribute",
        "System.Drawing.ToolboxBitmapAttribute",
        "System.FlagsAttribute",
        "System.ParamArrayAttribute",
    };

    private sealed record RawAttribute(
        string TypeName,
        IReadOnlyList<object?> Fixed,
        IReadOnlyDictionary<string, object?> Named,
        // Declared parameter types of the fixed arguments
        // ("System.Type" vs "System.String" distinguishes the
        // ToolboxBitmapAttribute constructor forms).
        IReadOnlyList<string>? FixedTypes = null)
    {
        public object? First => Fixed.Count > 0 ? Fixed[0] : null;
        public string? FirstString => First as string;
        public bool? FirstBool => First as bool?;
    }

    private static Dictionary<string, RawAttribute> ReadAttributes(
        MetadataReader reader,
        CustomAttributeHandleCollection handles)
    {
        var result = new Dictionary<string, RawAttribute>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var handle in handles)
        {
            try
            {
                var attribute = reader.GetCustomAttribute(handle);
                var typeName = AttributeTypeName(reader,
                    attribute.Constructor);
                if (typeName is null) continue;
                if (!RelevantAttributes.Contains(typeName))
                {
                    result[typeName] = new RawAttribute(typeName,
                        Array.Empty<object?>(),
                        new Dictionary<string, object?>());
                    continue;
                }
                var value = attribute.DecodeValue(
                    new AttributeTypeProvider(reader));
                result[typeName] = new RawAttribute(typeName,
                    value.FixedArguments.Select(a => a.Value).ToList(),
                    value.NamedArguments.ToDictionary(
                        a => a.Name ?? "", a => a.Value,
                        StringComparer.OrdinalIgnoreCase),
                    value.FixedArguments.Select(a => a.Type)
                        .ToList());
            }
            catch
            {
                // One undecodable attribute must not lose the type.
            }
        }
        return result;
    }

    private static string? AttributeTypeName(MetadataReader reader,
        EntityHandle constructor)
    {
        EntityHandle parent = constructor.Kind switch
        {
            HandleKind.MethodDefinition =>
                reader.GetMethodDefinition(
                    (MethodDefinitionHandle)constructor)
                    .GetDeclaringType(),
            HandleKind.MemberReference =>
                reader.GetMemberReference(
                    (MemberReferenceHandle)constructor).Parent,
            _ => default,
        };
        return parent.Kind switch
        {
            HandleKind.TypeDefinition => DefinitionFullName(reader,
                (TypeDefinitionHandle)parent),
            HandleKind.TypeReference => ReferenceFullName(reader,
                (TypeReferenceHandle)parent).FullName,
            _ => null,
        };
    }

    private static (string FullName, string? Scope) ReferenceFullName(
        MetadataReader reader, TypeReferenceHandle handle)
    {
        var reference = reader.GetTypeReference(handle);
        var name = reader.GetString(reference.Name);
        string full;
        string? scope = null;
        switch (reference.ResolutionScope.Kind)
        {
            case HandleKind.TypeReference:
            {
                var outer = ReferenceFullName(reader,
                    (TypeReferenceHandle)reference.ResolutionScope);
                full = outer.FullName + "+" + name;
                scope = outer.Scope;
                break;
            }
            case HandleKind.AssemblyReference:
            {
                var ns = reader.GetString(reference.Namespace);
                full = ns.Length > 0 ? ns + "." + name : name;
                scope = reader.GetString(reader.GetAssemblyReference(
                    (AssemblyReferenceHandle)reference.ResolutionScope)
                    .Name);
                break;
            }
            default:
            {
                var ns = reader.GetString(reference.Namespace);
                full = ns.Length > 0 ? ns + "." + name : name;
                break;
            }
        }
        return (full, scope);
    }

    private sealed class AttributeTypeProvider
        : ICustomAttributeTypeProvider<string>
    {
        private readonly MetadataReader? _reader;

        public AttributeTypeProvider(MetadataReader? reader = null) =>
            _reader = reader;

        public string GetPrimitiveType(PrimitiveTypeCode typeCode) =>
            SignatureTypeProvider.Instance.GetPrimitiveType(typeCode);

        public string GetSystemType() => "System.Type";

        public bool IsSystemType(string type) => type == "System.Type";

        public string GetSZArrayType(string elementType) =>
            elementType + "[]";

        public string GetTypeFromDefinition(MetadataReader reader,
            TypeDefinitionHandle handle, byte rawTypeKind) =>
            DefinitionFullName(reader, handle);

        public string GetTypeFromReference(MetadataReader reader,
            TypeReferenceHandle handle, byte rawTypeKind) =>
            ReferenceFullName(reader, handle).FullName;

        public string GetTypeFromSerializedName(string name)
        {
            // "Namespace.Type, Assembly, Version=…" -> Namespace.Type
            var comma = name.IndexOf(',');
            return (comma > 0 ? name[..comma] : name).Trim();
        }

        private static readonly ConcurrentDictionary<string,
            PrimitiveTypeCode> UnderlyingCache = new();

        public PrimitiveTypeCode GetUnderlyingEnumType(string type)
        {
            if (UnderlyingCache.TryGetValue(type, out var cached))
                return cached;
            var result = GetUnderlyingEnumTypeUncached(type);
            UnderlyingCache[type] = result;
            return result;
        }

        private PrimitiveTypeCode GetUnderlyingEnumTypeUncached(
            string type)
        {
            // Same-assembly enums: read the value__ field type.
            // Framework design enums are Int32-based in practice.
            if (_reader is not null)
            {
                foreach (var handle in _reader.TypeDefinitions)
                {
                    if (DefinitionFullName(_reader, handle) != type)
                        continue;
                    var def = _reader.GetTypeDefinition(handle);
                    foreach (var fieldHandle in def.GetFields())
                    {
                        var field = _reader.GetFieldDefinition(
                            fieldHandle);
                        if (_reader.GetString(field.Name) != "value__")
                            continue;
                        return field.DecodeSignature(
                            SignatureTypeProvider.Instance, null) switch
                        {
                            "System.Byte" => PrimitiveTypeCode.Byte,
                            "System.SByte" => PrimitiveTypeCode.SByte,
                            "System.Int16" => PrimitiveTypeCode.Int16,
                            "System.UInt16" => PrimitiveTypeCode.UInt16,
                            "System.UInt32" => PrimitiveTypeCode.UInt32,
                            "System.Int64" => PrimitiveTypeCode.Int64,
                            "System.UInt64" => PrimitiveTypeCode.UInt64,
                            _ => PrimitiveTypeCode.Int32,
                        };
                    }
                }
            }
            return PrimitiveTypeCode.Int32;
        }
    }

    private static string? AttrString(
        Dictionary<string, RawAttribute> attributes, string typeName) =>
        attributes.TryGetValue(typeName, out var attr)
            ? attr.FirstString : null;

    private static bool AttrBool(
        Dictionary<string, RawAttribute> attributes, string typeName,
        bool fallback) =>
        attributes.TryGetValue(typeName, out var attr) &&
        attr.FirstBool is { } value ? value : fallback;

    /// <summary>DefaultValueAttribute argument as invariant text.
    /// The (Type, string) overload keeps its string; enums keep
    /// their numeric value text.</summary>
    private static string? DefaultValueText(
        Dictionary<string, RawAttribute> attributes)
    {
        if (!attributes.TryGetValue(
                "System.ComponentModel.DefaultValueAttribute",
                out var attr) || attr.Fixed.Count == 0)
            return null;
        var value = attr.Fixed[^1];
        return value switch
        {
            null => "(none)",
            string s => s,
            bool b => b ? "True" : "False",
            float f => f.ToString("R", CultureInfo.InvariantCulture),
            double d => d.ToString("R", CultureInfo.InvariantCulture),
            IFormattable f => f.ToString(null,
                CultureInfo.InvariantCulture),
            _ => value.ToString(),
        };
    }

    private static string? SerializationVisibility(
        Dictionary<string, RawAttribute> attributes)
    {
        if (!attributes.TryGetValue(
                "System.ComponentModel.DesignerSerializationVisibilityAttribute",
                out var attr))
            return null;
        return attr.First switch
        {
            0 => "Hidden",
            1 => "Visible",
            2 => "Content",
            _ => null,
        };
    }

    /// <summary>TypeConverter/Editor attribute argument: a Type
    /// (serialized name) or a string type name.</summary>
    private static string? AttrTypeName(
        Dictionary<string, RawAttribute> attributes, string typeName,
        int index = 0)
    {
        if (!attributes.TryGetValue(typeName, out var attr) ||
            attr.Fixed.Count <= index)
            return null;
        return attr.Fixed[index] as string is { Length: > 0 } s
            ? new AttributeTypeProvider().GetTypeFromSerializedName(s)
            : null;
    }

    /// <summary>ToolboxBitmapAttribute of one type as manifest-
    /// resource name candidates (preference order) or an image
    /// file, following the designer's own conventions:
    /// (Type) -> "&lt;Type.FullName&gt;.bmp";
    /// (Type, "name.bmp") -> "&lt;Type.Namespace&gt;.name.bmp"
    /// (then the name as written); (string) -> image file path.
    /// The control's own "&lt;FullName&gt;.bmp" is always a final
    /// candidate. Null/null when the type declares no bitmap.</summary>
    private static (IReadOnlyList<string>? Resources, string? File)
        ToolboxBitmapFor(RawType type)
    {
        if (!type.Attributes.TryGetValue(
                "System.Drawing.ToolboxBitmapAttribute", out var attr) ||
            attr.Fixed.Count == 0)
            return (null, null);
        var firstType = attr.FixedTypes is { Count: > 0 }
            ? attr.FixedTypes[0] : null;
        if (firstType == "System.String" &&
            attr.Fixed[0] is string file && file.Length > 0)
            return (null, file);
        if (attr.Fixed[0] is not string bitmapType ||
            bitmapType.Length == 0)
            return (null, null);
        var candidates = new List<string>();
        void Add(string? name)
        {
            if (name is { Length: > 0 } &&
                !candidates.Contains(name))
                candidates.Add(name);
        }
        if (attr.Fixed.Count > 1 && attr.Fixed[1] is string imageName &&
            imageName.Length > 0)
        {
            var ns = bitmapType.Contains('.')
                ? bitmapType[..bitmapType.LastIndexOf('.')] : null;
            Add(ns is null ? imageName : ns + "." + imageName);
            Add(imageName);
        }
        Add(bitmapType + ".bmp");
        Add(type.FullName + ".bmp");
        return (candidates, null);
    }

    // ---- one type definition ----------------------------------------------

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
            FullName = DefinitionFullName(reader, handle),
            IsPublic = IsEffectivelyPublic(reader, handle),
            IsNested = def.IsNested,
            IsGeneric = def.GetGenericParameters().Count > 0,
            IsAbstract = (def.Attributes & TypeAttributes.Abstract) != 0,
            IsInterface = (def.Attributes & TypeAttributes.Interface) != 0,
            IsEnum = baseFull == "System.Enum",
            IsValueType = baseFull is "System.ValueType" or "System.Enum",
            IsDelegate = baseFull == "System.MulticastDelegate",
            BaseFullName = baseFull,
            BaseScopeAssembly = baseScope,
            HasParameterlessConstructor = true, // until a ctor says no
            Attributes = ReadAttributes(reader,
                def.GetCustomAttributes()),
        };
        type.IsFlagsEnum = type.IsEnum && type.Attributes.ContainsKey(
            "System.FlagsAttribute");

        foreach (var implHandle in def.GetInterfaceImplementations())
        {
            var impl = reader.GetInterfaceImplementation(implHandle);
            var (full, scope) = BaseType(reader, impl.Interface);
            if (full is not null) type.Interfaces.Add((full, scope));
        }

        // Methods + constructors (public only; accessors excluded
        // from Methods — the property/event itself is listed).
        var sawConstructor = false;
        var hasParameterless = false;
        var accessorHandles = new HashSet<MethodDefinitionHandle>();
        foreach (var propertyHandle in def.GetProperties())
        {
            var accessors = reader.GetPropertyDefinition(propertyHandle)
                .GetAccessors();
            if (!accessors.Getter.IsNil) accessorHandles.Add(accessors.Getter);
            if (!accessors.Setter.IsNil) accessorHandles.Add(accessors.Setter);
        }
        foreach (var eventHandle in def.GetEvents())
        {
            var accessors = reader.GetEventDefinition(eventHandle)
                .GetAccessors();
            if (!accessors.Adder.IsNil) accessorHandles.Add(accessors.Adder);
            if (!accessors.Remover.IsNil) accessorHandles.Add(accessors.Remover);
            if (!accessors.Raiser.IsNil) accessorHandles.Add(accessors.Raiser);
        }

        foreach (var methodHandle in def.GetMethods())
        {
            var method = reader.GetMethodDefinition(methodHandle);
            var methodName = reader.GetString(method.Name);
            var access = method.Attributes &
                         MethodAttributes.MemberAccessMask;
            var signature = method.DecodeSignature(
                SignatureTypeProvider.Instance, null);
            if (methodName == ".ctor")
            {
                sawConstructor = true;
                if (access != MethodAttributes.Public) continue;
                if (signature.ParameterTypes.Length == 0)
                    hasParameterless = true;
                type.Constructors.Add(new CustomMethodInfo(
                    ".ctor", type.FullName,
                    ReadParameters(reader, method, signature),
                    IsStatic: false,
                    DeclaringTypeName: type.FullName,
                    IsConstructor: true));
                continue;
            }
            if (access != MethodAttributes.Public) continue;
            if (accessorHandles.Contains(methodHandle)) continue;
            var genericParameters = method.GetGenericParameters()
                .Select(g => reader.GetString(
                    reader.GetGenericParameter(g).Name))
                .ToList();
            type.Methods.Add(new CustomMethodInfo(
                methodName, signature.ReturnType,
                ReadParameters(reader, method, signature),
                IsStatic: (method.Attributes &
                           MethodAttributes.Static) != 0,
                IsVirtual: (method.Attributes &
                            MethodAttributes.Virtual) != 0,
                IsAbstract: (method.Attributes &
                             MethodAttributes.Abstract) != 0,
                IsGeneric: genericParameters.Count > 0,
                GenericParameters: genericParameters.Count > 0
                    ? genericParameters : null,
                DeclaringTypeName: type.FullName,
                IsOperator: (method.Attributes &
                             MethodAttributes.SpecialName) != 0 &&
                            methodName.StartsWith("op_",
                                StringComparison.Ordinal)));
        }
        // No declared constructor = implicit public parameterless.
        type.HasParameterlessConstructor = !sawConstructor || hasParameterless;

        foreach (var propertyHandle in def.GetProperties())
        {
            var property = reader.GetPropertyDefinition(propertyHandle);
            var accessors = property.GetAccessors();
            string? typeName = null;
            var canRead = false;
            var canWrite = false;
            var isStatic = false;
            var isVirtual = false;
            IReadOnlyList<CustomParameterInfo>? indexParameters = null;
            if (!accessors.Getter.IsNil)
            {
                var getter = reader.GetMethodDefinition(accessors.Getter);
                var getterSignature = getter.DecodeSignature(
                    SignatureTypeProvider.Instance, null);
                canRead = (getter.Attributes &
                    MethodAttributes.MemberAccessMask) ==
                    MethodAttributes.Public;
                isStatic = (getter.Attributes &
                    MethodAttributes.Static) != 0;
                isVirtual = (getter.Attributes &
                    MethodAttributes.Virtual) != 0;
                typeName = getterSignature.ReturnType;
                if (getterSignature.ParameterTypes.Length > 0)
                    indexParameters = ReadParameters(reader, getter,
                        getterSignature);
            }
            if (!accessors.Setter.IsNil)
            {
                var setter = reader.GetMethodDefinition(accessors.Setter);
                var setterSignature = setter.DecodeSignature(
                    SignatureTypeProvider.Instance, null);
                canWrite = (setter.Attributes &
                    MethodAttributes.MemberAccessMask) ==
                    MethodAttributes.Public;
                isStatic = isStatic ||
                    (setter.Attributes & MethodAttributes.Static) != 0;
                isVirtual = isVirtual ||
                    (setter.Attributes & MethodAttributes.Virtual) != 0;
                typeName ??= setterSignature.ParameterTypes
                    .LastOrDefault();
                if (indexParameters is null &&
                    setterSignature.ParameterTypes.Length > 1)
                    indexParameters = ReadParameters(reader, setter,
                        setterSignature).Take(
                            setterSignature.ParameterTypes.Length - 1)
                        .ToList();
            }
            // Every public property is catalogued: read-only,
            // indexed, static, hidden — nothing filtered.
            if ((!canRead && !canWrite) || typeName is null) continue;
            var attributes = ReadAttributes(reader,
                property.GetCustomAttributes());
            type.Properties.Add(new CustomPropertyInfo(
                reader.GetString(property.Name), typeName, canWrite,
                EnumChoices: null,
                CanRead: canRead,
                IsStatic: isStatic,
                IsIndexer: indexParameters is not null,
                IndexParameters: indexParameters,
                Category: AttrString(attributes,
                    "System.ComponentModel.CategoryAttribute"),
                Description: AttrString(attributes,
                    "System.ComponentModel.DescriptionAttribute"),
                DisplayName: AttrString(attributes,
                    "System.ComponentModel.DisplayNameAttribute"),
                Browsable: AttrBool(attributes,
                    "System.ComponentModel.BrowsableAttribute", true),
                ReadOnlyAttribute: AttrBool(attributes,
                    "System.ComponentModel.ReadOnlyAttribute", false),
                DefaultValueText: DefaultValueText(attributes),
                SerializationVisibility:
                    SerializationVisibility(attributes),
                TypeConverterTypeName: AttrTypeName(attributes,
                    "System.ComponentModel.TypeConverterAttribute"),
                EditorTypeName: AttrTypeName(attributes,
                    "System.ComponentModel.EditorAttribute"),
                EditorBaseTypeName: AttrTypeName(attributes,
                    "System.ComponentModel.EditorAttribute", 1),
                DeclaringTypeName: type.FullName,
                IsVirtual: isVirtual));
        }

        foreach (var eventHandle in def.GetEvents())
        {
            var ev = reader.GetEventDefinition(eventHandle);
            var add = ev.GetAccessors().Adder;
            if (add.IsNil) continue;
            var adder = reader.GetMethodDefinition(add);
            if ((adder.Attributes & MethodAttributes.MemberAccessMask) !=
                MethodAttributes.Public)
                continue;
            var (delegateType, delegateScope) =
                DelegateType(reader, ev.Type);
            var attributes = ReadAttributes(reader,
                ev.GetCustomAttributes());
            type.Events.Add(new RawEvent(
                reader.GetString(ev.Name),
                delegateType ?? "System.EventHandler",
                delegateScope,
                AttrBool(attributes,
                    "System.ComponentModel.BrowsableAttribute", true),
                AttrString(attributes,
                    "System.ComponentModel.CategoryAttribute"),
                AttrString(attributes,
                    "System.ComponentModel.DescriptionAttribute"),
                (adder.Attributes & MethodAttributes.Static) != 0));
        }

        foreach (var fieldHandle in def.GetFields())
        {
            var field = reader.GetFieldDefinition(fieldHandle);
            if ((field.Attributes & FieldAttributes.FieldAccessMask) !=
                FieldAttributes.Public)
                continue;
            var fieldName = reader.GetString(field.Name);
            if (type.IsEnum && fieldName == "value__")
            {
                type.EnumUnderlyingTypeName = field.DecodeSignature(
                    SignatureTypeProvider.Instance, null);
                continue;
            }
            var isConstant = (field.Attributes &
                              FieldAttributes.Literal) != 0;
            string? constantText = null;
            if (isConstant && !field.GetDefaultValue().IsNil)
                constantText = ConstantText(reader,
                    field.GetDefaultValue());
            type.Fields.Add(new CustomFieldInfo(
                fieldName,
                field.DecodeSignature(
                    SignatureTypeProvider.Instance, null),
                IsStatic: (field.Attributes &
                           FieldAttributes.Static) != 0,
                IsReadOnly: (field.Attributes &
                             FieldAttributes.InitOnly) != 0,
                IsConstant: isConstant,
                ConstantValueText: constantText,
                DeclaringTypeName: type.FullName));
        }

        if (type.IsEnum)
        {
            type.EnumValues = type.Fields
                .Where(f => f.IsConstant)
                .Select(f => new CustomEnumValue(f.Name,
                    long.TryParse(f.ConstantValueText,
                        NumberStyles.Integer,
                        CultureInfo.InvariantCulture, out var v)
                        ? v : 0))
                .ToList();
        }
        return type;
    }

    private static IReadOnlyList<CustomParameterInfo> ReadParameters(
        MetadataReader reader, MethodDefinition method,
        MethodSignature<string> signature)
    {
        var parameterRows = method.GetParameters()
            .Select(h => reader.GetParameter(h))
            .Where(p => p.SequenceNumber > 0)
            .OrderBy(p => p.SequenceNumber)
            .ToList();
        var result = new List<CustomParameterInfo>();
        for (var i = 0; i < signature.ParameterTypes.Length; i++)
        {
            var typeName = signature.ParameterTypes[i];
            var byRef = typeName.EndsWith('&');
            if (byRef) typeName = typeName[..^1];
            Parameter? row = i < parameterRows.Count ? parameterRows[i] : null;
            var name = row is not null
                ? reader.GetString(row.Value.Name) : "";
            if (name.Length == 0) name = "arg" + i;
            var isOut = row is not null &&
                        (row.Value.Attributes &
                         ParameterAttributes.Out) != 0;
            var hasDefault = row is not null &&
                             (row.Value.Attributes &
                              ParameterAttributes.HasDefault) != 0 &&
                             !row.Value.GetDefaultValue().IsNil;
            var isParams = false;
            if (row is not null)
            {
                var attributes = ReadAttributes(reader,
                    row.Value.GetCustomAttributes());
                isParams = attributes.ContainsKey(
                    "System.ParamArrayAttribute");
            }
            result.Add(new CustomParameterInfo(
                name, typeName, byRef, isOut, isParams, hasDefault,
                hasDefault
                    ? ConstantText(reader, row!.Value.GetDefaultValue())
                    : null));
        }
        return result;
    }

    /// <summary>Constant blob (enum value, const field, parameter
    /// default) as invariant text; null for a null constant.</summary>
    private static string? ConstantText(MetadataReader reader,
        ConstantHandle handle)
    {
        if (handle.IsNil) return null;
        var constant = reader.GetConstant(handle);
        var blob = reader.GetBlobReader(constant.Value);
        return constant.TypeCode switch
        {
            ConstantTypeCode.Boolean =>
                blob.ReadBoolean() ? "True" : "False",
            ConstantTypeCode.Char => blob.ReadChar().ToString(),
            ConstantTypeCode.SByte => blob.ReadSByte()
                .ToString(CultureInfo.InvariantCulture),
            ConstantTypeCode.Byte => blob.ReadByte()
                .ToString(CultureInfo.InvariantCulture),
            ConstantTypeCode.Int16 => blob.ReadInt16()
                .ToString(CultureInfo.InvariantCulture),
            ConstantTypeCode.UInt16 => blob.ReadUInt16()
                .ToString(CultureInfo.InvariantCulture),
            ConstantTypeCode.Int32 => blob.ReadInt32()
                .ToString(CultureInfo.InvariantCulture),
            ConstantTypeCode.UInt32 => blob.ReadUInt32()
                .ToString(CultureInfo.InvariantCulture),
            ConstantTypeCode.Int64 => blob.ReadInt64()
                .ToString(CultureInfo.InvariantCulture),
            ConstantTypeCode.UInt64 => blob.ReadUInt64()
                .ToString(CultureInfo.InvariantCulture),
            ConstantTypeCode.Single => blob.ReadSingle()
                .ToString("R", CultureInfo.InvariantCulture),
            ConstantTypeCode.Double => blob.ReadDouble()
                .ToString("R", CultureInfo.InvariantCulture),
            ConstantTypeCode.String => blob.ReadUTF16(blob.Length),
            _ => null,
        };
    }

    /// <summary>Event delegate type, keeping generic arguments
    /// (EventHandler`1[MyEventArgs]) for signature resolution.</summary>
    private static (string? FullName, string? ScopeAssembly)
        DelegateType(MetadataReader reader, EntityHandle handle)
    {
        if (handle.Kind == HandleKind.TypeSpecification)
        {
            var spec = reader.GetTypeSpecification(
                (TypeSpecificationHandle)handle);
            return (spec.DecodeSignature(
                SignatureTypeProvider.Instance, null), null);
        }
        return BaseType(reader, handle);
    }

    private static (string? FullName, string? ScopeAssembly) BaseType(
        MetadataReader reader, EntityHandle handle)
    {
        // System.Object / interfaces have a nil base handle whose
        // Kind still reads TypeDefinition (row 0) — guard first.
        if (handle.IsNil) return (null, null);
        switch (handle.Kind)
        {
            case HandleKind.TypeDefinition:
                return (DefinitionFullName(reader,
                    (TypeDefinitionHandle)handle), null);
            case HandleKind.TypeReference:
                return ReferenceFullName(reader,
                    (TypeReferenceHandle)handle);
            case HandleKind.TypeSpecification:
            {
                // Generic base, e.g. MyControl<T>: decode to the
                // generic definition name (arity kept; the lookup
                // strips it when matching definitions).
                var spec = reader.GetTypeSpecification(
                    (TypeSpecificationHandle)handle);
                var decoded = spec.DecodeSignature(
                    SignatureTypeProvider.Instance, null);
                var bracket = decoded.IndexOf('[');
                return (bracket > 0 ? decoded[..bracket] : decoded,
                    null);
            }
            default:
                return (null, null);
        }
    }

    // ---- assembly location: sibling, then framework -----------------------

    private static readonly Lazy<IReadOnlyList<string>> FrameworkDirs =
        new(FindFrameworkDirs);

    /// <summary>Directories searched for a referenced/framework
    /// assembly by simple name: shared runtime first (full metadata
    /// incl. design attributes), then targeting packs, then the
    /// NuGet targeting-pack cache (Linux dev machines).</summary>
    private static IReadOnlyList<string> FindFrameworkDirs()
    {
        var dirs = new List<string>();
        var roots = new List<string?>();
        roots.Add(Environment.GetEnvironmentVariable("DOTNET_ROOT"));
        roots.Add(System.IO.Path.Combine(
            Environment.GetFolderPath(
                Environment.SpecialFolder.UserProfile), ".dotnet"));
        roots.Add(System.IO.Path.Combine(
            Environment.GetFolderPath(
                Environment.SpecialFolder.ProgramFiles), "dotnet"));
        roots.Add("/usr/share/dotnet");
        roots.Add("/usr/lib/dotnet");
        var envRef = Environment.GetEnvironmentVariable(
            "VB7_WINDOWSDESKTOP_REF");
        if (!string.IsNullOrEmpty(envRef)) dirs.Add(envRef);

        void AddVersioned(string parent, params string[] tail)
        {
            if (!Directory.Exists(parent)) return;
            foreach (var version in Directory.GetDirectories(parent)
                         .OrderByDescending(d => d))
            {
                var candidate = version;
                foreach (var part in tail)
                    candidate = System.IO.Path.Combine(candidate, part);
                if (Directory.Exists(candidate)) dirs.Add(candidate);
                // ref/net10.0, ref/net9.0, … under a pack version.
                var refDir = System.IO.Path.Combine(version, "ref");
                if (Directory.Exists(refDir))
                    foreach (var tfm in Directory.GetDirectories(refDir)
                                 .OrderByDescending(d => d))
                        dirs.Add(tfm);
            }
        }

        foreach (var root in roots)
        {
            if (string.IsNullOrEmpty(root) || !Directory.Exists(root))
                continue;
            AddVersioned(System.IO.Path.Combine(root, "shared",
                "Microsoft.WindowsDesktop.App"));
            AddVersioned(System.IO.Path.Combine(root, "shared",
                "Microsoft.NETCore.App"));
            AddVersioned(System.IO.Path.Combine(root, "packs",
                "Microsoft.WindowsDesktop.App.Ref"));
            AddVersioned(System.IO.Path.Combine(root, "packs",
                "Microsoft.NETCore.App.Ref"));
        }
        var nuget = System.IO.Path.Combine(
            Environment.GetFolderPath(
                Environment.SpecialFolder.UserProfile),
            ".nuget", "packages");
        AddVersioned(System.IO.Path.Combine(nuget,
            "microsoft.windowsdesktop.app.ref"));
        AddVersioned(System.IO.Path.Combine(nuget,
            "microsoft.netcore.app.ref"));
        return dirs.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
    }

    /// <summary>Locate an assembly file by simple name: next to the
    /// referencing assembly first (sibling), then framework dirs.</summary>
    private static string? FindAssemblyFile(string simpleName,
        string nearDirectory)
    {
        var sibling = System.IO.Path.Combine(nearDirectory,
            simpleName + ".dll");
        if (File.Exists(sibling)) return sibling;
        foreach (var dir in FrameworkDirs.Value)
        {
            var candidate = System.IO.Path.Combine(dir,
                simpleName + ".dll");
            if (File.Exists(candidate)) return candidate;
        }
        return null;
    }

    private static RawAssembly? ResolveAssembly(string simpleName,
        RawAssembly near, Dictionary<string, RawAssembly> cache)
    {
        var dir = System.IO.Path.GetDirectoryName(near.Path)!;
        var file = FindAssemblyFile(simpleName, dir);
        return file is null ? null : ReadRaw(file, cache);
    }

    /// <summary>Find a type by full name starting from an assembly:
    /// itself, its referenced assemblies, then the usual framework
    /// assemblies (enum/delegate types carry no scope in signatures).</summary>
    private static readonly ConcurrentDictionary<string,
        (RawAssembly Assembly, RawType Type)?> FindTypeCache = new();

    private static (RawAssembly Assembly, RawType Type)? FindType(
        RawAssembly start, string fullName,
        Dictionary<string, RawAssembly> cache)
    {
        var cacheKey = start.Path + "|" + fullName;
        if (FindTypeCache.TryGetValue(cacheKey, out var hit))
            return hit;
        var result = FindTypeUncached(start, fullName, cache);
        FindTypeCache[cacheKey] = result;
        return result;
    }

    private static (RawAssembly Assembly, RawType Type)? FindTypeUncached(
        RawAssembly start, string fullName,
        Dictionary<string, RawAssembly> cache)
    {
        var stripped = StripArity(fullName);
        if (start.Types.TryGetValue(stripped, out var own))
            return (start, own);
        foreach (var reference in start.ReferencedAssemblies)
        {
            if (ResolveAssembly(reference, start, cache) is { } asm &&
                asm.Types.TryGetValue(stripped, out var found))
                return (asm, found);
        }
        foreach (var framework in new[]
                 {
                     "System.Windows.Forms", "System.Drawing.Common",
                     "System.Drawing.Primitives",
                     "System.ComponentModel.Primitives",
                     "System.ComponentModel.TypeConverter",
                     "System.Private.CoreLib", "System.Runtime",
                     "System.Collections", "System.ObjectModel",
                 })
        {
            if (ResolveAssembly(framework, start, cache) is { } asm &&
                asm.Types.TryGetValue(stripped, out var found))
                return (asm, found);
        }
        return null;
    }

    private static string StripArity(string fullName)
    {
        var tick = fullName.IndexOf('`');
        if (tick < 0) return fullName;
        // Keep the arity in definition names (List`1); only strip
        // when the name came from a generic instantiation spelling
        // without arity — definitions always carry it, so a lookup
        // that fails with arity is retried by callers via FindType
        // candidates. Here: return as-is.
        return fullName;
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

    // Fallback surface when no framework assembly can be located on
    // disk (the normal path reads the real framework metadata).
    private static readonly CustomPropertyInfo[] FallbackControlProperties =
    {
        new("Text", "System.String", true),
        new("Enabled", "System.Boolean", true),
        new("Visible", "System.Boolean", true),
        new("TabIndex", "System.Int32", true),
        new("TabStop", "System.Boolean", true),
        new("BackColor", "System.Drawing.Color", true),
        new("ForeColor", "System.Drawing.Color", true),
        new("Font", "System.Drawing.Font", true),
        new("Dock", "System.Windows.Forms.DockStyle", true,
            new[] { "None", "Top", "Bottom", "Left", "Right", "Fill" }),
        new("Anchor", "System.Windows.Forms.AnchorStyles", true,
            new[] { "None", "Top", "Bottom", "Left", "Right" }),
        new("Tag", "System.Object", true),
    };

    private static readonly string[] FallbackControlEvents =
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
        var sawFrameworkBase = false;
        var properties = new List<CustomPropertyInfo>();
        var events = new List<CustomEventInfo>();
        var methods = new List<CustomMethodInfo>();
        var fields = new List<CustomFieldInfo>();
        var seenProps = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var seenEvents = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var seenMethods = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var seenFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        string? defaultEvent = null;
        string? defaultProperty = null;
        IReadOnlyList<string>? toolboxBitmapResources = null;
        string? toolboxBitmapFile = null;
        var interfaces = new List<string>();
        var interfaceQueue = new Queue<(RawAssembly Asm, string Full,
            string? Scope)>();

        void AddMembers(RawAssembly asm, RawType raw)
        {
            foreach (var property in raw.Properties)
            {
                // Indexers dedupe by signature, others by name
                // (a derived override shadows the base member).
                var key = property.IsIndexer
                    ? property.Name + "(" + string.Join(",",
                        (property.IndexParameters ??
                         Array.Empty<CustomParameterInfo>())
                        .Select(p => p.TypeName)) + ")"
                    : property.Name;
                if (seenProps.Add(key))
                    properties.Add(EnrichProperty(asm, property, cache));
            }
            foreach (var ev in raw.Events)
                if (seenEvents.Add(ev.Name))
                    events.Add(new CustomEventInfo(ev.Name,
                        ev.DelegateTypeName,
                        DelegateParameters(asm, ev, cache),
                        ev.Browsable, ev.Category, ev.Description,
                        raw.FullName, ev.IsStatic));
            foreach (var method in raw.Methods)
            {
                var key = method.Name + "(" + string.Join(",",
                    method.Parameters.Select(p =>
                        (p.IsByRef ? "ref " : "") + p.TypeName)) + ")" +
                    (method.IsGeneric
                        ? "`" + (method.GenericParameters?.Count ?? 0)
                        : "");
                if (seenMethods.Add(key)) methods.Add(method);
            }
            foreach (var field in raw.Fields)
                if (seenFields.Add(field.Name)) fields.Add(field);
            defaultEvent ??= AttrString(raw.Attributes,
                "System.ComponentModel.DefaultEventAttribute");
            defaultProperty ??= AttrString(raw.Attributes,
                "System.ComponentModel.DefaultPropertyAttribute");
            // Toolbox bitmap: the type's own wins, else the
            // nearest base type's (AddMembers walks derived ->
            // base), so a Button-derived control shows the
            // Button bitmap like in Visual Studio.
            if (toolboxBitmapResources is null &&
                toolboxBitmapFile is null)
                (toolboxBitmapResources, toolboxBitmapFile) =
                    ToolboxBitmapFor(raw);
            foreach (var (full, scope) in raw.Interfaces)
            {
                if (!interfaces.Contains(full,
                        StringComparer.OrdinalIgnoreCase))
                    interfaces.Add(full);
                interfaceQueue.Enqueue((asm, full, scope));
            }
        }

        // Walk the base chain: own assembly, sibling dlls, then the
        // real framework assemblies, until System.Object.
        // Bounded by construction: visited-set cycle break plus a
        // hard iteration cap, so a base chain cycling through
        // sibling assemblies (or a pathologically deep chain in a
        // browsed DLL) terminates instead of overflowing the
        // stack on the Add Reference OK path (2026-12-13).
        var currentAssembly = assembly;
        var current = type;
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var step = 0; step < 256; step++)
        {
            AddMembers(currentAssembly, current);
            if (current.FullName ==
                "System.Windows.Forms.Control")
                isControl = true;
            if (current.FullName ==
                "System.ComponentModel.Component")
                isComponent = true;
            if (!visited.Add(currentAssembly.Name + "|" +
                             current.FullName))
                break;
            if (current.BaseFullName is not { } baseFull) break;

            RawAssembly? baseAssembly = null;
            RawType? baseType = null;
            if (current.BaseScopeAssembly is null &&
                currentAssembly.Types.TryGetValue(baseFull,
                    out var localBase))
            {
                baseAssembly = currentAssembly;
                baseType = localBase;
            }
            else if (current.BaseScopeAssembly is { } scopeName &&
                     ResolveAssembly(scopeName, currentAssembly,
                         cache) is { } scoped &&
                     scoped.Types.TryGetValue(baseFull,
                         out var scopedBase))
            {
                baseAssembly = scoped;
                baseType = scopedBase;
            }
            else if (FindType(currentAssembly, baseFull, cache)
                     is { } found)
            {
                baseAssembly = found.Assembly;
                baseType = found.Type;
            }

            if (baseType is null || baseAssembly is null)
            {
                // Framework base not locatable: heuristic +
                // fallback surface (never a silent empty type).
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
                sawFrameworkBase = isControl || isComponent;
                break;
            }
            if (baseAssembly != assembly &&
                baseFull.StartsWith("System.", StringComparison.Ordinal))
                sawFrameworkBase = true;
            currentAssembly = baseAssembly;
            current = baseType;
        }
        if (isControl) isComponent = false;

        // Interface members not already present (explicit
        // implementations are private; the interface surface is
        // still part of what code can call through a cast).
        var interfaceSteps = 0;
        var seenInterfaces = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        while (interfaceQueue.Count > 0 && interfaceSteps++ < 128)
        {
            var (asm, full, scope) = interfaceQueue.Dequeue();
            if (!seenInterfaces.Add(full)) continue;
            (RawAssembly Assembly, RawType Type)? found = null;
            if (scope is not null &&
                ResolveAssembly(scope, asm, cache) is { } scoped &&
                scoped.Types.TryGetValue(full, out var scopedType))
                found = (scoped, scopedType);
            else
                found = FindType(asm, full, cache);
            if (found is { } hit) AddMembers(hit.Assembly, hit.Type);
        }

        if ((isControl || isComponent) && !sawFrameworkBase)
        {
            foreach (var property in FallbackControlProperties)
                if (seenProps.Add(property.Name))
                    properties.Add(EnrichProperty(assembly, property,
                        cache));
            foreach (var ev in FallbackControlEvents)
                if (seenEvents.Add(ev))
                    events.Add(new CustomEventInfo(ev,
                        "System.EventHandler",
                        DelegateParameters(assembly,
                            new RawEvent(ev, "System.EventHandler",
                                null, true, null, null, false), cache)));
        }

        IReadOnlyList<CustomParameterInfo>? delegateParameters = null;
        if (type.IsDelegate)
        {
            var invoke = type.Methods.FirstOrDefault(m =>
                m.Name == "Invoke");
            delegateParameters = invoke?.Parameters ??
                Array.Empty<CustomParameterInfo>();
        }

        return new AssemblyTypeInfo(
            type.FullName, type.Name, type.Namespace,
            type.IsAbstract, type.IsInterface, type.IsEnum,
            isControl, isComponent, type.HasParameterlessConstructor,
            type.BaseFullName, properties,
            events.Select(e => e.Name).ToList(),
            events, methods, fields, type.Constructors,
            defaultEvent, defaultProperty,
            AttrString(type.Attributes,
                "System.ComponentModel.DescriptionAttribute"),
            AttrString(type.Attributes,
                "System.ComponentModel.CategoryAttribute"),
            AttrString(type.Attributes,
                "System.ComponentModel.DisplayNameAttribute"),
            AttrBool(type.Attributes,
                "System.ComponentModel.BrowsableAttribute", true),
            type.IsGeneric, type.IsNested, type.IsValueType,
            type.IsDelegate, type.IsFlagsEnum, type.EnumValues,
            interfaces, delegateParameters,
            toolboxBitmapResources, toolboxBitmapFile);
    }

    /// <summary>Attach enum choices/values and value-type knowledge
    /// to a property by resolving its type (same assembly, referenced
    /// assemblies, framework).</summary>
    private static CustomPropertyInfo EnrichProperty(RawAssembly asm,
        CustomPropertyInfo property,
        Dictionary<string, RawAssembly> cache)
    {
        if (property.IsEnum) return property;
        var typeName = CustomValueCodec.UnwrapNullable(
            property.TypeName);
        if (typeName.EndsWith("[]", StringComparison.Ordinal))
            return property;
        var found = FindType(asm, typeName, cache);
        if (found is not { } hit) return property;
        var result = property;
        if (hit.Type.IsValueType)
            result = result with { TypeIsValueType = true };
        if (hit.Type.IsEnum && hit.Type.EnumValues is { } values)
            result = result with
            {
                EnumChoices = values.Select(v => v.Name).ToArray(),
                EnumValues = values,
                IsFlagsEnum = hit.Type.IsFlagsEnum,
                EnumUnderlyingTypeName =
                    hit.Type.EnumUnderlyingTypeName,
            };
        return result;
    }

    /// <summary>Delegate Invoke parameters for an event: resolved
    /// from the delegate type wherever it lives (custom EventArgs
    /// included); EventHandler&lt;T&gt; synthesizes (sender, e).</summary>
    private static IReadOnlyList<CustomParameterInfo> DelegateParameters(
        RawAssembly asm, RawEvent ev,
        Dictionary<string, RawAssembly> cache)
    {
        var delegateType = ev.DelegateTypeName;
        var bracket = delegateType.IndexOf('[');
        if (bracket > 0 && delegateType.EndsWith(']'))
        {
            var head = delegateType[..bracket];
            var args = delegateType[(bracket + 1)..^1];
            if (CustomValueCodec.GenericHead(delegateType) ==
                "System.EventHandler")
                return new[]
                {
                    new CustomParameterInfo("sender", "System.Object"),
                    new CustomParameterInfo("e", args),
                };
            delegateType = head;
        }
        (RawAssembly Assembly, RawType Type)? found = null;
        if (ev.DelegateScope is not null &&
            ResolveAssembly(ev.DelegateScope, asm, cache) is { } scoped &&
            scoped.Types.TryGetValue(delegateType, out var scopedType))
            found = (scoped, scopedType);
        else
            found = FindType(asm, delegateType, cache);
        if (found is { } hit)
        {
            var invoke = hit.Type.Methods.FirstOrDefault(m =>
                m.Name == "Invoke");
            if (invoke is not null) return invoke.Parameters;
        }
        // Last resort: the standard (sender, e) shape.
        return new[]
        {
            new CustomParameterInfo("sender", "System.Object"),
            new CustomParameterInfo("e", "System.EventArgs"),
        };
    }

    /// <summary>Signature decoder producing full type names in
    /// catalog spelling: Generic[Args], Element[], ByRef as Type&amp;.</summary>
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
            TypeDefinitionHandle handle, byte rawTypeKind) =>
            DefinitionFullName(reader, handle);

        public string GetTypeFromReference(MetadataReader reader,
            TypeReferenceHandle handle, byte rawTypeKind) =>
            ReferenceFullName(reader, handle).FullName;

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
        public string GetByReferenceType(string elementType) =>
            elementType + "&";
        public string GetPointerType(string elementType) =>
            elementType + "*";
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
