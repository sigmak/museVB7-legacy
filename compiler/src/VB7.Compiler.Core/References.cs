using System.Globalization;
using System.Text;
using System.Text.Json;

namespace VB7.Compiler;

// ---------------------------------------------------------------------
// External references (user request 2026-12-13): like VB6/Delphi, a
// project can reference external DLLs/OCXs and put their controls in
// the designer toolbox.
//
// .vbp storage, VB6-compatible where VB6 has a form for it:
//   Reference=*\G{GUID}#2.0#0#C:\path\file.dll#Description  (COM type lib)
//   Object={GUID}#2.0#0; MSCOMCTL.OCX                       (OCX control lib)
//   VB7Reference=libs\MyControls.dll                        (.NET assembly)
//   VB7Ocx=libs\MSFLXGRD.OCX;MSFlexGrid                     (OCX added in VB7)
//   VB7Toolbox=libs\MyControls.dll;Acme.Controls.Gauge      (toolbox control)
//
// .frm storage for a custom .NET control instance (VB7 extension,
// like the VB7.* .NET controls):
//   Begin VB7Ext.MyControls.Acme.Controls.Gauge Gauge1
//         ^assembly simple name ^full type name
// An OCX instance added from the toolbox:
//   Begin VB7Ocx.MSFlexGrid MSFlexGrid1
// A real VB6 OCX control keeps its original type name
// (Begin MSFlexGridLib.MSFlexGrid ...). With the type-library
// model (read on Windows, see ActiveX/) both compile to the
// generated Ax<Name> wrapper over VbAxHost — real hosting; without
// a model they fall back to the labeled placeholder with a warning.
// ---------------------------------------------------------------------

public enum ReferenceKind
{
    /// <summary>.NET assembly (.dll): compile-time reference, types
    /// usable via DotNet.Call/New, WinForms controls can join the
    /// toolbox.</summary>
    DotNetAssembly,

    /// <summary>COM type library (VB6 Reference= line): shown and
    /// preserved; VB7 does not generate COM interop for it.</summary>
    ComTypeLibrary,

    /// <summary>OCX control library (VB6 Object= line or VB7Ocx=):
    /// toolbox entries per coclass + real ActiveX hosting when the
    /// type library is readable.</summary>
    OcxControl,
}

/// <summary>One external reference of a project.</summary>
public sealed class ProjectReference
{
    public ProjectReference(ReferenceKind kind, string name, string path)
    {
        Kind = kind;
        Name = name;
        Path = path;
    }

    public ReferenceKind Kind { get; set; }

    /// <summary>Display name: assembly simple name, type-library
    /// description, or OCX control/library name.</summary>
    public string Name { get; set; }

    /// <summary>Path as stored in the .vbp (relative to the project
    /// directory when possible; VB6 COM lines often hold absolute
    /// Windows paths). May be empty for a GUID-only VB6 line.</summary>
    public string Path { get; set; }

    /// <summary>COM type-library GUID (with braces), when known.</summary>
    public string? Guid { get; set; }

    /// <summary>COM type-library version text, e.g. "2.0".</summary>
    public string? Version { get; set; }

    /// <summary>VB6 Reference= description text, when present.</summary>
    public string? Description { get; set; }

    /// <summary>Absolute path resolved against the project directory
    /// (either slash style accepted), or null when no path stored.</summary>
    public string? ResolvePath(string projectDirectory)
    {
        if (string.IsNullOrWhiteSpace(Path)) return null;
        var normalized = Path.Replace('\\', System.IO.Path.DirectorySeparatorChar)
                             .Replace('/', System.IO.Path.DirectorySeparatorChar);
        return System.IO.Path.GetFullPath(
            System.IO.Path.IsPathRooted(normalized)
                ? normalized
                : System.IO.Path.Combine(projectDirectory, normalized));
    }

    public bool FileExists(string projectDirectory) =>
        ResolvePath(projectDirectory) is { } p && File.Exists(p);

    /// <summary>Identity for duplicate detection / removal.</summary>
    public string Identity =>
        Kind + "|" + (Guid ?? "") + "|" + Path.ToLowerInvariant() +
        "|" + Name.ToLowerInvariant();

    /// <summary>The .vbp line for this reference.</summary>
    public string ToVbpLine() => Kind switch
    {
        ReferenceKind.DotNetAssembly => "VB7Reference=" + Path,
        ReferenceKind.OcxControl when Guid is not null =>
            $"Object={Guid}#{Version ?? "1.0"}#0; {Path}",
        ReferenceKind.OcxControl => $"VB7Ocx={Path};{Name}",
        _ => $"Reference=*\\G{Guid ?? "{00000000-0000-0000-0000-000000000000}"}" +
             $"#{Version ?? "1.0"}#0#{Path}#{Description ?? Name}",
    };

    /// <summary>
    /// Parse a .vbp reference line. Returns false for unrelated keys.
    /// Accepts the VB6 forms (Reference=*\G{GUID}#ver#lcid#path#desc,
    /// Object={GUID}#ver#lcid; file.ocx) and the VB7 extensions
    /// (VB7Reference=, VB7Ocx=).
    /// </summary>
    public static bool TryParseVbpLine(string key, string value,
        out ProjectReference reference)
    {
        reference = null!;
        value = value.Trim().Trim('"');
        switch (key.ToLowerInvariant())
        {
            case "vb7reference":
            {
                if (value.Length == 0) return false;
                reference = new ProjectReference(
                    ReferenceKind.DotNetAssembly,
                    FileStem(value), value);
                return true;
            }
            case "vb7ocx":
            {
                var parts = value.Split(';');
                var path = parts[0].Trim();
                if (path.Length == 0) return false;
                var name = parts.Length > 1 && parts[1].Trim().Length > 0
                    ? parts[1].Trim() : FileStem(path);
                reference = new ProjectReference(
                    ReferenceKind.OcxControl, name, path);
                return true;
            }
            case "object":
            {
                // {GUID}#2.0#0; MSCOMCTL.OCX
                var semi = value.IndexOf(';');
                var head = semi >= 0 ? value[..semi].Trim() : value;
                var path = semi >= 0 ? value[(semi + 1)..].Trim().Trim('"') : "";
                var fields = head.Split('#');
                var guid = fields[0].Trim();
                reference = new ProjectReference(
                    ReferenceKind.OcxControl,
                    path.Length > 0 ? FileStem(path) : guid, path)
                {
                    Guid = guid.StartsWith('{') ? guid : null,
                    Version = fields.Length > 1 ? fields[1].Trim() : null,
                };
                return true;
            }
            case "reference":
            {
                // *\G{GUID}#2.0#0#C:\path\file.dll#Description
                var body = value;
                if (body.StartsWith("*\\", StringComparison.Ordinal) &&
                    body.Length > 3)
                    body = body[3..];
                var fields = body.Split('#');
                var guid = fields[0].Trim();
                var path = fields.Length > 3 ? fields[3].Trim() : "";
                var description = fields.Length > 4
                    ? string.Join("#", fields.Skip(4)).Trim() : null;
                reference = new ProjectReference(
                    ReferenceKind.ComTypeLibrary,
                    description is { Length: > 0 } ? description
                        : path.Length > 0 ? FileStem(path) : guid,
                    path)
                {
                    Guid = guid.StartsWith('{') ? guid : null,
                    Version = fields.Length > 1 ? fields[1].Trim() : null,
                    Description = description,
                };
                return true;
            }
            default:
                return false;
        }
    }

    public static string FileStem(string path)
    {
        var file = path[(path.LastIndexOfAny(new[] { '/', '\\' }) + 1)..];
        var dot = file.LastIndexOf('.');
        return dot > 0 ? file[..dot] : file;
    }
}

/// <summary>One control chosen for the toolbox's Custom group,
/// persisted as VB7Toolbox=&lt;assembly path&gt;;&lt;full type name&gt;.</summary>
public sealed record ToolboxControlEntry(string AssemblyPath, string FullTypeName)
{
    public string AssemblyName => ProjectReference.FileStem(AssemblyPath);
    public string ShortTypeName =>
        FullTypeName[(FullTypeName.LastIndexOf('.') + 1)..];

    /// <summary>The .frm type name for an instance of this control.</summary>
    public string FrmTypeName =>
        CustomControlType.Format(AssemblyName, FullTypeName);

    public string ToVbpLine() => $"VB7Toolbox={AssemblyPath};{FullTypeName}";

    public static bool TryParseVbpLine(string key, string value,
        out ToolboxControlEntry entry)
    {
        entry = null!;
        if (!key.Equals("VB7Toolbox", StringComparison.OrdinalIgnoreCase))
            return false;
        var parts = value.Trim().Trim('"').Split(';');
        if (parts.Length < 2 || parts[0].Trim().Length == 0 ||
            parts[1].Trim().Length == 0)
            return false;
        entry = new ToolboxControlEntry(parts[0].Trim(), parts[1].Trim());
        return true;
    }
}

/// <summary>
/// The VB7Ext.&lt;Assembly&gt;.&lt;Full.Type.Name&gt; .frm type naming
/// for custom .NET controls, and VB7Ocx.&lt;Name&gt; for OCX
/// placeholders added from the toolbox.
/// </summary>
public static class CustomControlType
{
    public const string ExtPrefix = "VB7Ext.";
    public const string OcxPrefix = "VB7Ocx.";

    public static string Format(string assemblyName, string fullTypeName) =>
        ExtPrefix + assemblyName + "." + fullTypeName;

    public static bool TryParse(string typeName,
        out string assemblyName, out string fullTypeName)
    {
        assemblyName = "";
        fullTypeName = "";
        if (!typeName.StartsWith(ExtPrefix, StringComparison.OrdinalIgnoreCase))
            return false;
        var rest = typeName[ExtPrefix.Length..];
        var dot = rest.IndexOf('.');
        if (dot <= 0 || dot == rest.Length - 1) return false;
        assemblyName = rest[..dot];
        fullTypeName = rest[(dot + 1)..];
        return true;
    }

    public static bool IsCustom(string typeName) =>
        TryParse(typeName, out _, out _);

    private static string ShortName(string typeName)
    {
        var dot = typeName.LastIndexOf('.');
        return dot >= 0 ? typeName[(dot + 1)..] : typeName;
    }

    public static bool IsOcxPlaceholder(string typeName) =>
        typeName.StartsWith(OcxPrefix, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// A control type VB7 does not map natively and that is not a
    /// VB./VB7. type: in a VB6 project this is an OCX control
    /// (MSFlexGridLib.MSFlexGrid, MSComctlLib.StatusBar, …). It
    /// compiles/renders as the real hosted control when its type
    /// library model is known, else as a labeled placeholder.
    /// MSComctlLib.TreeView/ListView and MSDataGridLib.DataGrid are
    /// mapped natively by short name and never reach this check.
    /// </summary>
    public static bool IsExternalOcxType(string typeName)
    {
        if (IsCustom(typeName) || IsOcxPlaceholder(typeName)) return true;
        var dot = typeName.IndexOf('.');
        if (dot <= 0) return false;
        var library = typeName[..dot];
        return !library.Equals("VB", StringComparison.OrdinalIgnoreCase) &&
               !library.Equals("VB7", StringComparison.OrdinalIgnoreCase);
    }
}

/// <summary>One named enum value with its actual numeric value
/// (enum members are not necessarily 0,1,2,…; the .frm stores the
/// value, the inspector shows "value - Name").</summary>
public sealed record CustomEnumValue(string Name, long Value);

/// <summary>One parameter of a custom-control method/event/constructor,
/// from assembly metadata. TypeName is the full .NET type name in
/// catalog spelling (generic instantiations as Type[Arg,…], arrays
/// as Type[], nullable as System.Nullable[Type]).</summary>
public sealed record CustomParameterInfo(
    string Name,
    string TypeName,
    bool IsByRef = false,
    bool IsOut = false,
    bool IsParams = false,
    bool HasDefault = false,
    string? DefaultValueText = null)
{
    /// <summary>VB6/VB7 type spelling for a handler stub parameter:
    /// primitives map to their VB names (Int32 -&gt; Long, Int16 -&gt;
    /// Integer, DateTime -&gt; Date), arrays keep (), everything else
    /// (custom EventArgs, collections, enums) is Object — the handler
    /// receives the real object and can use its members directly.
    /// Int64/UInt64 have no VB6 type, so they are Variant.</summary>
    public string VbTypeName => CustomValueCodec.VbTypeNameFor(TypeName);

    /// <summary>Stub declaration, e.g. "ByRef Cancel As Boolean",
    /// "e As Object", "values() As String".</summary>
    public string VbDeclaration =>
        (IsByRef || IsOut ? "ByRef " : "") + Name +
        (CustomValueCodec.IsArrayType(TypeName) ? "()" : "") +
        " As " + VbTypeName;
}

/// <summary>One public event of a custom control, with the full
/// delegate signature (custom EventArgs included) so the Events tab
/// and handler stubs carry the real parameters.</summary>
public sealed record CustomEventInfo(
    string Name,
    string DelegateTypeName,
    IReadOnlyList<CustomParameterInfo> Parameters,
    bool Browsable = true,
    string? Category = null,
    string? Description = null,
    string? DeclaringTypeName = null,
    bool IsStatic = false)
{
    /// <summary>VB stub parameter list, e.g.
    /// "sender As Object, e As Object". Empty when the delegate
    /// signature could not be resolved (name-only legacy catalog).</summary>
    public string VbParameters =>
        string.Join(", ", Parameters.Select(p => p.VbDeclaration));
}

/// <summary>One public method (or constructor, Name = ".ctor") of a
/// custom control. Accessors are not listed (the property/event is);
/// operators are listed with IsOperator so the catalog is complete
/// even though VB code calls them through their operator spelling.</summary>
public sealed record CustomMethodInfo(
    string Name,
    string ReturnTypeName,
    IReadOnlyList<CustomParameterInfo> Parameters,
    bool IsStatic = false,
    bool IsVirtual = false,
    bool IsAbstract = false,
    bool IsGeneric = false,
    IReadOnlyList<string>? GenericParameters = null,
    string? DeclaringTypeName = null,
    bool IsOperator = false,
    bool IsConstructor = false);

/// <summary>One public field of a custom control (const fields carry
/// their literal value text).</summary>
public sealed record CustomFieldInfo(
    string Name,
    string TypeName,
    bool IsStatic = false,
    bool IsReadOnly = false,
    bool IsConstant = false,
    string? ConstantValueText = null,
    string? DeclaringTypeName = null);

/// <summary>
/// One public property of a custom control, from assembly metadata
/// (no assembly loading). The catalog lists EVERY public property —
/// inherited, read-only, indexed, static, Browsable(false), complex
/// types — with the design-time metadata Visual Studio would read
/// (Category/Description/DisplayName/DefaultValue/Browsable/
/// ReadOnly/DesignerSerializationVisibility/TypeConverter/
/// UITypeEditor). Nothing is filtered out; the inspector decides
/// how each row is edited (read-only/indexed/static rows are shown
/// disabled with the reason, never hidden).
/// </summary>
public sealed record CustomPropertyInfo(
    string Name,
    string TypeName,          // full type name, e.g. System.Int32
    bool CanWrite,
    string[]? EnumChoices = null,
    bool CanRead = true,
    bool IsStatic = false,
    bool IsIndexer = false,
    IReadOnlyList<CustomParameterInfo>? IndexParameters = null,
    string? Category = null,
    string? Description = null,
    string? DisplayName = null,
    bool Browsable = true,
    bool ReadOnlyAttribute = false,
    string? DefaultValueText = null,
    // "Visible" (default) / "Hidden" / "Content" from
    // DesignerSerializationVisibilityAttribute.
    string? SerializationVisibility = null,
    string? TypeConverterTypeName = null,
    string? EditorTypeName = null,
    string? EditorBaseTypeName = null,
    string? DeclaringTypeName = null,
    IReadOnlyList<CustomEnumValue>? EnumValues = null,
    bool IsFlagsEnum = false,
    string? EnumUnderlyingTypeName = null,
    bool IsVirtual = false,
    // True when the catalog resolved the property type to a struct/
    // enum (Nothing is then not a legal value unless Nullable).
    bool? TypeIsValueType = null)
{
    public bool IsEnum => EnumChoices is not null || EnumValues is not null;

    /// <summary>Enum members with actual values; falls back to
    /// sequential values for legacy name-only catalogs.</summary>
    public IReadOnlyList<CustomEnumValue> EffectiveEnumValues =>
        EnumValues ?? (EnumChoices is null
            ? Array.Empty<CustomEnumValue>()
            : EnumChoices.Select((n, i) => new CustomEnumValue(n, i))
                .ToList());

    /// <summary>Editable in the inspector (writable, instance,
    /// non-indexed; read-only Content collections are editable
    /// through their items, as in VS). Read-only/indexed/static
    /// properties still get a row; they are set in code.</summary>
    public bool IsDesignTimeEditable =>
        (CanWrite || SerializationVisibility == "Content") &&
        !IsStatic && !IsIndexer && !ReadOnlyAttribute;
}

/// <summary>
/// What the designer/compiler know about a custom .NET control type:
/// identity, visual vs component, and its complete public surface —
/// properties, events (with signatures), methods, fields — plus the
/// type-level design metadata (DefaultEvent/DefaultProperty/
/// Description/Category/DisplayName). Built from assembly metadata
/// (AssemblyCatalog) — the assembly itself is only loaded by the
/// designer canvas (isolated context) and at run time.
/// Events (names only) is kept for existing callers; EventInfos is
/// the full form and always covers the same set when present.
/// </summary>
public sealed record CustomControlInfo(
    string AssemblyName,
    string FullTypeName,
    bool IsVisual,
    IReadOnlyList<CustomPropertyInfo> Properties,
    IReadOnlyList<string> Events,
    string? AssemblyPath = null,
    IReadOnlyList<CustomEventInfo>? EventInfos = null,
    IReadOnlyList<CustomMethodInfo>? Methods = null,
    IReadOnlyList<CustomFieldInfo>? Fields = null,
    string? DefaultEvent = null,
    string? DefaultProperty = null,
    string? Description = null,
    string? Category = null,
    string? DisplayName = null,
    string? BaseTypeName = null,
    IReadOnlyList<string>? Interfaces = null,
    bool IsAbstract = false,
    bool IsGeneric = false,
    // ToolboxBitmapAttribute (own or inherited): manifest-resource
    // name candidates for the toolbox icon, in preference order,
    // or the image file of the (string) constructor. Null = the
    // control declares no bitmap; the toolbox generates an icon.
    IReadOnlyList<string>? ToolboxBitmapResources = null,
    string? ToolboxBitmapFile = null)
{
    public string ShortTypeName =>
        FullTypeName[(FullTypeName.LastIndexOf('.') + 1)..]
            .Replace('+', '.');

    public string FrmTypeName =>
        CustomControlType.Format(AssemblyName, FullTypeName);

    public CustomPropertyInfo? FindProperty(string name) =>
        Properties.FirstOrDefault(p =>
            p.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Full event descriptors; synthesizes name-only entries
    /// from the legacy Events list when EventInfos is absent.</summary>
    public IReadOnlyList<CustomEventInfo> EffectiveEventInfos =>
        EventInfos ?? Events
            .Select(e => new CustomEventInfo(e, "",
                Array.Empty<CustomParameterInfo>()))
            .ToList();

    public CustomEventInfo? FindEvent(string name) =>
        EffectiveEventInfos.FirstOrDefault(e =>
            e.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    public IReadOnlyList<CustomMethodInfo> FindMethods(string name) =>
        (Methods ?? Array.Empty<CustomMethodInfo>())
            .Where(m => m.Name.Equals(name,
                StringComparison.OrdinalIgnoreCase))
            .ToList();

    public CustomFieldInfo? FindField(string name) =>
        (Fields ?? Array.Empty<CustomFieldInfo>())
            .FirstOrDefault(f => f.Name.Equals(name,
                StringComparison.OrdinalIgnoreCase));
}

/// <summary>
/// Value codec for custom-control properties: inspector text
/// &lt;-&gt; .frm storage &lt;-&gt; generated C# literal, for every
/// property type, with no silent drops.
///
/// .frm storage encoding (the descriptor's TypeName disambiguates):
///   bool / integral / float / enum / OLE color : number
///     (enum stores the ACTUAL value, comment carries the name(s);
///      Int64/UInt64/Decimal keep exact digits in the number text)
///   string / char / DateTime / Guid / TimeSpan / Point / Size /
///   Rectangle / Padding / Version / Uri / alpha-or-named Color /
///   Image-or-Icon file path / any complex type : quoted string
///     holding the invariant-culture TypeConverter representation
///     (ConvertToInvariantString form), so a type VB7 does not know
///     still round-trips and converts back through its converter
///   arrays and collections : quoted string holding a JSON array
///     of item strings (inspector shows one item per line)
///   Nothing (nullable / reference types) : the raw token Nothing
///   Font : BeginProperty block (any property name, not just Font)
/// Empty inspector text means "reset to default" (the session
/// removes the line); `""` sets an empty string, `[]` an empty
/// collection, `(none)` sets Nothing.
/// </summary>
public static class CustomValueCodec
{
    // ---- type-name shape -------------------------------------------------

    // Catalog spelling keeps generic arity: List`1[System.Int32],
    // System.Nullable`1[System.Int32].
    public static bool IsNullableType(string typeName) =>
        (typeName.StartsWith("System.Nullable[",
             StringComparison.Ordinal) ||
         typeName.StartsWith("System.Nullable`1[",
             StringComparison.Ordinal)) &&
        typeName.EndsWith(']');

    public static string UnwrapNullable(string typeName) =>
        IsNullableType(typeName)
            ? typeName[(typeName.IndexOf('[') + 1)..^1] : typeName;

    /// <summary>Generic head without arity: List`1 -&gt; List.</summary>
    public static string GenericHead(string typeName)
    {
        var bracket = typeName.IndexOf('[');
        var head = bracket > 0 ? typeName[..bracket] : typeName;
        var tick = head.IndexOf('`');
        return tick > 0 ? head[..tick] : head;
    }

    public static bool IsArrayType(string typeName) =>
        UnwrapNullable(typeName).EndsWith("[]", StringComparison.Ordinal);

    public static string ArrayElementType(string typeName)
    {
        var t = UnwrapNullable(typeName);
        return t.EndsWith("[]", StringComparison.Ordinal) ? t[..^2] : t;
    }

    private static readonly string[] GenericCollectionHeads =
    {
        "System.Collections.Generic.List",
        "System.Collections.Generic.IList",
        "System.Collections.Generic.ICollection",
        "System.Collections.Generic.IEnumerable",
        "System.Collections.Generic.IReadOnlyList",
        "System.Collections.Generic.IReadOnlyCollection",
        "System.Collections.Generic.HashSet",
        "System.Collections.Generic.SortedSet",
        "System.Collections.Generic.LinkedList",
        "System.Collections.Generic.Queue",
        "System.Collections.Generic.Stack",
        "System.Collections.ObjectModel.Collection",
        "System.Collections.ObjectModel.ReadOnlyCollection",
        "System.Collections.ObjectModel.ObservableCollection",
        "System.ComponentModel.BindingList",
    };

    /// <summary>True for arrays and collection types the inspector
    /// edits as an item list; elementType is the item type name
    /// (System.String for StringCollection, System.Object for
    /// non-generic collections).</summary>
    public static bool IsCollectionType(string typeName,
        out string elementType)
    {
        var t = UnwrapNullable(typeName);
        elementType = "System.Object";
        if (t.EndsWith("[]", StringComparison.Ordinal))
        {
            elementType = t[..^2];
            return true;
        }
        if (t == "System.Collections.Specialized.StringCollection")
        {
            elementType = "System.String";
            return true;
        }
        if (t is "System.Collections.ArrayList" or
            "System.Collections.IList" or
            "System.Collections.ICollection" or
            "System.Collections.IEnumerable")
            return true;
        var bracket = t.IndexOf('[');
        if (bracket > 0 && t.EndsWith(']') &&
            GenericCollectionHeads.Contains(GenericHead(t)))
        {
            elementType = t[(bracket + 1)..^1];
            return true;
        }
        // DesignerSerializationVisibility.Content collection types
        // (ListBox.ObjectCollection, TreeNodeCollection, …) are
        // recognized by the session via the visibility metadata,
        // not by name alone.
        return false;
    }

    public static bool IsCollectionProperty(CustomPropertyInfo property,
        out string elementType)
    {
        if (IsCollectionType(property.TypeName, out elementType))
            return true;
        if (property.SerializationVisibility == "Content" &&
            !IsKnownScalar(UnwrapNullable(property.TypeName)))
        {
            elementType = "System.Object";
            return true;
        }
        return false;
    }

    private static bool IsKnownScalar(string t) => t is
        "System.String" or "System.Char" or "System.Boolean" or
        "System.Byte" or "System.SByte" or "System.Int16" or
        "System.UInt16" or "System.Int32" or "System.UInt32" or
        "System.Int64" or "System.UInt64" or "System.Single" or
        "System.Double" or "System.Decimal" or "System.DateTime" or
        "System.DateTimeOffset" or "System.TimeSpan" or
        "System.Guid" or "System.Drawing.Color" or
        "System.Drawing.Font" or "System.Object";

    /// <summary>Catalog type name -&gt; C# spelling for generated
    /// code: List[System.String] -&gt; List&lt;System.String&gt;,
    /// Outer+Inner -&gt; Outer.Inner, Nullable[T] -&gt; T?.</summary>
    public static string CSharpTypeName(string typeName)
    {
        if (IsNullableType(typeName))
            return CSharpTypeName(UnwrapNullable(typeName)) + "?";
        var bracket = typeName.IndexOf('[');
        if (bracket > 0 && typeName.EndsWith(']') &&
            !typeName.EndsWith("[]", StringComparison.Ordinal))
        {
            var head = typeName[..bracket];
            var tick = head.IndexOf('`');
            if (tick > 0) head = head[..tick];
            var args = SplitTypeArguments(
                typeName[(bracket + 1)..^1]);
            return head.Replace('+', '.') + "<" +
                   string.Join(", ", args.Select(CSharpTypeName)) + ">";
        }
        return typeName.Replace('+', '.');
    }

    private static List<string> SplitTypeArguments(string text)
    {
        var parts = new List<string>();
        var depth = 0;
        var start = 0;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '[') depth++;
            else if (text[i] == ']') depth--;
            else if (text[i] == ',' && depth == 0)
            {
                parts.Add(text[start..i].Trim());
                start = i + 1;
            }
        }
        parts.Add(text[start..].Trim());
        return parts;
    }

    /// <summary>VB stub type spelling (see CustomParameterInfo).</summary>
    public static string VbTypeNameFor(string typeName)
    {
        var t = UnwrapNullable(typeName);
        if (t.EndsWith("[]", StringComparison.Ordinal))
            return VbTypeNameFor(t[..^2]);
        return t switch
        {
            "System.Boolean" => "Boolean",
            "System.Byte" => "Byte",
            "System.SByte" or "System.Int16" => "Integer",
            "System.UInt16" or "System.Int32" => "Long",
            "System.UInt32" or "System.Int64" or "System.UInt64" =>
                "Variant",
            "System.Single" => "Single",
            "System.Double" or "System.Decimal" => "Double",
            "System.String" or "System.Char" => "String",
            "System.DateTime" or "System.DateTimeOffset" => "Date",
            "System.Object" => "Object",
            _ => "Object",
        };
    }

    // ---- inspector text -> .frm value ------------------------------------

    public static bool IsNothingText(string text) =>
        text.Equals("(none)", StringComparison.OrdinalIgnoreCase) ||
        text.Equals("Nothing", StringComparison.OrdinalIgnoreCase) ||
        text.Equals("null", StringComparison.OrdinalIgnoreCase);

    public static bool IsNothing(FrmValue? value) =>
        value is FrmValue.Raw raw &&
        raw.Text.Equals("Nothing", StringComparison.OrdinalIgnoreCase);

    /// <summary>Parse inspector text for a custom property. Throws
    /// FormatException with a user-readable message. The caller
    /// handles empty text (reset) before calling.</summary>
    public static FrmValue ParseInspectorText(
        CustomPropertyInfo property, string text, out string? comment)
    {
        comment = null;
        text = text.Trim();
        var type = UnwrapNullable(property.TypeName);
        var nullable = IsNullableType(property.TypeName);

        // (none)/Nothing/null for nullable and reference types.
        // A non-nullable value type (int, enum, Color, Point…)
        // rejects it below as a bad value.
        if (IsNothingText(text) &&
            (nullable || property.TypeIsValueType != true &&
             !IsValueTypeName(type) && !property.IsEnum))
            return new FrmValue.Raw("Nothing");

        if (IsCollectionProperty(property, out _))
            return new FrmValue.String(
                EncodeCollectionItems(ParseCollectionText(text)));

        if (property.IsEnum)
        {
            var value = ParseEnumValue(property, text);
            comment = EnumNamesFor(property, value);
            return NumberExact(value.ToString(CultureInfo.InvariantCulture));
        }

        switch (type)
        {
            case "System.String":
            case "System.Object":
                return new FrmValue.String(Unquote(text));
            case "System.Char":
            {
                var s = Unquote(text);
                if (s.Length == 2 && s[0] == '\\')
                    s = s[1] switch
                    {
                        'n' => "\n", 'r' => "\r", 't' => "\t",
                        '0' => "\0", _ => s[1].ToString(),
                    };
                if (s.Length != 1)
                    throw new FormatException(
                        $"{property.Name}: expected a single character, got '{text}'");
                return new FrmValue.String(s);
            }
            case "System.Boolean":
                if (text.Equals("True", StringComparison.OrdinalIgnoreCase) ||
                    text is "-1" or "1")
                    return FrmValue.Number.OfBool(true);
                if (text.Equals("False", StringComparison.OrdinalIgnoreCase) ||
                    text == "0")
                    return FrmValue.Number.OfBool(false);
                throw new FormatException(
                    $"{property.Name}: expected True or False, got '{text}'");
            case "System.Drawing.Color":
                return ParseColorValue(property, text, out comment);
            case "System.DateTime":
                if (DateTime.TryParse(text, CultureInfo.InvariantCulture,
                        DateTimeStyles.RoundtripKind, out var dt))
                    return new FrmValue.String(
                        dt.ToString("o", CultureInfo.InvariantCulture));
                throw Bad(property, "a date/time (e.g. 2026-01-02 03:04:05)", text);
            case "System.DateTimeOffset":
                if (DateTimeOffset.TryParse(text,
                        CultureInfo.InvariantCulture,
                        DateTimeStyles.None, out var dto))
                    return new FrmValue.String(
                        dto.ToString("o", CultureInfo.InvariantCulture));
                throw Bad(property, "a date/time with offset", text);
            case "System.TimeSpan":
                if (TimeSpan.TryParse(text, CultureInfo.InvariantCulture,
                        out var ts))
                    return new FrmValue.String(
                        ts.ToString("c", CultureInfo.InvariantCulture));
                throw Bad(property, "a duration (e.g. 01:30:00)", text);
            case "System.Guid":
                if (Guid.TryParse(text, out var guid))
                    return new FrmValue.String(guid.ToString("D"));
                throw Bad(property, "a GUID", text);
            case "System.Version":
                if (Version.TryParse(text, out var version))
                    return new FrmValue.String(version.ToString());
                throw Bad(property, "a version (e.g. 1.2.3.4)", text);
            case "System.Drawing.Point":
            case "System.Drawing.Size":
                return new FrmValue.String(
                    CanonicalInts(property, text, 2));
            case "System.Drawing.PointF":
            case "System.Drawing.SizeF":
                return new FrmValue.String(
                    CanonicalFloats(property, text, 2));
            case "System.Drawing.Rectangle":
                return new FrmValue.String(
                    CanonicalInts(property, text, 4));
            case "System.Drawing.RectangleF":
                return new FrmValue.String(
                    CanonicalFloats(property, text, 4));
            case "System.Windows.Forms.Padding":
            {
                var parts = SplitNumbers(text);
                if (parts.Length is 1 or 4 &&
                    parts.All(p => int.TryParse(p, NumberStyles.Integer,
                        CultureInfo.InvariantCulture, out _)))
                    return new FrmValue.String(string.Join(", ",
                        parts.Select(p => int.Parse(p,
                            CultureInfo.InvariantCulture)
                            .ToString(CultureInfo.InvariantCulture))));
                throw Bad(property,
                    "padding (one value, or left, top, right, bottom)", text);
            }
            case "System.Byte" or "System.SByte" or "System.Int16" or
                 "System.UInt16" or "System.Int32" or "System.UInt32" or
                 "System.Int64" or "System.UInt64":
                return ParseIntegral(property, type, text);
            case "System.Single" or "System.Double" or "System.Decimal":
            {
                var body = text.TrimEnd('F', 'f', 'D', 'd', 'M', 'm');
                var ok = type == "System.Decimal"
                    ? decimal.TryParse(body, NumberStyles.Float,
                        CultureInfo.InvariantCulture, out _)
                    : double.TryParse(body, NumberStyles.Float,
                        CultureInfo.InvariantCulture, out _);
                if (!ok) throw Bad(property, "a number", text);
                return NumberExact(body);
            }
            default:
                // Complex type: keep the invariant TypeConverter
                // string verbatim — never drop the value. A quoted
                // text is unquoted so "(none)"-like values survive.
                return new FrmValue.String(Unquote(text));
        }
    }

    private static FormatException Bad(CustomPropertyInfo property,
        string expected, string text) =>
        new($"{property.Name}: expected {expected}, got '{text}'");

    private static bool IsValueTypeName(string type) =>
        IsKnownScalar(type) && type is not ("System.String" or
            "System.Object" or "System.Drawing.Font") ||
        type.StartsWith("System.Drawing.", StringComparison.Ordinal) &&
        type is not ("System.Drawing.Image" or "System.Drawing.Bitmap" or
                     "System.Drawing.Icon" or "System.Drawing.Cursor" or
                     "System.Drawing.Font");

    private static FrmValue.Number NumberExact(string sourceText) =>
        new(double.TryParse(sourceText, NumberStyles.Float,
                CultureInfo.InvariantCulture, out var v) ? v : 0,
            sourceText);

    private static string Unquote(string text) =>
        text.Length >= 2 && text[0] == '"' && text[^1] == '"'
            ? text[1..^1].Replace("\"\"", "\"")
            : text;

    private static string[] SplitNumbers(string text) =>
        text.Split(new[] { ',', ';', ' ' },
            StringSplitOptions.RemoveEmptyEntries |
            StringSplitOptions.TrimEntries);

    private static string CanonicalInts(CustomPropertyInfo property,
        string text, int count)
    {
        var parts = SplitNumbers(text);
        if (parts.Length != count || parts.Any(p =>
                !int.TryParse(p, NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out _)))
            throw Bad(property,
                $"{count} integers separated by commas", text);
        return string.Join(", ", parts.Select(p =>
            int.Parse(p, CultureInfo.InvariantCulture)
                .ToString(CultureInfo.InvariantCulture)));
    }

    private static string CanonicalFloats(CustomPropertyInfo property,
        string text, int count)
    {
        var parts = SplitNumbers(text);
        if (parts.Length != count || parts.Any(p =>
                !float.TryParse(p, NumberStyles.Float,
                    CultureInfo.InvariantCulture, out _)))
            throw Bad(property,
                $"{count} numbers separated by commas", text);
        return string.Join(", ", parts.Select(p =>
            float.Parse(p, CultureInfo.InvariantCulture)
                .ToString("R", CultureInfo.InvariantCulture)));
    }

    private static FrmValue ParseIntegral(CustomPropertyInfo property,
        string type, string text)
    {
        var body = text.Trim();
        // VB6 hex/octal spellings stay accepted.
        if (body.StartsWith("&H", StringComparison.OrdinalIgnoreCase) &&
            long.TryParse(body[2..], NumberStyles.HexNumber,
                CultureInfo.InvariantCulture, out var hex))
            body = hex.ToString(CultureInfo.InvariantCulture);
        var (min, max) = type switch
        {
            "System.Byte" => ((decimal)byte.MinValue, (decimal)byte.MaxValue),
            "System.SByte" => ((decimal)sbyte.MinValue, (decimal)sbyte.MaxValue),
            "System.Int16" => ((decimal)short.MinValue, (decimal)short.MaxValue),
            "System.UInt16" => ((decimal)ushort.MinValue, (decimal)ushort.MaxValue),
            "System.Int32" => ((decimal)int.MinValue, (decimal)int.MaxValue),
            "System.UInt32" => ((decimal)uint.MinValue, (decimal)uint.MaxValue),
            "System.Int64" => ((decimal)long.MinValue, (decimal)long.MaxValue),
            _ => ((decimal)ulong.MinValue, (decimal)ulong.MaxValue),
        };
        if (!decimal.TryParse(body, NumberStyles.Integer,
                CultureInfo.InvariantCulture, out var value) ||
            value < min || value > max)
            throw Bad(property, $"an integer in {type} range", text);
        return NumberExact(
            value.ToString("0", CultureInfo.InvariantCulture));
    }

    public static long ParseEnumValue(CustomPropertyInfo property,
        string text)
    {
        text = text.Trim();
        var values = property.EffectiveEnumValues;
        // "2 - Round" / "-1 - None": the number is the actual value.
        var dash = text.IndexOf(" - ", StringComparison.Ordinal);
        if (dash > 0 && long.TryParse(text[..dash].Trim(),
                NumberStyles.Integer, CultureInfo.InvariantCulture,
                out var byNumber))
            return byNumber;
        if (long.TryParse(text, NumberStyles.Integer,
                CultureInfo.InvariantCulture, out var plain))
            return plain;
        // Name, or flags combination "A, B" / "A | B".
        long combined = 0;
        var parts = text.Split(new[] { ',', '|' },
            StringSplitOptions.RemoveEmptyEntries |
            StringSplitOptions.TrimEntries);
        if (parts.Length == 0)
            throw Bad(property, "an enum value", text);
        foreach (var part in parts)
        {
            var match = values.FirstOrDefault(v =>
                v.Name.Equals(part, StringComparison.OrdinalIgnoreCase));
            if (match is null)
                throw new FormatException(
                    $"{property.Name}: '{part}' is not a value of " +
                    $"{property.TypeName} ({string.Join(", ", values.Select(v => v.Name))})");
            combined |= match.Value;
        }
        return combined;
    }

    /// <summary>Name(s) for an enum numeric value: exact member, or
    /// flags decomposition, or null when unnamed.</summary>
    public static string? EnumNamesFor(CustomPropertyInfo property,
        long value)
    {
        var values = property.EffectiveEnumValues;
        var exact = values.FirstOrDefault(v => v.Value == value);
        if (exact is not null) return exact.Name;
        if (!property.IsFlagsEnum || value == 0) return null;
        var remaining = value;
        var names = new List<string>();
        foreach (var member in values
                     .Where(v => v.Value != 0 &&
                                 (v.Value & (v.Value - 1)) == 0)
                     .OrderByDescending(v => v.Value))
        {
            if ((remaining & member.Value) == member.Value)
            {
                names.Add(member.Name);
                remaining &= ~member.Value;
            }
        }
        return remaining == 0 && names.Count > 0
            ? string.Join(", ", names.Reverse<string>())
            : null;
    }

    private static readonly HashSet<string> KnownColorNames = new(
        ("ActiveBorder,ActiveCaption,ActiveCaptionText,AppWorkspace," +
         "Control,ControlDark,ControlDarkDark,ControlLight," +
         "ControlLightLight,ControlText,Desktop,GrayText,Highlight," +
         "HighlightText,HotTrack,InactiveBorder,InactiveCaption," +
         "InactiveCaptionText,Info,InfoText,Menu,MenuText,ScrollBar," +
         "Window,WindowFrame,WindowText,Transparent,AliceBlue," +
         "AntiqueWhite,Aqua,Aquamarine,Azure,Beige,Bisque,Black," +
         "BlanchedAlmond,Blue,BlueViolet,Brown,BurlyWood,CadetBlue," +
         "Chartreuse,Chocolate,Coral,CornflowerBlue,Cornsilk,Crimson," +
         "Cyan,DarkBlue,DarkCyan,DarkGoldenrod,DarkGray,DarkGreen," +
         "DarkKhaki,DarkMagenta,DarkOliveGreen,DarkOrange,DarkOrchid," +
         "DarkRed,DarkSalmon,DarkSeaGreen,DarkSlateBlue,DarkSlateGray," +
         "DarkTurquoise,DarkViolet,DeepPink,DeepSkyBlue,DimGray," +
         "DodgerBlue,Firebrick,FloralWhite,ForestGreen,Fuchsia," +
         "Gainsboro,GhostWhite,Gold,Goldenrod,Gray,Green,GreenYellow," +
         "Honeydew,HotPink,IndianRed,Indigo,Ivory,Khaki,Lavender," +
         "LavenderBlush,LawnGreen,LemonChiffon,LightBlue,LightCoral," +
         "LightCyan,LightGoldenrodYellow,LightGray,LightGreen," +
         "LightPink,LightSalmon,LightSeaGreen,LightSkyBlue," +
         "LightSlateGray,LightSteelBlue,LightYellow,Lime,LimeGreen," +
         "Linen,Magenta,Maroon,MediumAquamarine,MediumBlue," +
         "MediumOrchid,MediumPurple,MediumSeaGreen,MediumSlateBlue," +
         "MediumSpringGreen,MediumTurquoise,MediumVioletRed," +
         "MidnightBlue,MintCream,MistyRose,Moccasin,NavajoWhite,Navy," +
         "OldLace,Olive,OliveDrab,Orange,OrangeRed,Orchid," +
         "PaleGoldenrod,PaleGreen,PaleTurquoise,PaleVioletRed," +
         "PapayaWhip,PeachPuff,Peru,Pink,Plum,PowderBlue,Purple,Red," +
         "RosyBrown,RoyalBlue,SaddleBrown,Salmon,SandyBrown,SeaGreen," +
         "SeaShell,Sienna,Silver,SkyBlue,SlateBlue,SlateGray,Snow," +
         "SpringGreen,SteelBlue,Tan,Teal,Thistle,Tomato,Turquoise," +
         "Violet,Wheat,White,WhiteSmoke,Yellow,YellowGreen,ButtonFace," +
         "ButtonHighlight,ButtonShadow,GradientActiveCaption," +
         "GradientInactiveCaption,MenuBar,MenuHighlight,RebeccaPurple")
        .Split(','), StringComparer.OrdinalIgnoreCase);

    private static FrmValue ParseColorValue(CustomPropertyInfo property,
        string text, out string? comment)
    {
        comment = null;
        // #AARRGGBB with real alpha: OLE cannot hold it, keep text.
        if (text.StartsWith('#') && text.Length == 9 &&
            uint.TryParse(text[1..], NumberStyles.HexNumber,
                CultureInfo.InvariantCulture, out var argb))
        {
            if ((argb >> 24) == 0xFF)
            {
                var ole = (int)((argb & 0xFF) << 16 |
                                (argb & 0xFF00) |
                                ((argb >> 16) & 0xFF));
                return new FrmValue.Number(ole, FormatOle(ole));
            }
            return new FrmValue.String(
                "#" + argb.ToString("X8", CultureInfo.InvariantCulture));
        }
        if (KnownColorNames.Contains(text))
        {
            var canonical = KnownColorNames.First(n =>
                n.Equals(text, StringComparison.OrdinalIgnoreCase));
            comment = canonical;
            return new FrmValue.String(canonical);
        }
        // VB6 forms: &H00BBGGRR&, #RRGGBB, vbRed, decimal OLE.
        var oleValue = ParseOleColor(property, text);
        return new FrmValue.Number(oleValue, FormatOle(oleValue));
    }

    public static string FormatOle(int ole) =>
        "&H" + unchecked((uint)ole).ToString("X8",
            CultureInfo.InvariantCulture) + "&";

    private static int ParseOleColor(CustomPropertyInfo property,
        string text)
    {
        text = text.Trim();
        var vbNames = new Dictionary<string, int>(
            StringComparer.OrdinalIgnoreCase)
        {
            ["vbBlack"] = 0x000000, ["vbRed"] = 0x0000FF,
            ["vbGreen"] = 0x00FF00, ["vbYellow"] = 0x00FFFF,
            ["vbBlue"] = 0xFF0000, ["vbMagenta"] = 0xFF00FF,
            ["vbCyan"] = 0xFFFF00, ["vbWhite"] = 0xFFFFFF,
        };
        if (vbNames.TryGetValue(text, out var named)) return named;
        if (text.StartsWith('#') && text.Length == 7 &&
            int.TryParse(text[1..], NumberStyles.HexNumber,
                CultureInfo.InvariantCulture, out var rgb))
            return ((rgb >> 16) & 0xFF) | (rgb & 0xFF00) |
                   ((rgb & 0xFF) << 16);
        var body = text.EndsWith('&') ? text[..^1] : text;
        if (body.StartsWith("&H", StringComparison.OrdinalIgnoreCase) &&
            uint.TryParse(body[2..], NumberStyles.HexNumber,
                CultureInfo.InvariantCulture, out var hex))
            return unchecked((int)hex);
        if (long.TryParse(body, NumberStyles.Integer,
                CultureInfo.InvariantCulture, out var dec))
            return unchecked((int)dec);
        throw Bad(property,
            "a color (&H00BBGGRR&, #RRGGBB, #AARRGGBB, Red, vbRed…)",
            text);
    }

    // ---- collections ------------------------------------------------------

    public static string EncodeCollectionItems(
        IReadOnlyList<string> items) =>
        JsonSerializer.Serialize(items);

    /// <summary>Stored collection string -&gt; items; null when the
    /// stored value is not a collection encoding.</summary>
    public static IReadOnlyList<string>? DecodeCollectionItems(
        FrmValue? value)
    {
        if (value is not FrmValue.String s) return null;
        try
        {
            return JsonSerializer.Deserialize<List<string>>(s.Value);
        }
        catch (JsonException)
        {
            return null;
        }
    }

    /// <summary>Inspector collection text: one item per line, or a
    /// JSON array, or [] for empty.</summary>
    public static IReadOnlyList<string> ParseCollectionText(string text)
    {
        text = text.Trim();
        if (text is "[]" or "(empty)") return Array.Empty<string>();
        if (text.StartsWith('['))
        {
            try
            {
                return JsonSerializer.Deserialize<List<string>>(text)
                       ?? new List<string>();
            }
            catch (JsonException ex)
            {
                throw new FormatException(
                    "collection: expected one item per line or a " +
                    $"JSON array of strings ({ex.Message.Split('\n')[0]})");
            }
        }
        return text.Split('\n')
            .Select(line => line.TrimEnd('\r'))
            .Where(line => line.Length > 0)
            .ToList();
    }

    // ---- .frm value -> inspector text --------------------------------------

    public static string FormatInspectorText(
        CustomPropertyInfo property, FrmValue? value)
    {
        if (value is null) return "";
        if (IsNothing(value)) return "(none)";
        var type = UnwrapNullable(property.TypeName);
        if (IsCollectionProperty(property, out _) &&
            DecodeCollectionItems(value) is { } items)
            return items.Count == 0 ? "[]" : string.Join("\n", items);
        if (property.IsEnum && value is FrmValue.Number enumNumber)
        {
            var v = (long)enumNumber.Value;
            var names = EnumNamesFor(property, v);
            return names is null
                ? enumNumber.SourceText
                : $"{v} - {names}";
        }
        return value switch
        {
            FrmValue.String s => type == "System.String" &&
                                 s.Value.Length == 0
                ? "\"\""
                : s.Value,
            FrmValue.Number n => type == "System.Boolean"
                ? n.Value != 0 ? "True" : "False"
                : type == "System.Drawing.Color"
                    ? FormatOle((int)n.Value)
                    : n.SourceText,
            FrmValue.FrxReference f => $"\"{f.File}\":{f.Offset}",
            FrmValue.Raw r => r.Text,
            _ => "",
        };
    }

    // ---- .frm value -> generated C# literal --------------------------------
    //
    // For WinForms codegen (parent-owned): replace the hand-rolled
    // CustomLiteral switch with
    //   CustomValueCodec.CSharpLiteral(descriptor, property)
    // It returns null only for BeginProperty blocks (Font: emit via
    // the font-block path, generalized to any property name) and
    // .frx references. DesignerSerializationVisibility.Content
    // collections that are read-only (Items, Nodes, …) must NOT be
    // assigned: codegen should emit Clear()+Add per item using
    // DecodeCollectionItems(property.Value) instead.

    public static string? CSharpLiteral(CustomPropertyInfo property,
        FrmProperty frmProperty)
    {
        if (frmProperty.IsBlock) return null;
        return CSharpLiteral(property, frmProperty.Value);
    }

    public static string? CSharpLiteral(CustomPropertyInfo property,
        FrmValue? value)
    {
        if (value is null || value is FrmValue.FrxReference) return null;
        if (IsNothing(value)) return "null";
        var type = UnwrapNullable(property.TypeName);
        var csType = CSharpTypeName(property.TypeName);

        if (IsCollectionProperty(property, out var elementType) &&
            DecodeCollectionItems(value) is { } items)
        {
            var literals = items.Select(item =>
                ElementLiteral(elementType, item));
            var joined = string.Join(", ", literals);
            if (type.EndsWith("[]", StringComparison.Ordinal))
                return $"new {CSharpTypeName(elementType)}[] " +
                       $"{{ {joined} }}";
            var head = GenericHead(type);
            var concrete = head switch
            {
                "System.Collections.Generic.IList" or
                "System.Collections.Generic.ICollection" or
                "System.Collections.Generic.IEnumerable" or
                "System.Collections.Generic.IReadOnlyList" or
                "System.Collections.Generic.IReadOnlyCollection" =>
                    $"System.Collections.Generic.List<{CSharpTypeName(elementType)}>",
                "System.Collections.IList" or
                "System.Collections.ICollection" or
                "System.Collections.IEnumerable" =>
                    "System.Collections.ArrayList",
                _ => CSharpTypeName(type),
            };
            // Queue/Stack have no Add for collection initializers.
            if (head is "System.Collections.Generic.Queue" or
                "System.Collections.Generic.Stack")
                return $"new {concrete}(new " +
                       $"{CSharpTypeName(elementType)}[] {{ {joined} }})";
            return $"new {concrete} {{ {joined} }}";
        }

        if (property.IsEnum && value is FrmValue.Number enumNumber)
        {
            var v = (long)enumNumber.Value;
            var names = EnumNamesFor(property, v);
            if (names is not null)
                return string.Join(" | ", names
                    .Split(new[] { ", " }, StringSplitOptions.None)
                    .Select(n => $"{CSharpTypeName(type)}.{n}"));
            return $"({CSharpTypeName(type)}){enumNumber.SourceText}";
        }

        switch (value)
        {
            case FrmValue.String text:
                return StringLiteralFor(property, type, csType, text.Value);
            case FrmValue.Number number:
                return NumberLiteralFor(property, type, number);
            case FrmValue.Raw raw:
                // Hand-written .frm token: keep verbatim for scalar
                // types (e.g. an enum member name typed by hand).
                return type is "System.String" or "System.Object"
                    ? Quote(raw.Text)
                    : raw.Text;
            default:
                return null;
        }
    }

    private static string ElementLiteral(string elementType, string item)
    {
        var t = UnwrapNullable(elementType);
        return t switch
        {
            "System.String" or "System.Object" => Quote(item),
            "System.Boolean" =>
                item.Equals("True", StringComparison.OrdinalIgnoreCase) ||
                item is "-1" or "1" ? "true" : "false",
            "System.Char" => CharLiteral(item),
            "System.Byte" or "System.SByte" or "System.Int16" or
            "System.UInt16" or "System.Int32" =>
                long.TryParse(item, NumberStyles.Integer,
                    CultureInfo.InvariantCulture, out var i)
                    ? i.ToString(CultureInfo.InvariantCulture)
                    : Quote(item),
            "System.UInt32" => item + "U",
            "System.Int64" => item + "L",
            "System.UInt64" => item + "UL",
            "System.Single" => item + "F",
            "System.Double" => item,
            "System.Decimal" => item + "M",
            _ => ConverterLiteral(elementType, item),
        };
    }

    private static string? NumberLiteralFor(CustomPropertyInfo property,
        string type, FrmValue.Number number)
    {
        var source = number.SourceText;
        return type switch
        {
            "System.Boolean" => number.Value != 0 ? "true" : "false",
            "System.Drawing.Color" =>
                $"VB7.WinForms.VbConvert.FromOle({(int)number.Value})",
            "System.Byte" or "System.SByte" or "System.Int16" or
            "System.UInt16" or "System.Int32" => source,
            "System.UInt32" => source + "U",
            "System.Int64" => source + "L",
            "System.UInt64" => source + "UL",
            "System.Single" => source + "F",
            "System.Double" => source,
            "System.Decimal" => source + "M",
            "System.String" => Quote(source),
            "System.Object" => source,
            "System.Char" => CharLiteral(
                ((char)(int)number.Value).ToString()),
            _ => property.IsEnum
                ? $"({CSharpTypeName(type)}){source}"
                : ConverterLiteral(property.TypeName, source),
        };
    }

    private static string StringLiteralFor(CustomPropertyInfo property,
        string type, string csType, string text)
    {
        switch (type)
        {
            case "System.String":
            case "System.Object":
                return Quote(text);
            case "System.Char":
                return CharLiteral(text);
            case "System.Boolean":
                return text.Equals("True",
                    StringComparison.OrdinalIgnoreCase) ? "true" : "false";
            case "System.Drawing.Color":
                if (text.StartsWith('#') && text.Length == 9)
                    return $"System.Drawing.Color.FromArgb(" +
                           $"unchecked((int)0x{text[1..]}))";
                if (text.StartsWith('#') && text.Length == 7)
                    return $"System.Drawing.Color.FromArgb(" +
                           $"0xFF{text[1..]})";
                return $"System.Drawing.Color.FromName({Quote(text)})";
            case "System.DateTime":
                return $"System.DateTime.Parse({Quote(text)}, " +
                       "System.Globalization.CultureInfo.InvariantCulture, " +
                       "System.Globalization.DateTimeStyles.RoundtripKind)";
            case "System.DateTimeOffset":
                return $"System.DateTimeOffset.Parse({Quote(text)}, " +
                       "System.Globalization.CultureInfo.InvariantCulture)";
            case "System.TimeSpan":
                return $"System.TimeSpan.Parse({Quote(text)}, " +
                       "System.Globalization.CultureInfo.InvariantCulture)";
            case "System.Guid":
                return $"System.Guid.Parse({Quote(text)})";
            case "System.Version":
                return $"System.Version.Parse({Quote(text)})";
            case "System.Uri":
                return $"new System.Uri({Quote(text)}, " +
                       "System.UriKind.RelativeOrAbsolute)";
            case "System.Drawing.Point":
            case "System.Drawing.Size":
            case "System.Drawing.PointF":
            case "System.Drawing.SizeF":
            case "System.Drawing.Rectangle":
            case "System.Drawing.RectangleF":
            case "System.Windows.Forms.Padding":
                return $"new {CSharpTypeName(type)}({text})";
            case "System.Drawing.Font":
                return FontLiteral(text);
            case "System.Drawing.Image":
            case "System.Drawing.Bitmap":
                // Stored as a file path (VS would embed a resource;
                // VB7 keeps the path visible in the .frm).
                return $"System.Drawing.Image.FromFile({Quote(text)})";
            case "System.Drawing.Icon":
                return $"new System.Drawing.Icon({Quote(text)})";
            case "System.Windows.Forms.Cursor":
                return $"new System.Windows.Forms.Cursor({Quote(text)})";
            case "System.Byte" or "System.SByte" or "System.Int16" or
                 "System.UInt16" or "System.Int32" or "System.UInt32" or
                 "System.Int64" or "System.UInt64" or "System.Single" or
                 "System.Double" or "System.Decimal":
                // Numeric stored as string by a hand edit.
                return NumberLiteralFor(property, type,
                    NumberExact(text))!;
            default:
                if (property.IsEnum)
                {
                    // Enum stored by name.
                    var names = text.Split(new[] { ',', '|' },
                        StringSplitOptions.RemoveEmptyEntries |
                        StringSplitOptions.TrimEntries);
                    return string.Join(" | ", names.Select(n =>
                        $"{CSharpTypeName(type)}.{n}"));
                }
                return ConverterLiteral(property.TypeName, text,
                    property.TypeConverterTypeName);
        }
    }

    /// <summary>Convert an invariant string back through the type's
    /// TypeConverter at run time — the universal fallback that keeps
    /// complex property types working without VB7 knowing them.</summary>
    public static string ConverterLiteral(string typeName, string text,
        string? converterTypeName = null)
    {
        var csType = CSharpTypeName(typeName);
        var converter = converterTypeName is not null
            ? $"new {CSharpTypeName(converterTypeName)}()"
            : $"System.ComponentModel.TypeDescriptor" +
              $".GetConverter(typeof({csType}))";
        return $"({csType}){converter}" +
               $".ConvertFromInvariantString({Quote(text)})";
    }

    private static string FontLiteral(string text)
    {
        // "Segoe UI, 9, Bold, Italic" (string form; the block form
        // is the normal .frm storage).
        var parts = text.Split(',').Select(p => p.Trim())
            .Where(p => p.Length > 0).ToList();
        var name = parts.Count > 0 ? parts[0] : "Segoe UI";
        var size = parts.Count > 1 && float.TryParse(parts[1],
                NumberStyles.Float, CultureInfo.InvariantCulture,
                out var parsed)
            ? parsed.ToString("R", CultureInfo.InvariantCulture)
            : "9";
        var styles = parts.Skip(2)
            .Where(p => p is "Bold" or "Italic" or "Underline" or
                        "Strikethrough" or "Strikeout")
            .Select(p => "System.Drawing.FontStyle." +
                         (p == "Strikethrough" ? "Strikeout" : p))
            .ToList();
        var style = styles.Count == 0
            ? "System.Drawing.FontStyle.Regular"
            : string.Join(" | ", styles);
        return $"new System.Drawing.Font({Quote(name)}, {size}F, {style})";
    }

    public static string Quote(string text)
    {
        var sb = new StringBuilder("\"");
        foreach (var c in text)
        {
            switch (c)
            {
                case '"': sb.Append("\\\""); break;
                case '\\': sb.Append("\\\\"); break;
                case '\n': sb.Append("\\n"); break;
                case '\r': sb.Append("\\r"); break;
                case '\t': sb.Append("\\t"); break;
                default:
                    if (c < ' ')
                        sb.Append("\\u")
                          .Append(((int)c).ToString("X4",
                              CultureInfo.InvariantCulture));
                    else sb.Append(c);
                    break;
            }
        }
        return sb.Append('"').ToString();
    }

    private static string CharLiteral(string text)
    {
        if (text.Length == 0) return "'\\0'";
        var c = text[0];
        return c switch
        {
            '\'' => "'\\''",
            '\\' => "'\\\\'",
            '\n' => "'\\n'",
            '\r' => "'\\r'",
            '\t' => "'\\t'",
            '\0' => "'\\0'",
            _ => $"'{c}'",
        };
    }
}
