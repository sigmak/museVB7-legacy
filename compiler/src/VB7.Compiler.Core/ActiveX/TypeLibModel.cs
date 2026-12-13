namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// ActiveX (OCX) type-library model (real hosting, 2026-12-13).
//
// This is the headless heart of OCX support: everything downstream of
// the model — wrapper generation, Object Inspector rows, event stub
// signatures, bitness decisions, .frm property application — is pure
// data transformation and is tested on Linux with fixture models.
// Only two things need Windows: filling the model from a real .ocx
// (TypeLibReader, COM ITypeLib APIs) and hosting the control itself
// (VB7.WinForms.VbAxHost, AxHost + IDispatch).
//
// The model deliberately mirrors what VB6 shows for an OCX control:
// one coclass, its default (dispatch) interface split into
// properties and methods, and its default source (event) interface.
// ---------------------------------------------------------------------

/// <summary>COM VARTYPE of a property/parameter/return value, reduced
/// to the kinds VB6 controls actually use. The numeric values are the
/// real VT_* constants so the generated wrapper can pass them to the
/// runtime host as marshaling hints.</summary>
public enum AxVarType
{
    Empty = 0,      // VT_EMPTY (void return)
    Null = 1,       // VT_NULL
    Short = 2,      // VT_I2  (VB6 Integer)
    Long = 3,       // VT_I4  (VB6 Long)
    Single = 4,     // VT_R4
    Double = 5,     // VT_R8
    Currency = 6,   // VT_CY
    Date = 7,       // VT_DATE
    String = 8,     // VT_BSTR
    Dispatch = 9,   // VT_DISPATCH
    Error = 10,     // VT_ERROR
    Boolean = 11,   // VT_BOOL
    Variant = 12,   // VT_VARIANT
    Unknown = 13,   // VT_UNKNOWN
    Decimal = 14,   // VT_DECIMAL
    Byte = 17,      // VT_UI1 (VB6 Byte)
    UInt16 = 18,    // VT_UI2
    UInt32 = 19,    // VT_UI4 (OLE_COLOR is usually this)
    Int64 = 20,     // VT_I8
    UInt64 = 21,    // VT_UI8
    Int = 22,       // VT_INT
    UInt = 23,      // VT_UINT
}

/// <summary>One typed slot: property type, parameter type, or return
/// type. TypeName carries the typedef/enum/interface name when the
/// type library named one (e.g. "OLE_COLOR", "IFontDisp",
/// "MSFlexGridLib.ScrollBarsSettings"); it is documentation for the
/// inspector, the facade still uses the underlying VARTYPE.</summary>
public sealed record AxType(
    AxVarType Kind,
    string? TypeName = null,
    bool ByRef = false,
    bool IsArray = false)
{
    public static readonly AxType Void = new(AxVarType.Empty);
    public static readonly AxType Variant = new(AxVarType.Variant);
    public static readonly AxType String = new(AxVarType.String);
    public static readonly AxType Long = new(AxVarType.Long);
    public static readonly AxType Boolean = new(AxVarType.Boolean);

    /// <summary>C# type of the generated facade member. VB6 Integer
    /// and Long are both C# int in VB7 (see CodeGen), so every
    /// integral VARTYPE up to 32 bits maps to int; Single widens to
    /// double so VB6 numeric literals/variables assign without casts.
    /// Object-ish kinds (dispatch/unknown/variant/array) are object.</summary>
    public string CSharpType => IsArray ? "object" : Kind switch
    {
        AxVarType.Short or AxVarType.Long or AxVarType.Byte or
        AxVarType.UInt16 or AxVarType.UInt32 or AxVarType.Int or
        AxVarType.UInt or AxVarType.Error => "int",
        AxVarType.Int64 or AxVarType.UInt64 => "long",
        AxVarType.Single or AxVarType.Double => "double",
        AxVarType.Boolean => "bool",
        AxVarType.String => "string",
        AxVarType.Date => "System.DateTime",
        AxVarType.Currency or AxVarType.Decimal => "decimal",
        AxVarType.Empty => "void",
        _ => "object",
    };

    /// <summary>VB6 type name for handler stubs / inspector text.</summary>
    public string VbTypeName => IsArray ? "Variant" : Kind switch
    {
        AxVarType.Short => "Integer",
        AxVarType.Long or AxVarType.Int or AxVarType.UInt32 or
        AxVarType.UInt or AxVarType.Error => "Long",
        AxVarType.Single => "Single",
        AxVarType.Double => "Double",
        AxVarType.Currency => "Currency",
        AxVarType.Date => "Date",
        AxVarType.String => "String",
        AxVarType.Boolean => "Boolean",
        AxVarType.Byte or AxVarType.UInt16 => "Byte",
        AxVarType.Decimal => "Variant",
        AxVarType.Dispatch or AxVarType.Unknown => "Object",
        _ => "Variant",
    };

    /// <summary>True for OLE_COLOR-typed values (inspector color row,
    /// .frm &amp;H…&amp; storage).</summary>
    public bool IsColor =>
        TypeName is not null &&
        (TypeName.Equals("OLE_COLOR", StringComparison.OrdinalIgnoreCase) ||
         TypeName.EndsWith(".OLE_COLOR", StringComparison.OrdinalIgnoreCase));

    public bool IsFont =>
        TypeName is not null &&
        (TypeName.Contains("Font", StringComparison.OrdinalIgnoreCase));

    public bool IsPicture =>
        TypeName is not null &&
        (TypeName.Contains("Picture", StringComparison.OrdinalIgnoreCase));
}

/// <summary>One method/event/indexed-property parameter.</summary>
public sealed record AxParameter(
    string Name,
    AxType Type,
    bool Optional = false,
    object? DefaultValue = null,
    bool HasDefault = false);

/// <summary>One property of the default interface. IndexParameters is
/// non-empty for indexed properties (MSFlexGrid.TextMatrix(row, col)),
/// which the facade exposes as get_/set_ methods like VBControl.List.</summary>
public sealed record AxProperty(
    string Name,
    int DispId,
    AxType Type,
    bool CanGet = true,
    bool CanPut = true,
    bool CanPutRef = false,
    IReadOnlyList<AxParameter>? IndexParameters = null,
    bool IsDefault = false,
    bool Hidden = false)
{
    public IReadOnlyList<AxParameter> Index =>
        IndexParameters ?? Array.Empty<AxParameter>();
    public bool IsIndexed => Index.Count > 0;
}

/// <summary>One method of the default interface.</summary>
public sealed record AxMethod(
    string Name,
    int DispId,
    AxType ReturnType,
    IReadOnlyList<AxParameter>? Parameters = null,
    bool Hidden = false)
{
    public IReadOnlyList<AxParameter> Params =>
        Parameters ?? Array.Empty<AxParameter>();
}

/// <summary>One event of the default source interface.</summary>
public sealed record AxEvent(
    string Name,
    int DispId,
    IReadOnlyList<AxParameter>? Parameters = null,
    bool IsDefault = false)
{
    public IReadOnlyList<AxParameter> Params =>
        Parameters ?? Array.Empty<AxParameter>();

    /// <summary>VB6 handler parameter list, e.g.
    /// "Button As Integer, Shift As Integer, X As Single, Y As Single".
    /// ByRef parameters keep their VB6 spelling (Cancel As Integer is
    /// ByRef in the type library and in the VB6 stub).</summary>
    public string VbSignature => string.Join(", ", Params.Select(p =>
        (p.Type.ByRef ? "ByRef " : "") + p.Name + " As " +
        p.Type.VbTypeName));
}

/// <summary>One ActiveX control class (coclass) with its default
/// interface members and event interface events.</summary>
public sealed record AxCoClass(
    string Name,
    Guid Clsid,
    string? ProgId = null,
    string? DefaultInterface = null,
    string? EventInterface = null,
    Guid EventInterfaceId = default,
    IReadOnlyList<AxProperty>? Properties = null,
    IReadOnlyList<AxMethod>? Methods = null,
    IReadOnlyList<AxEvent>? Events = null,
    bool IsControl = true)
{
    public IReadOnlyList<AxProperty> Props =>
        Properties ?? Array.Empty<AxProperty>();
    public IReadOnlyList<AxMethod> Meths =>
        Methods ?? Array.Empty<AxMethod>();
    public IReadOnlyList<AxEvent> Evts =>
        Events ?? Array.Empty<AxEvent>();

    public AxProperty? FindProperty(string name) => Props.FirstOrDefault(p =>
        p.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
    public AxMethod? FindMethod(string name) => Meths.FirstOrDefault(m =>
        m.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
    public AxEvent? FindEvent(string name) => Evts.FirstOrDefault(e =>
        e.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    public AxEvent? DefaultEvent =>
        Evts.FirstOrDefault(e => e.IsDefault) ??
        FindEvent("Click") ?? Evts.FirstOrDefault();

    /// <summary>True when a .frm type name denotes this coclass:
    /// "MSFlexGridLib.MSFlexGrid" (library + coclass), "VB7Ocx.MSFlexGrid"
    /// (VB7 toolbox extension), or a bare coclass/ProgID name.</summary>
    public bool Matches(string frmTypeName, string? libraryName)
    {
        if (ProgId is not null &&
            ProgId.Equals(frmTypeName, StringComparison.OrdinalIgnoreCase))
            return true;
        var dot = frmTypeName.LastIndexOf('.');
        var shortName = dot >= 0 ? frmTypeName[(dot + 1)..] : frmTypeName;
        if (!Name.Equals(shortName, StringComparison.OrdinalIgnoreCase))
            return false;
        if (dot < 0) return true;
        var library = frmTypeName[..dot];
        // VB7Ocx.<Name> carries no library identity; accept it.
        if (library.Equals("VB7Ocx", StringComparison.OrdinalIgnoreCase))
            return true;
        return libraryName is null ||
               library.Equals(libraryName, StringComparison.OrdinalIgnoreCase);
    }
}

/// <summary>One OCX/COM type library as read from its file (or built
/// as a test fixture). Bitness comes from the PE header of the server
/// file; it drives the made-exe RID decision (see AxBitnessDecision).</summary>
public sealed record AxTypeLibrary(
    string Name,
    Guid Id = default,
    string? Version = null,
    string? Path = null,
    AxBitness Bitness = AxBitness.Unknown,
    IReadOnlyList<AxCoClass>? CoClasses = null)
{
    public IReadOnlyList<AxCoClass> Classes =>
        CoClasses ?? Array.Empty<AxCoClass>();

    public AxCoClass? FindCoClass(string frmTypeName) =>
        Classes.FirstOrDefault(c => c.Matches(frmTypeName, Name));
}

/// <summary>Lookup of .frm OCX type names across the project's type
/// libraries. First match wins; libraries are in reference order.</summary>
public static class AxModelLookup
{
    public static (AxTypeLibrary Library, AxCoClass CoClass)? Find(
        IReadOnlyList<AxTypeLibrary>? libraries, string frmTypeName)
    {
        if (libraries is null) return null;
        foreach (var library in libraries)
            if (library.FindCoClass(frmTypeName) is { } coclass)
                return (library, coclass);
        return null;
    }
}
