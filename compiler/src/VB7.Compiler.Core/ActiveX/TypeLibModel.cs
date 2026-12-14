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
// The model carries EVERYTHING the type library declares (full-
// feature audit, 2026-12-13): all coclasses (controls and plain
// helper objects), hidden/restricted members (VB6 hides them in the
// Object Browser but they stay callable), enum definitions with
// member values, module/interface constants, records, typed
// SAFEARRAY element types, optional/ParamArray parameters with
// their defaults, and bindable/request-edit flags. Anything the
// reader cannot model is named in AxTypeLibrary.Diagnostics —
// never silently dropped.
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
/// "ScrollBarsSettings"). EnumName is set when the slot is typed by
/// a TKIND_ENUM (possibly through an alias): the facade then uses
/// the generated C# enum type. ElementType is the SAFEARRAY element
/// type when IsArray (null = element unknown, facade object[]).</summary>
public sealed record AxType(
    AxVarType Kind,
    string? TypeName = null,
    bool ByRef = false,
    bool IsArray = false,
    AxType? ElementType = null,
    string? EnumName = null)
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
    /// SAFEARRAYs are typed arrays of the element type (object[]
    /// when the element is unknown/Variant). Enum-typed slots stay
    /// "int" here because the enum's C# name needs the library;
    /// AxWrapperGenerator.CSharpTypeFor(library, type) resolves it.
    /// Object-ish kinds (dispatch/unknown/variant) are object.</summary>
    public string CSharpType => IsArray
        ? (ElementType is { } element && !element.IsArray
              ? element.CSharpType : "object") + "[]"
        : ScalarCSharpType;

    /// <summary>C# type ignoring IsArray (the element type's type
    /// for arrays, the slot type otherwise).</summary>
    public string ScalarCSharpType => Kind switch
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
    public string VbTypeName => IsArray
        ? (ElementType?.VbTypeName ?? "Variant") + "()"
        : EnumName ?? Kind switch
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

    /// <summary>True when the slot is typed by a type-library enum;
    /// the definition is AxTypeLibrary.FindEnum(EnumName).</summary>
    public bool IsEnum => EnumName is not null;

    /// <summary>Short (unqualified) type name: "Lib.Foo" -> "Foo".</summary>
    public string? ShortTypeName => TypeName is null ? null
        : TypeName[(TypeName.LastIndexOf('.') + 1)..];
}

/// <summary>One method/event/indexed-property parameter.</summary>
public sealed record AxParameter(
    string Name,
    AxType Type,
    bool Optional = false,
    object? DefaultValue = null,
    bool HasDefault = false,
    bool IsParamArray = false);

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
    bool Hidden = false,
    bool Restricted = false,
    bool Bindable = false,
    bool RequestEdit = false,
    bool DefaultBind = false,
    bool DisplayBind = false,
    bool NonBrowsable = false)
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
    bool Hidden = false,
    bool Restricted = false)
{
    public IReadOnlyList<AxParameter> Params =>
        Parameters ?? Array.Empty<AxParameter>();
}

/// <summary>One event of the default source interface.</summary>
public sealed record AxEvent(
    string Name,
    int DispId,
    IReadOnlyList<AxParameter>? Parameters = null,
    bool IsDefault = false,
    bool Hidden = false,
    bool Restricted = false)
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
    bool IsControl = true,
    IReadOnlyList<AxConstant>? Constants = null,
    bool Hidden = false,
    bool Restricted = false,
    bool PredeclaredId = false,
    bool Licensed = false,
    // IID of the default (incoming) interface: the identity the
    // early-bound interop interface is generated for
    // (AxInteropGenerator, AxImp pattern). Guid.Empty when the
    // model predates this field (old helper JSON) or the reader
    // found no incoming interface; interop generation then skips
    // the interface instead of emitting Guid.Empty. Declared last
    // so existing positional constructions keep their meaning.
    Guid DefaultInterfaceId = default)
{
    public IReadOnlyList<AxProperty> Props =>
        Properties ?? Array.Empty<AxProperty>();
    public IReadOnlyList<AxMethod> Meths =>
        Methods ?? Array.Empty<AxMethod>();
    public IReadOnlyList<AxEvent> Evts =>
        Events ?? Array.Empty<AxEvent>();
    /// <summary>Constants declared on the coclass's interfaces.</summary>
    public IReadOnlyList<AxConstant> Consts =>
        Constants ?? Array.Empty<AxConstant>();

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
    IReadOnlyList<AxCoClass>? CoClasses = null,
    IReadOnlyList<AxEnum>? Enums = null,
    IReadOnlyList<AxModule>? Modules = null,
    IReadOnlyList<AxRecord>? Records = null,
    IReadOnlyList<string>? Diagnostics = null)
{
    public IReadOnlyList<AxCoClass> Classes =>
        CoClasses ?? Array.Empty<AxCoClass>();
    public IReadOnlyList<AxEnum> EnumDefs =>
        Enums ?? Array.Empty<AxEnum>();
    public IReadOnlyList<AxModule> ModuleDefs =>
        Modules ?? Array.Empty<AxModule>();
    public IReadOnlyList<AxRecord> RecordDefs =>
        Records ?? Array.Empty<AxRecord>();
    /// <summary>Everything in the type library the model could not
    /// represent (unions, module DLL functions, vtable-only
    /// members): named here instead of silently dropped.</summary>
    public IReadOnlyList<string> Notes =>
        Diagnostics ?? Array.Empty<string>();

    public AxCoClass? FindCoClass(string frmTypeName) =>
        Classes.FirstOrDefault(c => c.Matches(frmTypeName, Name));

    /// <summary>Enum definition by (possibly qualified) name.</summary>
    public AxEnum? FindEnum(string? name)
    {
        if (name is null) return null;
        var shortName = name[(name.LastIndexOf('.') + 1)..];
        return EnumDefs.FirstOrDefault(e =>
            e.Name.Equals(shortName,
                StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Every constant in the library: module constants,
    /// interface constants, and enum members (VB6 exposes all of
    /// them unqualified).</summary>
    public IEnumerable<AxConstant> AllConstants =>
        ModuleDefs.SelectMany(m => m.Consts)
            .Concat(Classes.SelectMany(c => c.Consts))
            .Concat(EnumDefs.SelectMany(e => e.MemberList.Select(m =>
                new AxConstant(m.Name, m.Value, AxType.Long,
                    e.Name))));
}

/// <summary>One TKIND_ENUM member: name + integer value.</summary>
public sealed record AxEnumMember(string Name, int Value);

/// <summary>One TKIND_ENUM definition with all member values.</summary>
public sealed record AxEnum(
    string Name,
    IReadOnlyList<AxEnumMember>? Members = null,
    bool Hidden = false,
    bool Restricted = false)
{
    public IReadOnlyList<AxEnumMember> MemberList =>
        Members ?? Array.Empty<AxEnumMember>();
}

/// <summary>One named constant (module/interface TKIND var with
/// VAR_CONST, or an enum member flattened). Value is the boxed
/// VARIANT (int/string/bool/double/DateTime/decimal/...).</summary>
public sealed record AxConstant(
    string Name,
    object? Value,
    AxType? Type = null,
    string? OwnerName = null);

/// <summary>One TKIND_MODULE: its constants (DLL entry-point
/// functions are named in library Diagnostics, not modeled).</summary>
public sealed record AxModule(
    string Name,
    IReadOnlyList<AxConstant>? Constants = null)
{
    public IReadOnlyList<AxConstant> Consts =>
        Constants ?? Array.Empty<AxConstant>();
}

/// <summary>One TKIND_RECORD (UDT) field.</summary>
public sealed record AxRecordField(string Name, AxType Type);

/// <summary>One TKIND_RECORD (UDT) definition. The wrapper
/// generator emits a C# struct; passing it to the OCX needs
/// VT_RECORD/IRecordInfo marshaling the late-bound host does not
/// do (documented limit, see Diagnostics).</summary>
public sealed record AxRecord(
    string Name,
    IReadOnlyList<AxRecordField>? Fields = null)
{
    public IReadOnlyList<AxRecordField> FieldList =>
        Fields ?? Array.Empty<AxRecordField>();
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
