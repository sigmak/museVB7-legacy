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

/// <summary>One designable property of a custom control, from
/// assembly metadata (no assembly loading).</summary>
public sealed record CustomPropertyInfo(
    string Name,
    string TypeName,          // full type name, e.g. System.Int32
    bool CanWrite,
    string[]? EnumChoices = null)
{
    public bool IsEnum => EnumChoices is not null;
}

/// <summary>
/// What the designer/compiler know about a custom .NET control type:
/// identity, visual vs component, properties, events. Built from
/// assembly metadata (AssemblyCatalog) — the assembly itself is only
/// loaded by the designer canvas (isolated context) and at run time.
/// </summary>
public sealed record CustomControlInfo(
    string AssemblyName,
    string FullTypeName,
    bool IsVisual,
    IReadOnlyList<CustomPropertyInfo> Properties,
    IReadOnlyList<string> Events,
    string? AssemblyPath = null)
{
    public string ShortTypeName =>
        FullTypeName[(FullTypeName.LastIndexOf('.') + 1)..];

    public string FrmTypeName =>
        CustomControlType.Format(AssemblyName, FullTypeName);

    public CustomPropertyInfo? FindProperty(string name) =>
        Properties.FirstOrDefault(p =>
            p.Name.Equals(name, StringComparison.OrdinalIgnoreCase));
}
