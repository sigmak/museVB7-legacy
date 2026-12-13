using VB7.Compiler;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// .vbp project file model (roadmap phase 4, headless IDE core).
//
// A .vbp is a flat key=value file. VB6 writes many keys we do not
// model (Reference=, Object=, IconForm=, MajorVer=, ...), so parsing
// keeps every line: known keys (Name/Startup/ExeName32 and the
// Form/Module/Class item lines) are updated in place on Serialize,
// unknown lines round-trip verbatim, in their original position and
// with the original line endings. An unmodified sample .vbp therefore
// serializes byte-for-byte identically.
// ---------------------------------------------------------------------

public enum ProjectItemKind
{
    Form,
    Module,
    Class,
}

/// <summary>One Form=/Module=/Class= entry of a .vbp.</summary>
public sealed class ProjectItem
{
    public ProjectItem(ProjectItemKind kind, string name, string relativePath)
    {
        Kind = kind;
        Name = name;
        RelativePath = relativePath;
    }

    public ProjectItemKind Kind { get; set; }

    /// <summary>Module/class name from the .vbp; for forms the file
    /// stem until the session opens the .frm and learns the real
    /// form (root control) name.</summary>
    public string Name { get; set; }

    /// <summary>Path as written in the .vbp, relative to the project
    /// directory (may contain subdirectories, either slash style).</summary>
    public string RelativePath { get; set; }

    /// <summary>The .vbp line for this item, VB6 style:
    /// Form=Form1.frm / Module=Nav; Nav.bas / Class=X; X.cls.</summary>
    internal string ToLine() => Kind switch
    {
        ProjectItemKind.Form => "Form=" + RelativePath,
        ProjectItemKind.Module => $"Module={Name}; {RelativePath}",
        _ => $"Class={Name}; {RelativePath}",
    };
}

public sealed class VbpProject
{
    // One physical line of the file. Exactly one of Raw / Key / Item
    // describes it; Original is the verbatim line, emitted unchanged
    // while the modeled value still matches what was parsed.
    private sealed class Line
    {
        public string Original = "";
        public string? Raw;          // unknown line, verbatim
        public string? Key;          // "Name" / "Startup" / "ExeName32"
        public string? OriginalValue;
        public bool Quoted;
        public ProjectItem? Item;    // Form=/Module=/Class= line
        public string? ItemOriginalName;
        public string? ItemOriginalPath;
        public ProjectReference? Reference; // Reference=/Object=/VB7Reference=/VB7Ocx=
        public string? ReferenceOriginalLine;
        public ToolboxControlEntry? Toolbox; // VB7Toolbox= line
    }

    private readonly List<Line> _lines = new();
    private string _newline = "\n";
    private bool _trailingNewline = true;

    public VbpProject()
    {
    }

    /// <summary>Project name (Name=). vb7c names the exe/dll after it.</summary>
    public string Name { get; set; } = "Project1";

    /// <summary>Startup= value: a form name, or "Sub Main", or null
    /// when the key is absent (vb7c then uses the first form).</summary>
    public string? Startup { get; set; }

    /// <summary>ExeName32= value (the Make output file name), or null
    /// when absent. Note vb7c itself always emits Name.exe; honoring a
    /// differing ExeName is the IDE Make step's rename/copy job.</summary>
    public string? ExeName { get; set; }

    /// <summary>Deployment form for Make (roadmap phase 5), stored
    /// as the VB7 extension key VB7Deploy=&lt;mode&gt;. The default
    /// (FrameworkDependent) writes no key, so a default project's
    /// .vbp stays plain VB6. An unrecognized VB7Deploy value is
    /// preserved as an unknown line and the mode stays default.</summary>
    public DeploymentMode Deployment { get; set; } =
        DeploymentMode.FrameworkDependent;

    /// <summary>Keep generated C# in the Make output folder,
    /// stored as VB7KeepGenerated=1. Default false: generated
    /// sources go to obj/ next to the project so the output folder
    /// holds only runnable files, and no key is written.</summary>
    public bool KeepGenerated { get; set; }

    /// <summary>Version information (VB6 Make tab): MajorVer /
    /// MinorVer / RevisionVer + Version* strings, plus the VB7
    /// extensions VB7ProductVersion and VB7AutoIncrementVersion.
    /// Default 1.0.0 with no strings writes no keys, so a default
    /// project's .vbp stays plain VB6.</summary>
    public VersionInfo Version { get; set; } = new();

    /// <summary>Auto-increment RevisionVer on each successful
    /// Make/Build (VB7AutoIncrementVersion=1; VB6's Auto Increment
    /// checkbox). Default off: no key written.</summary>
    public bool AutoIncrementVersion { get; set; }

    /// <summary>Project icon .ico path relative to the project
    /// folder (VB7Icon= extension key), or null when unset —
    /// vb7c then stamps the startup form's icon, else the VB7
    /// default. Null writes no key (plain VB6 .vbp).</summary>
    public string? Icon { get; set; }

    // Set when the version fields were edited in the IDE, so even
    // values equal to the defaults get written on save.
    private bool _versionTouched;

    public void SetVersion(VersionInfo version, bool autoIncrement)
    {
        if (Version != version || AutoIncrementVersion != autoIncrement)
            _versionTouched = true;
        Version = version;
        AutoIncrementVersion = autoIncrement;
    }

    /// <summary>Revision +1 (auto-increment after a successful
    /// build; vb7c does the same to the file, this keeps the IDE
    /// model in sync).</summary>
    public void IncrementRevision()
    {
        Version = Version.Incremented();
        _versionTouched = true;
    }

    public List<ProjectItem> Items { get; } = new();

    /// <summary>External references (2026-12-13): VB6 Reference=/
    /// Object= lines plus VB7Reference= (.NET assembly) and
    /// VB7Ocx= lines. Parsed and shown in the IDE References node;
    /// unmodified lines round-trip verbatim.</summary>
    public List<ProjectReference> References { get; } = new();

    /// <summary>Controls chosen for the toolbox Custom group
    /// (VB7Toolbox= lines).</summary>
    public List<ToolboxControlEntry> ToolboxControls { get; } = new();

    public static VbpProject Parse(string text)
    {
        var project = new VbpProject();
        project._newline = text.Contains("\r\n") ? "\r\n" : "\n";
        project._trailingNewline = text.EndsWith('\n');
        var rawLines = text.Replace("\r\n", "\n").Split('\n');
        var count = rawLines.Length;
        if (project._trailingNewline && count > 0 && rawLines[^1] == "")
            count--; // the split artifact after the final newline
        var seenKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < count; i++)
        {
            var raw = rawLines[i];
            var line = new Line { Original = raw };
            var eq = raw.IndexOf('=');
            var key = eq > 0 ? raw[..eq].Trim() : "";
            var value = eq > 0 ? raw[(eq + 1)..].Trim() : "";
            var unquoted = value.Trim('"');
            switch (key.ToLowerInvariant())
            {
                case "vb7deploy" when !seenKeys.Contains(key) &&
                    DeploymentModes.TryParse(unquoted, out var deployMode):
                    seenKeys.Add(key);
                    line.Key = "VB7Deploy";
                    line.OriginalValue = unquoted;
                    line.Quoted = value.StartsWith('"');
                    project.Deployment = deployMode;
                    break;
                case "vb7keepgenerated" when !seenKeys.Contains(key) &&
                    TryParseBool(unquoted, out var keepGenerated):
                    seenKeys.Add(key);
                    line.Key = "VB7KeepGenerated";
                    line.OriginalValue = unquoted;
                    line.Quoted = value.StartsWith('"');
                    project.KeepGenerated = keepGenerated;
                    break;
                case "majorver" or "minorver" or "revisionver"
                    when seenKeys.Add(key) &&
                         int.TryParse(unquoted, out var versionNumber):
                {
                    var canonical = key.ToLowerInvariant() switch
                    {
                        "majorver" => "MajorVer",
                        "minorver" => "MinorVer",
                        _ => "RevisionVer",
                    };
                    line.Key = canonical;
                    line.OriginalValue = unquoted;
                    project.Version = canonical switch
                    {
                        "MajorVer" => project.Version with
                            { Major = versionNumber },
                        "MinorVer" => project.Version with
                            { Minor = versionNumber },
                        _ => project.Version with
                            { Revision = versionNumber },
                    };
                    break;
                }
                case "versioncomments" or "versioncompanyname" or
                     "versionfiledescription" or "versionlegalcopyright" or
                     "versionlegaltrademarks" or "versionproductname" or
                     "vb7productversion"
                    when seenKeys.Add(key):
                {
                    var canonical = key.ToLowerInvariant() switch
                    {
                        "versioncomments" => "VersionComments",
                        "versioncompanyname" => "VersionCompanyName",
                        "versionfiledescription" => "VersionFileDescription",
                        "versionlegalcopyright" => "VersionLegalCopyright",
                        "versionlegaltrademarks" => "VersionLegalTrademarks",
                        "versionproductname" => "VersionProductName",
                        _ => "VB7ProductVersion",
                    };
                    line.Key = canonical;
                    line.OriginalValue = unquoted;
                    line.Quoted = value.StartsWith('"');
                    project.Version = canonical switch
                    {
                        "VersionComments" => project.Version with
                            { Comments = unquoted },
                        "VersionCompanyName" => project.Version with
                            { Company = unquoted },
                        "VersionFileDescription" => project.Version with
                            { FileDescription = unquoted },
                        "VersionLegalCopyright" => project.Version with
                            { Copyright = unquoted },
                        "VersionLegalTrademarks" => project.Version with
                            { Trademark = unquoted },
                        "VersionProductName" => project.Version with
                            { ProductName = unquoted },
                        _ => project.Version with
                            { ProductVersion = unquoted },
                    };
                    break;
                }
                case "vb7autoincrementversion"
                    when seenKeys.Add(key) &&
                         TryParseBool(unquoted, out var autoIncrement):
                    line.Key = "VB7AutoIncrementVersion";
                    line.OriginalValue = unquoted;
                    project.AutoIncrementVersion = autoIncrement;
                    break;
                case "vb7icon" when seenKeys.Add(key):
                    line.Key = "VB7Icon";
                    line.OriginalValue = unquoted;
                    line.Quoted = value.StartsWith('"');
                    project.Icon = unquoted.Length == 0 ? null : unquoted;
                    break;
                case "name" or "startup" or "exename32"
                    when seenKeys.Add(key):
                    line.Key = key.Equals("exename32",
                        StringComparison.OrdinalIgnoreCase)
                        ? "ExeName32"
                        : char.ToUpperInvariant(key[0]) + key[1..].ToLowerInvariant();
                    line.OriginalValue = unquoted;
                    line.Quoted = value.StartsWith('"');
                    switch (line.Key)
                    {
                        case "Name": project.Name = unquoted; break;
                        case "Startup": project.Startup = unquoted; break;
                        case "ExeName32": project.ExeName = unquoted; break;
                    }
                    break;
                case "form" or "module" or "class":
                {
                    var kind = key.ToLowerInvariant() switch
                    {
                        "form" => ProjectItemKind.Form,
                        "module" => ProjectItemKind.Module,
                        _ => ProjectItemKind.Class,
                    };
                    string name, path;
                    if (kind == ProjectItemKind.Form)
                    {
                        path = unquoted;
                        name = FileStem(path);
                    }
                    else
                    {
                        var parts = unquoted.Split(';');
                        name = parts[0].Trim();
                        path = parts.Length > 1 ? parts[1].Trim() : name;
                    }
                    var item = new ProjectItem(kind, name, path);
                    project.Items.Add(item);
                    line.Item = item;
                    line.ItemOriginalName = name;
                    line.ItemOriginalPath = path;
                    break;
                }
                case "reference" or "object" or "vb7reference" or "vb7ocx"
                    when ProjectReference.TryParseVbpLine(key, value,
                        out var reference):
                    project.References.Add(reference);
                    line.Reference = reference;
                    line.ReferenceOriginalLine = reference.ToVbpLine();
                    break;
                case "vb7toolbox"
                    when ToolboxControlEntry.TryParseVbpLine(key, value,
                        out var toolboxEntry):
                    project.ToolboxControls.Add(toolboxEntry);
                    line.Toolbox = toolboxEntry;
                    break;
                default:
                    line.Raw = raw;
                    break;
            }
            project._lines.Add(line);
        }
        return project;
    }

    private static string FileStem(string path)
    {
        var file = path[(path.LastIndexOfAny(new[] { '/', '\\' }) + 1)..];
        var dot = file.LastIndexOf('.');
        return dot > 0 ? file[..dot] : file;
    }

    /// <summary>
    /// Serialize back to .vbp text. Unknown lines are preserved
    /// verbatim; known keys/items are updated in place (original line
    /// reused while unchanged, so an unmodified project round-trips
    /// byte-for-byte). Items added since parsing are inserted after
    /// the last existing item line (or before Startup=, else at the
    /// end); removed items' lines are dropped; a Startup/ExeName set
    /// to null drops its line, and a newly set one is appended.
    /// </summary>
    public string Serialize()
    {
        var output = new List<string>();
        var emittedItems = new HashSet<ProjectItem>();
        var emittedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var newItems = Items.Where(i =>
            !_lines.Any(l => l.Item == i)).ToList();
        // Insertion point for new items: after the last item line.
        var insertAfter = _lines.FindLastIndex(l => l.Item is not null);
        if (insertAfter < 0)
        {
            var startupIndex = _lines.FindIndex(l => l.Key == "Startup");
            insertAfter = startupIndex >= 0
                ? startupIndex - 1
                : _lines.Count - 1;
        }

        void EmitNewItems()
        {
            foreach (var item in newItems)
            {
                output.Add(item.ToLine());
                emittedItems.Add(item);
            }
            newItems.Clear();
        }

        if (insertAfter < 0 && _lines.All(l => l.Key != "Name"))
            output.Add("Name=" + FormatValue(Name, quoted: false));
        if (insertAfter < 0) EmitNewItems();

        for (var i = 0; i < _lines.Count; i++)
        {
            var line = _lines[i];
            if (line.Raw is not null)
            {
                output.Add(line.Raw);
            }
            else if (line.Item is not null)
            {
                if (Items.Contains(line.Item))
                {
                    emittedItems.Add(line.Item);
                    var unchanged =
                        line.Item.Name == line.ItemOriginalName &&
                        line.Item.RelativePath == line.ItemOriginalPath;
                    // A form's Name is not stored in the .vbp (only
                    // its file), so a session syncing the real form
                    // name into Item.Name must not rewrite the line.
                    if (line.Item.Kind == ProjectItemKind.Form)
                        unchanged = line.Item.RelativePath ==
                                    line.ItemOriginalPath;
                    output.Add(unchanged ? line.Original : line.Item.ToLine());
                }
                // Removed item: its line disappears.
            }
            else if (line.Reference is not null)
            {
                if (References.Contains(line.Reference))
                    output.Add(line.Reference.ToVbpLine() ==
                               line.ReferenceOriginalLine
                        ? line.Original
                        : line.Reference.ToVbpLine());
                // Removed reference: its line disappears.
            }
            else if (line.Toolbox is not null)
            {
                if (ToolboxControls.Contains(line.Toolbox))
                    output.Add(line.Original);
            }
            else if (line.Key is not null)
            {
                var current = line.Key switch
                {
                    "Name" => Name,
                    "Startup" => Startup,
                    "VB7Deploy" => Deployment ==
                        DeploymentMode.FrameworkDependent
                        ? null
                        : Deployment.CliName(),
                    "VB7KeepGenerated" => KeepGenerated ? "1" : null,
                    "MajorVer" => Version.Major.ToString(),
                    "MinorVer" => Version.Minor.ToString(),
                    "RevisionVer" => Version.Revision.ToString(),
                    "VersionComments" => NullIfEmpty(Version.Comments),
                    "VersionCompanyName" => NullIfEmpty(Version.Company),
                    "VersionFileDescription" =>
                        NullIfEmpty(Version.FileDescription),
                    "VersionLegalCopyright" => NullIfEmpty(Version.Copyright),
                    "VersionLegalTrademarks" => NullIfEmpty(Version.Trademark),
                    "VersionProductName" => NullIfEmpty(Version.ProductName),
                    "VB7ProductVersion" => NullIfEmpty(Version.ProductVersion),
                    "VB7AutoIncrementVersion" =>
                        AutoIncrementVersion ? "1" : null,
                    "VB7Icon" => NullIfEmpty(Icon),
                    _ => ExeName,
                };
                if (current is not null)
                {
                    emittedKeys.Add(line.Key);
                    output.Add(current == line.OriginalValue
                        ? line.Original
                        : line.Key + "=" + FormatValue(current, line.Quoted));
                }
                // Cleared key: its line disappears.
            }
            if (i == insertAfter) EmitNewItems();
        }
        EmitNewItems(); // safety net; normally already emitted

        // Known keys that were absent from the file but are set now.
        if (!_lines.Any(l => l.Key == "Name") &&
            !output.Any(l => l.StartsWith("Name=", StringComparison.Ordinal)))
            output.Insert(0, "Name=" + FormatValue(Name, quoted: false));
        if (Startup is not null && !emittedKeys.Contains("Startup") &&
            !_lines.Any(l => l.Key == "Startup"))
            output.Add("Startup=" + FormatValue(Startup, quoted: false));
        if (ExeName is not null && !emittedKeys.Contains("ExeName32") &&
            !_lines.Any(l => l.Key == "ExeName32"))
            output.Add("ExeName32=" + FormatValue(ExeName, quoted: true));
        if (Deployment != DeploymentMode.FrameworkDependent &&
            !emittedKeys.Contains("VB7Deploy") &&
            !_lines.Any(l => l.Key == "VB7Deploy"))
            output.Add("VB7Deploy=" + Deployment.CliName());
        if (KeepGenerated &&
            !emittedKeys.Contains("VB7KeepGenerated") &&
            !_lines.Any(l => l.Key == "VB7KeepGenerated"))
            output.Add("VB7KeepGenerated=1");
        if (AutoIncrementVersion &&
            !emittedKeys.Contains("VB7AutoIncrementVersion") &&
            !_lines.Any(l => l.Key == "VB7AutoIncrementVersion"))
            output.Add("VB7AutoIncrementVersion=1");
        if (!string.IsNullOrEmpty(Icon) &&
            !emittedKeys.Contains("VB7Icon") &&
            !_lines.Any(l => l.Key == "VB7Icon"))
            output.Add("VB7Icon=" + FormatValue(Icon, quoted: false));
        // Version keys: written when edited in the IDE or when any
        // value differs from the 1.0.0/no-strings default.
        if (_versionTouched || !Version.IsDefault)
        {
            void AddVersionKey(string key, string? value, bool quoted)
            {
                if (value is not null &&
                    !emittedKeys.Contains(key) &&
                    !_lines.Any(l => l.Key == key))
                    output.Add(key + "=" + FormatValue(value, quoted));
            }
            AddVersionKey("MajorVer", Version.Major.ToString(), false);
            AddVersionKey("MinorVer", Version.Minor.ToString(), false);
            AddVersionKey("RevisionVer", Version.Revision.ToString(), false);
            AddVersionKey("VersionComments",
                NullIfEmpty(Version.Comments), true);
            AddVersionKey("VersionCompanyName",
                NullIfEmpty(Version.Company), true);
            AddVersionKey("VersionFileDescription",
                NullIfEmpty(Version.FileDescription), true);
            AddVersionKey("VersionLegalCopyright",
                NullIfEmpty(Version.Copyright), true);
            AddVersionKey("VersionLegalTrademarks",
                NullIfEmpty(Version.Trademark), true);
            AddVersionKey("VersionProductName",
                NullIfEmpty(Version.ProductName), true);
            AddVersionKey("VB7ProductVersion",
                NullIfEmpty(Version.ProductVersion), true);
        }

        // References / toolbox entries added since parsing.
        foreach (var reference in References.Where(r =>
                     !_lines.Any(l => l.Reference == r)))
            output.Add(reference.ToVbpLine());
        foreach (var entry in ToolboxControls.Where(e =>
                     !_lines.Any(l => l.Toolbox == e)))
            output.Add(entry.ToVbpLine());

        var text = string.Join(_newline, output);
        if (_trailingNewline && output.Count > 0) text += _newline;
        return text;
    }

    private static bool TryParseBool(string value, out bool result)
    {
        result = value.Trim() is "1" or "-1" ||
                 value.Trim().Equals("true",
                     StringComparison.OrdinalIgnoreCase);
        return result || value.Trim() is "0" ||
               value.Trim().Equals("false",
                   StringComparison.OrdinalIgnoreCase);
    }

    private static string? NullIfEmpty(string? value) =>
        string.IsNullOrEmpty(value) ? null : value;

    private static string FormatValue(string value, bool quoted) =>
        quoted || value.Contains(' ') ? $"\"{value}\"" : value;
}
