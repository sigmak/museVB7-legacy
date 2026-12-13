using VB7.Compiler;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// Registered COM/OCX components (2026-12-13): VB6's Components /
// References dialogs list what Windows has registered, not just
// files you can browse to. The Add Reference COM/OCX tab now does
// the same: HKCR\CLSID + HKCR\TypeLib, in both registry views
// (64-bit and the 32-bit WOW6432Node view, where nearly all OCXs
// live), searchable, with bitness shown.
//
// Split for headless testing: this file is the pure catalog logic
// (raw registry rows in -> merged/filterable component list out)
// behind IRegisteredComSource. The actual registry read is
// Windows-only and lives in the IDE shell
// (WindowsRegisteredComSource); on other platforms it reports
// itself unavailable and the dialog says so, browse still works.
//
// What counts as listable:
//   - a CLSID that is a control (Implemented Categories contains
//     the Control category, or a Control subkey exists) or whose
//     server file is an .ocx  -> OCX control entry, toolbox-bound;
//   - a TypeLib entry with a file -> reference-library entry
//     (merged into a control entry when the control's TypeLib GUID
//     matches, contributing name/version like VB6's Object= line).
// Plain non-control CLSIDs are not listed (VB6 lists type
// libraries, not every coclass; there are tens of thousands).
// .NET COM-visible classes (InprocServer32 = mscoree.dll) are
// skipped: reference those from the .NET tab instead.
// ---------------------------------------------------------------------

/// <summary>One raw HKCR\CLSID row, as read from one registry
/// view. Nulls = value/subkey absent.</summary>
public sealed record RawClsidEntry(
    string Clsid,
    string? Name,
    string? ProgId,
    string? InprocServer32,
    string? TypeLibGuid,
    string? Version,
    bool HasControlSubkey,
    IReadOnlyList<string> ImplementedCategories,
    bool Is32BitView);

/// <summary>One raw HKCR\TypeLib\{guid}\{version} row.</summary>
public sealed record RawTypeLibEntry(
    string Guid,
    string Version,
    string? Name,
    string? Win32Path,
    string? Win64Path,
    bool Is32BitView);

/// <summary>Raw registry rows from both views.</summary>
public sealed record RegisteredComSnapshot(
    IReadOnlyList<RawClsidEntry> Clsids,
    IReadOnlyList<RawTypeLibEntry> TypeLibs)
{
    public static RegisteredComSnapshot Empty { get; } =
        new(Array.Empty<RawClsidEntry>(),
            Array.Empty<RawTypeLibEntry>());
}

/// <summary>Where registered-component rows come from. The Windows
/// implementation reads the registry; tests feed fixtures.</summary>
public interface IRegisteredComSource
{
    bool IsAvailable { get; }

    /// <summary>Why not, when IsAvailable is false (shown in the
    /// dialog instead of an empty list).</summary>
    string? UnavailableReason { get; }

    RegisteredComSnapshot Read();
}

/// <summary>One listable registered component.</summary>
public sealed record RegisteredComComponent(
    string Name,
    string? Clsid,
    string? ProgId,
    string? TypeLibGuid,
    string? Version,
    string FilePath,
    bool IsControl,
    bool Is32Bit,
    bool Is64Bit)
{
    public string BitnessLabel =>
        Is32Bit && Is64Bit ? "32/64-bit"
        : Is32Bit ? "32-bit" : "64-bit";

    public string DisplayText =>
        $"{Name}" +
        (Version is { Length: > 0 } ? $"  {Version}" : "") +
        $"  [{BitnessLabel}]" +
        (IsControl ? "  (control)" : "") +
        $"  —  {FilePath}";

    /// <summary>The project reference selecting this component
    /// creates: controls become OCX references (VB6 Object= form
    /// when the type-library GUID is known, full path kept so the
    /// file can be found), libraries become COM type-library
    /// references (VB6 Reference= form).</summary>
    public ProjectReference ToProjectReference() =>
        IsControl
            ? new ProjectReference(
                ReferenceKind.OcxControl,
                ProjectReference.FileStem(FilePath), FilePath)
            {
                Guid = TypeLibGuid,
                Version = Version,
            }
            : new ProjectReference(
                ReferenceKind.ComTypeLibrary, Name, FilePath)
            {
                Guid = TypeLibGuid,
                Version = Version,
                Description = Name,
            };
}

public sealed record RegisteredComCatalog(
    IReadOnlyList<RegisteredComComponent> Components,
    int SkippedCount)
{
    /// <summary>Search filter: every whitespace-separated term must
    /// match name/ProgID/path (case-insensitive); optionally
    /// controls only.</summary>
    public IReadOnlyList<RegisteredComComponent> Filter(
        string? query, bool controlsOnly)
    {
        var terms = (query ?? "").Split(
            new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
        return Components.Where(c =>
            (!controlsOnly || c.IsControl) &&
            terms.All(term =>
                c.Name.Contains(term,
                    StringComparison.OrdinalIgnoreCase) ||
                (c.ProgId?.Contains(term,
                    StringComparison.OrdinalIgnoreCase) ?? false) ||
                c.FilePath.Contains(term,
                    StringComparison.OrdinalIgnoreCase)))
            .ToList();
    }
}

public static class RegisteredComCatalogBuilder
{
    /// <summary>Implemented Categories GUID for ActiveX controls.</summary>
    public const string ControlCategoryGuid =
        "{40FC6ED4-2438-11CF-A3DB-080036F12502}";

    public static RegisteredComCatalog Build(
        RegisteredComSnapshot snapshot,
        Func<string, string>? expandVariables = null)
    {
        expandVariables ??= Environment.ExpandEnvironmentVariables;
        var skipped = 0;

        // Type libraries by GUID (both views merged): name/version/
        // path source for control entries and standalone entries.
        var typeLibs = new Dictionary<string, TypeLibInfo>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var raw in snapshot.TypeLibs)
        {
            var path = CleanPath(raw.Win32Path ?? raw.Win64Path,
                expandVariables);
            if (!typeLibs.TryGetValue(raw.Guid, out var info))
                typeLibs[raw.Guid] = info = new TypeLibInfo(raw.Guid);
            // Prefer the highest version seen for the GUID.
            if (CompareVersions(raw.Version, info.Version) >= 0)
            {
                info.Version = raw.Version;
                if (raw.Name is { Length: > 0 }) info.Name = raw.Name;
                if (path is not null) info.Path = path;
            }
            info.Is32Bit |= raw.Is32BitView;
            info.Is64Bit |= !raw.Is32BitView;
        }

        var components = new List<RegisteredComComponent>();
        var byClsid = new Dictionary<string, int>(
            StringComparer.OrdinalIgnoreCase);
        var claimedTypeLibs = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);

        foreach (var raw in snapshot.Clsids)
        {
            var isControl = raw.HasControlSubkey ||
                raw.ImplementedCategories.Any(c => c.Equals(
                    ControlCategoryGuid,
                    StringComparison.OrdinalIgnoreCase));
            var path = CleanPath(raw.InprocServer32, expandVariables);
            if (path is not null &&
                path.EndsWith(".ocx", StringComparison.OrdinalIgnoreCase))
                isControl = true;
            if (!isControl)
                continue; // plain coclasses are not listed (see header)
            if (path is null ||
                FileNameOf(path).Equals("mscoree.dll",
                    StringComparison.OrdinalIgnoreCase))
            {
                skipped++;
                continue;
            }

            TypeLibInfo? typeLib = null;
            if (raw.TypeLibGuid is not null)
                typeLibs.TryGetValue(raw.TypeLibGuid, out typeLib);
            if (typeLib is not null)
                claimedTypeLibs.Add(typeLib.Guid);

            var name = FirstNonEmpty(raw.Name, raw.ProgId,
                ProjectReference.FileStem(path));
            var component = new RegisteredComComponent(
                name, raw.Clsid, raw.ProgId,
                raw.TypeLibGuid ?? typeLib?.Guid,
                FirstNonEmpty(raw.Version, typeLib?.Version),
                path, IsControl: true,
                Is32Bit: raw.Is32BitView,
                Is64Bit: !raw.Is32BitView);

            if (byClsid.TryGetValue(raw.Clsid, out var index))
            {
                // Same CLSID in both views: one row, both bitnesses.
                var existing = components[index];
                components[index] = existing with
                {
                    Is32Bit = existing.Is32Bit || component.Is32Bit,
                    Is64Bit = existing.Is64Bit || component.Is64Bit,
                };
            }
            else
            {
                byClsid[raw.Clsid] = components.Count;
                components.Add(component);
            }
        }

        // Type libraries no listed control claimed: standalone
        // reference entries (VB6 References dialog material).
        foreach (var info in typeLibs.Values)
        {
            if (claimedTypeLibs.Contains(info.Guid)) continue;
            if (info.Path is null ||
                FileNameOf(info.Path).Equals("mscoree.dll",
                    StringComparison.OrdinalIgnoreCase))
            {
                skipped++;
                continue;
            }
            var isOcx = info.Path.EndsWith(
                ".ocx", StringComparison.OrdinalIgnoreCase);
            components.Add(new RegisteredComComponent(
                FirstNonEmpty(info.Name,
                    ProjectReference.FileStem(info.Path)),
                Clsid: null, ProgId: null, info.Guid, info.Version,
                info.Path, IsControl: isOcx,
                info.Is32Bit, info.Is64Bit));
        }

        components.Sort((a, b) => string.Compare(
            a.Name, b.Name, StringComparison.OrdinalIgnoreCase));
        return new RegisteredComCatalog(components, skipped);
    }

    private sealed class TypeLibInfo(string guid)
    {
        public string Guid { get; } = guid;
        public string? Name;
        public string? Version;
        public string? Path;
        public bool Is32Bit;
        public bool Is64Bit;
    }

    /// <summary>File name of a Windows path on any OS (backslash
    /// is not a separator to Path.GetFileName on Linux).</summary>
    private static string FileNameOf(string path) =>
        path[(path.LastIndexOfAny(new[] { '\\', '/' }) + 1)..];

    private static string? CleanPath(
        string? raw, Func<string, string> expandVariables)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        var path = expandVariables(raw.Trim().Trim('"'));
        return path.Length == 0 ? null : path;
    }

    private static string FirstNonEmpty(params string?[] values) =>
        values.FirstOrDefault(v => !string.IsNullOrWhiteSpace(v)) ?? "";

    private static int CompareVersions(string? a, string? b)
    {
        var pa = (a ?? "").Split('.');
        var pb = (b ?? "").Split('.');
        for (var i = 0; i < Math.Max(pa.Length, pb.Length); i++)
        {
            var na = i < pa.Length &&
                     int.TryParse(pa[i], out var x) ? x : 0;
            var nb = i < pb.Length &&
                     int.TryParse(pb[i], out var y) ? y : 0;
            if (na != nb) return na.CompareTo(nb);
        }
        return 0;
    }
}
