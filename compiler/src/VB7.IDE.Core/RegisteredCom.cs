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
//
// Stability (2026-12-13, list items appeared/disappeared): the
// catalog is a deterministic function of the registry contents,
// not of enumeration order. Raw rows are merged in a sorted
// order (registry enumeration order is unspecified) and the
// final sort is a total order (name, then CLSID/GUID, then
// path...), because duplicate display names are common and a
// name-only unstable List.Sort reshuffled those rows between
// loads. RegisteredComLoader below owns the async load: once
// per dialog, generation-guarded so a slow/stale completion
// (or one landing after the dialog closed) cannot rebuild the
// list under the user.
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

    /// <summary>Identity of this row across list rebuilds (same
    /// component -> same key, distinct components -> distinct
    /// keys even when display names collide). The dialog uses it
    /// to preserve selection/scroll and to skip re-rendering an
    /// unchanged list instead of clearing and re-adding rows.</summary>
    public string StableKey => string.Join("\u001f",
        Name.ToUpperInvariant(),
        (Clsid ?? "").ToUpperInvariant(),
        (ProgId ?? "").ToUpperInvariant(),
        (TypeLibGuid ?? "").ToUpperInvariant(),
        Version ?? "",
        FilePath.ToUpperInvariant(),
        IsControl ? "1" : "0",
        Is32Bit ? "1" : "0",
        Is64Bit ? "1" : "0");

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
        // Merge in a deterministic order (highest version first,
        // 32-bit view before 64-bit, then path/name): registry
        // enumeration order is unspecified, and letting the last
        // equal-version row win made name/path flip between loads.
        var typeLibs = new Dictionary<string, TypeLibInfo>(
            StringComparer.OrdinalIgnoreCase);
        var sortedTypeLibs = snapshot.TypeLibs
            .OrderBy(r => r.Guid, StringComparer.OrdinalIgnoreCase)
            .ThenByDescending(r => r.Version,
                Comparer<string>.Create(CompareVersions))
            .ThenByDescending(r => r.Is32BitView)
            .ThenBy(r => r.Win32Path ?? r.Win64Path ?? "",
                StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.Name ?? "",
                StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.Guid, StringComparer.Ordinal)
            .ToList();
        foreach (var raw in sortedTypeLibs)
        {
            var path = CleanPath(raw.Win32Path ?? raw.Win64Path,
                expandVariables);
            if (!typeLibs.TryGetValue(raw.Guid, out var info))
                typeLibs[raw.Guid] = info = new TypeLibInfo(raw.Guid);
            // Highest version wins; the sort puts it first, so
            // only fill gaps from equal-version rows (never let a
            // later row overwrite a name/path already chosen).
            if (info.Version is null)
            {
                info.Version = raw.Version;
                if (raw.Name is { Length: > 0 }) info.Name = raw.Name;
                info.Path = path;
            }
            else if (CompareVersions(raw.Version, info.Version) == 0)
            {
                if (info.Name is null && raw.Name is { Length: > 0 })
                    info.Name = raw.Name;
                info.Path ??= path;
            }
            info.Is32Bit |= raw.Is32BitView;
            info.Is64Bit |= !raw.Is32BitView;
        }

        var components = new List<RegisteredComComponent>();
        var byClsid = new Dictionary<string, int>(
            StringComparer.OrdinalIgnoreCase);
        var claimedTypeLibs = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);

        // Same CLSID in both views merges into one row whose
        // name/path come from the first row seen; sort first
        // (32-bit view wins, matching where OCXs live) so that
        // choice does not depend on enumeration order.
        var sortedClsids = snapshot.Clsids
            .OrderBy(r => r.Clsid, StringComparer.OrdinalIgnoreCase)
            .ThenByDescending(r => r.Is32BitView)
            .ThenBy(r => r.InprocServer32 ?? "",
                StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.Name ?? "",
                StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.ProgId ?? "",
                StringComparer.OrdinalIgnoreCase)
            .ThenBy(r => r.Clsid, StringComparer.Ordinal)
            .ToList();
        foreach (var raw in sortedClsids)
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
        foreach (var info in typeLibs.Values.OrderBy(
                     i => i.Guid, StringComparer.OrdinalIgnoreCase))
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

        components.Sort(CompareComponents);
        return new RegisteredComCatalog(components, skipped);
    }

    /// <summary>Total ordering for catalog rows: name first (what
    /// the user scans), then CLSID / type-library GUID, path,
    /// ProgID and version, so rows that share a display name --
    /// common in a real registry -- keep the same relative order
    /// on every load. A name-only sort left those ties to the
    /// unstable List.Sort and to enumeration order, which is
    /// what made items appear to move/vanish between refreshes.
    /// Filter() preserves this order, so a given search always
    /// renders the same rows in the same order.</summary>
    public static int CompareComponents(
        RegisteredComComponent a, RegisteredComComponent b)
    {
        var result = CompareText(a.Name, b.Name);
        if (result != 0) return result;
        result = CompareNullable(a.Clsid, b.Clsid);
        if (result != 0) return result;
        result = CompareNullable(a.TypeLibGuid, b.TypeLibGuid);
        if (result != 0) return result;
        result = CompareText(a.FilePath, b.FilePath);
        if (result != 0) return result;
        result = CompareNullable(a.ProgId, b.ProgId);
        if (result != 0) return result;
        result = CompareVersions(a.Version, b.Version);
        if (result != 0) return result;
        result = CompareNullable(a.Version, b.Version);
        if (result != 0) return result;
        result = b.IsControl.CompareTo(a.IsControl);
        if (result != 0) return result;
        result = a.Is32Bit.CompareTo(b.Is32Bit);
        if (result != 0) return result;
        return a.Is64Bit.CompareTo(b.Is64Bit);
    }

    private static int CompareText(string a, string b)
    {
        var result = string.Compare(
            a, b, StringComparison.OrdinalIgnoreCase);
        return result != 0 ? result
            : string.Compare(a, b, StringComparison.Ordinal);
    }

    private static int CompareNullable(string? a, string? b) =>
        a is null || b is null
            ? (a is null).CompareTo(b is null) // nulls last
            : CompareText(a, b);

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

/// <summary>
/// Async load state for one Add Reference dialog session: the
/// registered-component catalog is enumerated once, off the UI
/// thread, and cached here; tab switches and search keystrokes
/// only re-filter the cached catalog (Shown), never re-read the
/// registry.
///
/// Generation guard: every load gets a generation number and
/// only the newest generation may publish its result. A slow
/// load finishing after a newer one, or after Close() (dialog
/// dismissed while the registry was still being read), is
/// dropped instead of rebuilding the list under the user or
/// touching a disposed dialog. Headless, so the completion
/// ordering is tested with fixture sources (IdeCheck).
/// </summary>
public sealed class RegisteredComLoader
{
    // Completions publish from a background thread while Close()
    // runs on the UI thread; serialize the state transitions.
    private readonly object _gate = new();
    private int _generation;
    private bool _closed;
    private bool _hasLoaded;

    // Filter cache: same catalog + same normalized query +
    // same controls-only flag returns the same list instance,
    // so the dialog can tell "nothing changed" apart from a
    // real change and skip re-rendering entirely. Bounded:
    // search text is unbounded, so drop the cache wholesale
    // past a small number of distinct queries.
    private readonly Dictionary<string,
        IReadOnlyList<RegisteredComComponent>> _shownCache = new();

    public RegisteredComCatalog? Catalog { get; private set; }

    /// <summary>Display-ready load failure / unavailable reason,
    /// or null. Set only by the current generation.</summary>
    public string? Error { get; private set; }

    public bool IsLoading { get; private set; }
    public bool IsClosed => _closed;

    /// <summary>Start a load unless one is already running or
    /// has completed (load once per dialog; a failed load may
    /// be retried). forceRestart supersedes an in-flight load:
    /// its completion will be ignored. Returns false when no
    /// load was started (already loading/loaded, or closed).</summary>
    public bool TryBeginLoad(
        out int generation, bool forceRestart = false)
    {
        lock (_gate)
        {
            generation = _generation;
            if (_closed) return false;
            if (!forceRestart && (IsLoading || _hasLoaded))
                return false;
            generation = ++_generation;
            IsLoading = true;
            Error = null;
            return true;
        }
    }

    /// <summary>Publish a finished load. False (result dropped)
    /// when the dialog closed meanwhile or a newer load has
    /// superseded this generation.</summary>
    public bool TryComplete(
        int generation, RegisteredComCatalog catalog)
    {
        lock (_gate)
        {
            if (_closed || generation != _generation || !IsLoading)
                return false;
            Catalog = catalog;
            Error = null;
            IsLoading = false;
            _hasLoaded = true;
            _shownCache.Clear();
            return true;
        }
    }

    /// <summary>Publish a load failure; same generation guard
    /// as TryComplete, so a stale error cannot replace a list
    /// that loaded fine (or flash into a closed dialog).</summary>
    public bool TryFail(int generation, string error)
    {
        lock (_gate)
        {
            if (_closed || generation != _generation || !IsLoading)
                return false;
            Error = error;
            IsLoading = false;
            return true;
        }
    }

    /// <summary>Dialog dismissed: any in-flight completion is
    /// dropped and no new load starts.</summary>
    public void Close()
    {
        lock (_gate)
        {
            _closed = true;
            _generation++; // invalidate in-flight generations
            IsLoading = false;
        }
    }

    /// <summary>Rows for the current search/filter, from the
    /// cached catalog. Repeated calls with equivalent input
    /// (tab switch, re-render) return the same instance in the
    /// catalog's deterministic order.</summary>
    public IReadOnlyList<RegisteredComComponent> Shown(
        string? query, bool controlsOnly)
    {
        lock (_gate)
        {
            if (Catalog is null)
                return Array.Empty<RegisteredComComponent>();
            var terms = (query ?? "").Split(
                new[] { ' ', '\t' },
                StringSplitOptions.RemoveEmptyEntries);
            var key = (controlsOnly ? "1|" : "0|") + string.Join(
                " ", terms.Select(t => t.ToLowerInvariant()));
            if (_shownCache.TryGetValue(key, out var cached))
                return cached;
            if (_shownCache.Count >= 32) _shownCache.Clear();
            var shown = Catalog.Filter(query, controlsOnly);
            _shownCache[key] = shown;
            return shown;
        }
    }

    /// <summary>Enumerate + build off the caller's thread and
    /// publish through the generation guard. Returns true when
    /// this load's outcome (catalog or error) was published,
    /// false when it was superseded/closed or no load started.
    /// Never throws for source failures; they land in Error.</summary>
    public async Task<bool> LoadAsync(
        IRegisteredComSource source,
        Func<string, string>? expandVariables = null,
        bool forceRestart = false)
    {
        if (!TryBeginLoad(out var generation, forceRestart))
            return false;
        if (!source.IsAvailable)
            return TryFail(generation,
                source.UnavailableReason ??
                "Registered COM/OCX components are unavailable.");
        RegisteredComCatalog catalog;
        try
        {
            catalog = await Task.Run(() =>
                RegisteredComCatalogBuilder.Build(
                    source.Read(), expandVariables))
                .ConfigureAwait(false);
        }
        catch (Exception ex)
        {
            return TryFail(generation,
                "Could not read the registry: " + ex.Message +
                " Browse for a file instead.");
        }
        return TryComplete(generation, catalog);
    }
}
