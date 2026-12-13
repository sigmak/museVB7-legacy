using VB7.Compiler;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// Add Reference dialog state (stabilization, 2026-12-13).
//
// Root cause of the reported instability: the dialog kept its state
// in the WinForms controls themselves and applied every Add button
// straight to the project. Rebuilding a list (search/filter, or
// reopening the dialog) re-derived the checkmarks from the project,
// so in-dialog checks vanished; unchecking an already-added OCX did
// nothing and the next refresh re-checked it ("reset"); the .NET /
// OCX browse fields started blank on every open even when the
// project already had those references configured.
//
// This model is the single source of truth for one dialog session:
//   - constructed from the project (current references + toolbox
//     choices, browse fields pre-filled from configured references);
//   - every tab renders from it and every edit writes into it, so
//     tab switches and list rebuilds (search/filter) cannot lose
//     in-dialog edits;
//   - nothing touches the project until Apply() (the OK button),
//     which validates first and then swaps the reference/toolbox
//     lists in one step; Cancel simply drops the model.
// Headless, so the open -> check -> switch tabs -> reopen loop is
// tested on Linux (IdeCheck).
// ---------------------------------------------------------------------

public sealed class ReferenceDialogState
{
    private readonly ProjectSession _session;
    private readonly List<ProjectReference> _originalReferences;
    private readonly List<ToolboxControlEntry> _originalToolbox;
    private readonly List<ProjectReference> _references;
    private readonly List<ToolboxControlEntry> _toolbox;

    public ReferenceDialogState(ProjectSession session)
    {
        _session = session;
        _originalReferences = session.Project.References
            .Select(Clone).ToList();
        _originalToolbox = session.Project.ToolboxControls.ToList();
        _references = _originalReferences.Select(Clone).ToList();
        _toolbox = _originalToolbox.ToList();

        // Pre-fill the browse fields from what is already configured,
        // so reopening the dialog shows the current setup instead of
        // a blank form.
        var dotNet = _references.FirstOrDefault(r =>
            r.Kind == ReferenceKind.DotNetAssembly);
        if (dotNet?.ResolvePath(session.ProjectDirectory) is { } dll &&
            File.Exists(dll))
        {
            NetPath = dll;
            try { NetCatalog = AssemblyCatalog.Read(dll); }
            catch (InvalidDataException) { NetCatalog = null; }
        }
        var ocx = _references.FirstOrDefault(r =>
            r.Kind == ReferenceKind.OcxControl);
        if (ocx is not null)
        {
            OcxPath = ocx.ResolvePath(session.ProjectDirectory) ??
                      ocx.Path;
            OcxName = ocx.Name;
        }
    }

    /// <summary>Staged references (what Current shows; the project
    /// itself is untouched until Apply).</summary>
    public IReadOnlyList<ProjectReference> References => _references;

    /// <summary>Staged toolbox choices.</summary>
    public IReadOnlyList<ToolboxControlEntry> ToolboxControls =>
        _toolbox;

    /// <summary>True when staged state differs from the project.</summary>
    public bool IsDirty =>
        !_references.Select(r => r.Identity).SequenceEqual(
            _originalReferences.Select(r => r.Identity)) ||
        !_toolbox.SequenceEqual(_originalToolbox);

    // ---- dialog field state (survives tab switches / rebuilds) ------

    public int SelectedTabIndex { get; set; }
    public string? NetPath { get; private set; }
    public AssemblyCatalogInfo? NetCatalog { get; private set; }
    public string? OcxPath { get; private set; }
    public string OcxName { get; set; } = "";
    public string ComSearch { get; set; } = "";
    public bool ComControlsOnly { get; set; } = true;

    // ---- .NET tab ------------------------------------------------------

    /// <summary>Browse result: remember the assembly, stage the
    /// reference, and (only when it is newly added) pre-check all
    /// its designable controls so they land in the toolbox — the
    /// user can uncheck. Throws InvalidDataException for a native
    /// dll/ocx, before staging anything.</summary>
    public AssemblyCatalogInfo StageDotNetAssembly(string assemblyPath)
    {
        var catalog = AssemblyCatalog.Read(assemblyPath);
        NetPath = Path.GetFullPath(assemblyPath);
        NetCatalog = catalog;
        var reference = new ProjectReference(
            ReferenceKind.DotNetAssembly, catalog.AssemblyName,
            _session.StoredReferencePath(assemblyPath))
        {
            Version = catalog.Version,
        };
        var isNew = !_references.Any(r => SameReference(r, reference));
        if (isNew)
            _references.Add(reference);
        if (isNew && !_toolbox.Any(e => e.AssemblyName.Equals(
                catalog.AssemblyName,
                StringComparison.OrdinalIgnoreCase)))
        {
            foreach (var type in catalog.ControlTypes)
                _toolbox.Add(new ToolboxControlEntry(
                    reference.Path, type.FullName));
        }
        return catalog;
    }

    public bool IsDotNetControlChecked(string fullTypeName) =>
        NetCatalog is not null && _toolbox.Any(e =>
            e.FullTypeName.Equals(fullTypeName,
                StringComparison.OrdinalIgnoreCase) &&
            e.AssemblyName.Equals(NetCatalog.AssemblyName,
                StringComparison.OrdinalIgnoreCase));

    public void SetDotNetControlChecked(
        string fullTypeName, bool chosen)
    {
        if (NetCatalog is null || NetPath is null) return;
        // Checking a control implies the assembly reference itself.
        if (chosen && !_references.Any(r =>
                r.Kind == ReferenceKind.DotNetAssembly &&
                r.Name.Equals(NetCatalog.AssemblyName,
                    StringComparison.OrdinalIgnoreCase)))
            StageDotNetAssembly(NetPath);
        var storedPath = _references.FirstOrDefault(r =>
                r.Kind == ReferenceKind.DotNetAssembly &&
                r.Name.Equals(NetCatalog.AssemblyName,
                    StringComparison.OrdinalIgnoreCase))?.Path ??
            _session.StoredReferencePath(NetPath);
        var existing = _toolbox.FirstOrDefault(e =>
            e.FullTypeName.Equals(fullTypeName,
                StringComparison.OrdinalIgnoreCase) &&
            e.AssemblyName.Equals(NetCatalog.AssemblyName,
                StringComparison.OrdinalIgnoreCase));
        if (chosen && existing is null)
            _toolbox.Add(new ToolboxControlEntry(
                storedPath, fullTypeName));
        else if (!chosen && existing is not null)
            _toolbox.Remove(existing);
    }

    // ---- COM / OCX tab ---------------------------------------------------

    /// <summary>Browse result for an unregistered OCX/COM file:
    /// remember the fields; staging happens on the Add button so a
    /// stray browse alone changes nothing.</summary>
    public void SetBrowsedOcx(string path)
    {
        OcxPath = Path.GetFullPath(path);
        if (OcxName.Trim().Length == 0)
            OcxName = ProjectReference.FileStem(path);
    }

    /// <summary>Stage the browsed OCX reference. Returns false when
    /// no file has been browsed yet.</summary>
    public bool StageBrowsedOcx()
    {
        if (OcxPath is null) return false;
        var reference = new ProjectReference(
            ReferenceKind.OcxControl,
            OcxName.Trim().Length == 0
                ? ProjectReference.FileStem(OcxPath)
                : OcxName.Trim(),
            _session.StoredReferencePath(OcxPath));
        if (!_references.Any(r => SameReference(r, reference)))
            _references.Add(reference);
        return true;
    }

    public bool IsRegisteredComChecked(
        RegisteredComComponent component)
    {
        var candidate = component.ToProjectReference();
        return _references.Any(r => SameReference(r, candidate));
    }

    /// <summary>Check = stage the reference, uncheck = stage its
    /// removal. Either way the project only changes on Apply, so
    /// Cancel restores exactly what was there.</summary>
    public void SetRegisteredComChecked(
        RegisteredComComponent component, bool chosen)
    {
        var candidate = component.ToProjectReference();
        if (chosen)
        {
            if (!_references.Any(r => SameReference(r, candidate)))
                _references.Add(candidate);
        }
        else
        {
            _references.RemoveAll(r => SameReference(r, candidate));
        }
    }

    // ---- Current tab -----------------------------------------------------

    /// <summary>Stage removal of the reference at index (Current
    /// tab order = staged order). Toolbox entries of a removed
    /// .NET assembly go with it.</summary>
    public bool RemoveReferenceAt(int index)
    {
        if (index < 0 || index >= _references.Count) return false;
        var reference = _references[index];
        _references.RemoveAt(index);
        if (reference.Kind == ReferenceKind.DotNetAssembly)
            _toolbox.RemoveAll(e => e.AssemblyName.Equals(
                reference.Name, StringComparison.OrdinalIgnoreCase));
        return true;
    }

    // ---- apply ------------------------------------------------------------

    /// <summary>Validate, then swap the project's reference/toolbox
    /// lists for the staged ones in one step. Validation failure
    /// (a staged .NET assembly that vanished or stopped being a
    /// .NET assembly) throws before anything is mutated.</summary>
    public void Apply()
    {
        foreach (var reference in _references.Where(r =>
                     r.Kind == ReferenceKind.DotNetAssembly))
        {
            var path = reference.ResolvePath(
                _session.ProjectDirectory);
            if (path is null || !File.Exists(path))
                throw new InvalidDataException(
                    $"Referenced assembly not found: {reference.Path}");
            AssemblyCatalog.Read(path); // throws when not .NET
        }
        _session.ReplaceReferences(
            _references.Select(Clone).ToList(), _toolbox.ToList());
    }

    /// <summary>Same reference? Identity, or same COM GUID + kind
    /// (VB6 Object= bare file name vs registered full path), or
    /// same kind + same normalized path, or an OCX whose bare file
    /// name matches the other side's file name.</summary>
    internal static bool SameReference(
        ProjectReference a, ProjectReference b)
    {
        if (a.Identity == b.Identity) return true;
        if (a.Kind != b.Kind) return false;
        if (a.Guid is not null && b.Guid is not null &&
            a.Guid.Equals(b.Guid, StringComparison.OrdinalIgnoreCase))
            return true;
        var pathA = NormalizePath(a.Path);
        var pathB = NormalizePath(b.Path);
        if (pathA.Length > 0 && pathA == pathB) return true;
        if (a.Kind == ReferenceKind.OcxControl &&
            (IsBareFileName(a.Path) || IsBareFileName(b.Path)) &&
            ProjectReference.FileStem(a.Path).Equals(
                ProjectReference.FileStem(b.Path),
                StringComparison.OrdinalIgnoreCase) &&
            ExtensionOf(a.Path).Equals(ExtensionOf(b.Path),
                StringComparison.OrdinalIgnoreCase))
            return true;
        return false;
    }

    private static string NormalizePath(string path) =>
        path.Trim().Trim('"').Replace('/', '\\')
            .ToLowerInvariant();

    private static bool IsBareFileName(string path) =>
        path.Length > 0 && !path.Contains('\\') && !path.Contains('/');

    private static string ExtensionOf(string path)
    {
        var file = path[(path.LastIndexOfAny(
            new[] { '\\', '/' }) + 1)..];
        var dot = file.LastIndexOf('.');
        return dot >= 0 ? file[dot..] : "";
    }

    private static ProjectReference Clone(ProjectReference r) =>
        new(r.Kind, r.Name, r.Path)
        {
            Guid = r.Guid,
            Version = r.Version,
            Description = r.Description,
        };
}
