using System.Text.RegularExpressions;
using VB7.Compiler;
using VB7.Compiler.ActiveX;
using VB7.Designer;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// Project session (roadmap phase 4): one open .vbp plus its documents.
// Forms are edited through DesignerSession (designer tree + code
// section); modules/classes are plain text. The session owns the
// project-level operations the IDE shell drives: add/remove/rename
// items, startup/project-name/exe-name settings, save, dirty state.
//
// File-system policy (kept consistent on disk at every step):
//   Add*      creates the file immediately; the .vbp entry is only
//             in memory (project dirty) until SaveProject/SaveAll.
//             An unsaved add leaves a harmless orphan file.
//   Rename    moves the file immediately, so it also saves the .vbp
//             immediately — the on-disk .vbp never points at a
//             missing file. The renamed document is saved too.
//   Remove    drops the entry in memory (project dirty); with
//             deleteFile the file goes too and the .vbp is saved
//             immediately, for the same reason as Rename.
// ---------------------------------------------------------------------

/// <summary>One open project file (form/module/class).</summary>
public sealed class ProjectDocument
{
    private string _text;       // module/class full text ("\n" endings)
    private string _savedText;  // module/class text at last save
    private SourceFormat _format = SourceFormat.Default;
    private SourceFormat _savedFormat = SourceFormat.Default;

    internal ProjectDocument(ProjectItem item, string fullPath,
        DesignerSession? designer, string? text,
        SourceFormat? format = null)
    {
        Item = item;
        FullPath = fullPath;
        Designer = designer;
        _text = SourceText.Normalize(text ?? "");
        _savedText = _text;
        if (format is { } detected)
        {
            _format = detected;
            _savedFormat = detected;
        }
        if (designer is not null)
            designer.Changed += () => ChangedCallback?.Invoke();
    }

    public ProjectItem Item { get; }
    public string FullPath { get; internal set; }

    /// <summary>Convenience: the item's current name.</summary>
    public string Name => Item.Name;

    /// <summary>Non-null for forms: the designer session editing it.</summary>
    public DesignerSession? Designer { get; }

    public bool IsDirty =>
        Designer is not null
            ? Designer.IsDirty
            : _text != _savedText || _format != _savedFormat;

    /// <summary>On-disk encoding + line endings (detected on load,
    /// preserved on save; the IDE status bar shows and converts
    /// these). For forms this is the .frm file's format.</summary>
    public SourceFormat Format =>
        Designer is not null ? Designer.Format : _format;

    /// <summary>Convert encoding/line endings; applies on next
    /// save and marks the document dirty until then.</summary>
    public void SetFormat(SourceFormat format)
    {
        if (Designer is not null)
        {
            Designer.SetFormat(format); // raises via ChangedCallback
            return;
        }
        if (format == _format) return;
        _format = format;
        ChangedCallback?.Invoke();
    }

    /// <summary>Raised (via the session) after edits; wired by
    /// ProjectSession so the shell can refresh dirty markers.</summary>
    internal Action? ChangedCallback { get; set; }

    /// <summary>The code the editor shows: a form's code section
    /// (Attribute/Option/handlers), or a module/class's full text.</summary>
    public string GetCodeText() =>
        Designer is not null ? Designer.Document.Code : _text;

    public void SetCodeText(string text)
    {
        if (Designer is not null)
        {
            Designer.ReplaceCode(text); // raises Designer.Changed
            return;
        }
        if (text == _text) return;
        _text = text;
        ChangedCallback?.Invoke();
    }

    /// <summary>The complete file text as it would be saved
    /// (designer section + code for forms).</summary>
    public string GetFullText() =>
        Designer is not null ? Designer.SaveToString() : _text;

    public void Save()
    {
        if (Designer is not null)
        {
            Designer.Save(FullPath);
            return;
        }
        SourceText.WriteFile(FullPath, _text, _format);
        _savedText = _text;
        _savedFormat = _format;
        ChangedCallback?.Invoke();
    }

    /// <summary>Replace the module/class text and mark it saved
    /// (rename writes the file itself).</summary>
    internal void SetTextSaved(string text)
    {
        _text = SourceText.Normalize(text);
        _savedText = _text;
        _savedFormat = _format;
    }
}

public sealed class ProjectSession
{
    private readonly List<ProjectDocument> _documents = new();
    private string _savedProjectText;
    private readonly SourceFormat _projectFormat;

    private ProjectSession(string projectPath, VbpProject project,
        SourceFormat projectFormat)
    {
        ProjectPath = Path.GetFullPath(projectPath);
        Project = project;
        _projectFormat = projectFormat;
        _savedProjectText = project.Serialize();
    }

    public string ProjectPath { get; }
    public string ProjectDirectory =>
        Path.GetDirectoryName(ProjectPath)!;
    public VbpProject Project { get; }
    public IReadOnlyList<ProjectDocument> Documents => _documents;

    /// <summary>Project file or any document has unsaved changes.</summary>
    public bool IsDirty =>
        Project.Serialize() != _savedProjectText ||
        _documents.Any(d => d.IsDirty);

    /// <summary>Raised after any project/document mutation
    /// (including designer edits inside a form).</summary>
    public event Action? Changed;

    // ---- opening / creating -------------------------------------------

    /// <summary>Open an existing .vbp. Throws FileNotFoundException
    /// with a clear message when the .vbp itself or any file it
    /// references is missing (all missing files are listed).</summary>
    public static ProjectSession Open(string vbpPath)
    {
        var fullPath = Path.GetFullPath(vbpPath);
        if (!File.Exists(fullPath))
            throw new FileNotFoundException(
                $"Project file not found:\n{fullPath}", fullPath);
        var (vbpText, vbpFormat) = SourceText.ReadFile(fullPath);
        var project = VbpProject.Parse(vbpText);
        var session = new ProjectSession(fullPath, project, vbpFormat);
        var missing = project.Items
            .Select(item => (item, path: session.ResolveItemPath(item)))
            .Where(x => !File.Exists(x.path))
            .ToList();
        if (missing.Count > 0)
            throw new FileNotFoundException(
                $"Cannot open {Path.GetFileName(fullPath)}: " +
                "file(s) referenced by the project are missing:\n" +
                string.Join("\n", missing.Select(x =>
                    $"- {x.item.RelativePath}")) +
                "\nRestore the missing file(s), or remove their " +
                "entries from the .vbp.",
                missing[0].path);
        foreach (var item in project.Items)
            session._documents.Add(session.LoadDocument(item));
        session.SyncCustomControls();
        // Syncing a form's real name into Item.Name (LoadDocument)
        // must not dirty the project: the .vbp stores only the file.
        session._savedProjectText = project.Serialize();
        return session;
    }

    /// <summary>Create a Standard EXE project on disk (see
    /// ProjectTemplate) and open it. When a project of the same name
    /// already exists in the folder, throws IOException unless
    /// overwrite is true (the shell asks the user first) — never
    /// overwrites silently.</summary>
    public static ProjectSession CreateNew(
        string directory, string projectName, bool overwrite = false)
    {
        ProjectTemplate.CreateStandardExe(directory, projectName, overwrite);
        return Open(Path.Combine(directory, projectName + ".vbp"));
    }

    private ProjectDocument LoadDocument(ProjectItem item)
    {
        var fullPath = ResolveItemPath(item);
        ProjectDocument document;
        if (item.Kind == ProjectItemKind.Form)
        {
            var designer = DesignerSession.Open(fullPath);
            item.Name = designer.Document.Root.Name;
            document = new ProjectDocument(item, fullPath, designer, null);
        }
        else
        {
            var (text, format) = SourceText.ReadFile(fullPath);
            document = new ProjectDocument(
                item, fullPath, null, text, format);
        }
        document.ChangedCallback = RaiseChanged;
        return document;
    }

    private string ResolveItemPath(ProjectItem item) => Path.GetFullPath(
        Path.Combine(ProjectDirectory,
            item.RelativePath.Replace('\\', Path.DirectorySeparatorChar)));

    // ---- add / remove / rename ------------------------------------------

    public ProjectDocument AddForm(string name) =>
        AddItem(ProjectItemKind.Form, name);

    public ProjectDocument AddModule(string name) =>
        AddItem(ProjectItemKind.Module, name);

    public ProjectDocument AddClass(string name) =>
        AddItem(ProjectItemKind.Class, name);

    private ProjectDocument AddItem(ProjectItemKind kind, string name)
    {
        name = name.Trim();
        ValidateNewName(name);
        var extension = kind switch
        {
            ProjectItemKind.Form => ".frm",
            ProjectItemKind.Module => ".bas",
            _ => ".cls",
        };
        var relativePath = name + extension;
        var fullPath = Path.Combine(ProjectDirectory, relativePath);
        if (File.Exists(fullPath))
            throw new InvalidOperationException(
                $"File already exists: {relativePath}");
        var item = new ProjectItem(kind, name, relativePath);
        ProjectDocument document;
        if (kind == ProjectItemKind.Form)
        {
            var designer = DesignerSession.NewForm(name);
            designer.Save(fullPath);
            document = new ProjectDocument(item, fullPath, designer, null);
        }
        else
        {
            var text = kind == ProjectItemKind.Module
                ? ModuleTemplate(name)
                : ClassTemplate(name);
            SourceText.WriteFile(fullPath, text, SourceFormat.Default);
            document = new ProjectDocument(item, fullPath, null, text,
                SourceFormat.Default);
        }
        document.ChangedCallback = RaiseChanged;
        Project.Items.Add(item);
        _documents.Add(document);
        // A form added after references were set must still get
        // the OCX/custom models, or its controls render as
        // placeholders (2026-12-13).
        SyncCustomControls();
        RaiseChanged();
        return document;
    }

    internal static string ModuleTemplate(string name) =>
        $"Attribute VB_Name = \"{name}\"\nOption Explicit\n";

    internal static string ClassTemplate(string name) =>
        "VERSION 1.0 CLASS\n" +
        "BEGIN\n" +
        "  MultiUse = -1  'True\n" +
        "END\n" +
        $"Attribute VB_Name = \"{name}\"\n" +
        "Attribute VB_GlobalNameSpace = False\n" +
        "Attribute VB_Creatable = True\n" +
        "Attribute VB_PredeclaredId = False\n" +
        "Attribute VB_Exposed = False\n" +
        "Option Explicit\n";

    public void RemoveItem(ProjectDocument doc, bool deleteFile = false)
    {
        if (!_documents.Remove(doc))
            throw new ArgumentException(
                "Document is not part of this project", nameof(doc));
        Project.Items.Remove(doc.Item);
        if (Project.Startup is not null &&
            Project.Startup.Equals(doc.Item.Name,
                StringComparison.OrdinalIgnoreCase))
            Project.Startup = null; // vb7c falls back to first form
        if (deleteFile)
        {
            if (File.Exists(doc.FullPath)) File.Delete(doc.FullPath);
            SaveProject(); // keep on-disk .vbp consistent (see header)
        }
        RaiseChanged();
    }

    /// <summary>
    /// Rename an item: file moved on disk (same extension and folder),
    /// .vbp entry updated and saved, form root name + Attribute
    /// VB_Name updated (DesignerSession.Rename, which also rewrites
    /// code references/handlers), module/class Attribute VB_Name
    /// updated, Startup followed when it pointed at the item.
    /// Throws ArgumentException on an invalid/duplicate name.
    /// </summary>
    public void RenameItem(ProjectDocument doc, string newName)
    {
        if (!_documents.Contains(doc))
            throw new ArgumentException(
                "Document is not part of this project", nameof(doc));
        newName = newName.Trim();
        ValidateName(newName);
        if (newName == doc.Item.Name) return;
        if (_documents.Any(d => d != doc && d.Item.Name.Equals(
                newName, StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException(
                $"Name '{newName}' is already in use in this project");

        var oldName = doc.Item.Name;
        var oldFullPath = doc.FullPath;
        var extension = Path.GetExtension(doc.Item.RelativePath);
        var directoryPart = DirectoryPartOf(doc.Item.RelativePath);
        var newRelativePath = directoryPart + newName + extension;
        var newFullPath = Path.GetFullPath(Path.Combine(
            ProjectDirectory,
            newRelativePath.Replace('\\', Path.DirectorySeparatorChar)));
        var caseOnly = newFullPath.Equals(oldFullPath,
            StringComparison.OrdinalIgnoreCase);
        if (!caseOnly && File.Exists(newFullPath))
            throw new InvalidOperationException(
                $"File already exists: {newRelativePath}");

        // Move the file first (via a temp name for case-only renames,
        // which Windows filesystems otherwise treat as no-ops).
        if (caseOnly && newFullPath != oldFullPath)
        {
            var temp = oldFullPath + ".vb7rename";
            File.Move(oldFullPath, temp);
            File.Move(temp, newFullPath);
        }
        else if (!caseOnly)
        {
            File.Move(oldFullPath, newFullPath);
        }

        doc.FullPath = newFullPath;
        doc.Item.RelativePath = newRelativePath;
        doc.Item.Name = newName;

        if (doc.Designer is not null)
        {
            doc.Designer.Rename(doc.Designer.Document.Root, newName);
            doc.Designer.Save(newFullPath);
        }
        else
        {
            var text = SetAttributeVbName(
                doc.GetCodeText(), newName, doc.Item.Kind);
            SourceText.WriteFile(newFullPath, text, doc.Format);
            doc.SetTextSaved(text);
        }

        if (Project.Startup is not null &&
            Project.Startup.Equals(oldName,
                StringComparison.OrdinalIgnoreCase))
            Project.Startup = newName;
        SaveProject(); // file already moved; keep .vbp consistent
        RaiseChanged();
    }

    private static string DirectoryPartOf(string relativePath)
    {
        var slash = relativePath.LastIndexOfAny(new[] { '/', '\\' });
        return slash >= 0 ? relativePath[..(slash + 1)] : "";
    }

    /// <summary>Set/replace Attribute VB_Name in module/class text.
    /// When absent it is inserted at the top — except in a class,
    /// where it must follow the VERSION/BEGIN/END header block.</summary>
    internal static string SetAttributeVbName(
        string text, string name, ProjectItemKind kind)
    {
        var attribute = $"Attribute VB_Name = \"{name}\"";
        var replaced = Regex.Replace(text,
            @"(?im)^[ \t]*Attribute\s+VB_Name\s*=\s*""[^""]*""",
            attribute.Replace("$", "$$"));
        if (replaced != text) return replaced;
        if (kind == ProjectItemKind.Class)
        {
            var header = Regex.Match(text,
                @"(?is)\AVERSION\s+1\.0\s+CLASS.*?^END[ \t]*\r?\n",
                RegexOptions.Multiline);
            if (header.Success)
                return text[..header.Length] + attribute + "\n" +
                       text[header.Length..];
        }
        return attribute + "\n" + text;
    }

    // ---- project settings -------------------------------------------------

    /// <summary>Startup form name, "Sub Main", or null (first form).</summary>
    public void SetStartup(string? startup)
    {
        Project.Startup = string.IsNullOrWhiteSpace(startup)
            ? null
            : startup.Trim();
        RaiseChanged();
    }

    public void SetProjectName(string name)
    {
        ValidateName(name.Trim());
        Project.Name = name.Trim();
        RaiseChanged();
    }

    /// <summary>ExeName32 value, or null/empty to clear it.</summary>
    public void SetExeName(string? exeName)
    {
        Project.ExeName = string.IsNullOrWhiteSpace(exeName)
            ? null
            : exeName.Trim();
        RaiseChanged();
    }

    /// <summary>Deployment form for Make (roadmap phase 5). Stored
    /// in the .vbp as VB7Deploy=; the framework-dependent default
    /// writes no key.</summary>
    public void SetDeployment(DeploymentMode mode)
    {
        Project.Deployment = mode;
        RaiseChanged();
    }

    /// <summary>Keep the generated C# in the Make output folder
    /// instead of obj/ next to the project (default: obj/, so bin/
    /// holds only the runnable files). Stored in the .vbp as
    /// VB7KeepGenerated=1; the default writes no key.</summary>
    public void SetKeepGenerated(bool keep)
    {
        Project.KeepGenerated = keep;
        RaiseChanged();
    }

    /// <summary>Version information (VB6 Make tab) + auto-increment
    /// flag. Stored in the .vbp Version* keys; defaults write none.</summary>
    public void SetVersionInfo(VersionInfo version, bool autoIncrement)
    {
        Project.SetVersion(version, autoIncrement);
        RaiseChanged();
    }

    /// <summary>Project icon (VB7Icon= in the .vbp): relative
    /// .ico path, or null for startup-form/default icon.</summary>
    public void SetProjectIcon(string? relativePath)
    {
        Project.Icon = string.IsNullOrWhiteSpace(relativePath)
            ? null : relativePath.Trim();
        RaiseChanged();
    }

    /// <summary>Choose a project icon file: validate it, copy it
    /// into the project folder, and record the relative name.
    /// Throws IOException on a same-name conflict unless
    /// overwrite (the shell asks first); CompileException when
    /// the file is not a valid .ico.</summary>
    public string ImportProjectIcon(string sourcePath,
        bool overwrite = false)
    {
        var fileName = IconImport.CopyInto(
            sourcePath, ProjectDirectory, overwrite);
        SetProjectIcon(fileName);
        return fileName;
    }

    /// <summary>Full path of the project icon, or null when unset.
    /// The file may be missing (the UI shows a placeholder and
    /// vb7c reports it clearly at Make).</summary>
    public string? ProjectIconPath => Project.Icon is null
        ? null
        : Path.GetFullPath(Path.Combine(ProjectDirectory,
            Project.Icon.Replace('\\', Path.DirectorySeparatorChar)));

    /// <summary>Keep the model in sync after vb7c auto-incremented
    /// RevisionVer in the .vbp during a successful build.</summary>
    public bool AutoIncrementVersionEnabled =>
        Project.AutoIncrementVersion;

    public void SyncAutoIncrementedVersion()
    {
        if (!Project.AutoIncrementVersion) return;
        Project.IncrementRevision();
        SaveProject();
    }

    // ---- external references (DLL/OCX, 2026-12-13) ---------------------------

    /// <summary>Add a reference. Duplicate identity is ignored
    /// (returns the existing entry). The .vbp entry is in memory
    /// until SaveProject/SaveAll, like Add* items.</summary>
    public ProjectReference AddReference(ProjectReference reference)
    {
        var existing = Project.References.FirstOrDefault(r =>
            r.Identity == reference.Identity);
        if (existing is not null) return existing;
        Project.References.Add(reference);
        // The type-library cache was filled at project open (often
        // before any OCX reference existed); without invalidation
        // a newly added OCX never gets a model and renders as a
        // placeholder until reopen (2026-12-13 user test).
        _activeXCache = null;
        SyncCustomControls();
        RaiseChanged();
        return reference;
    }

    /// <summary>Add a .NET assembly reference by file path. The path
    /// is stored relative to the project directory when it lives
    /// under it. Throws InvalidDataException for a native dll/ocx
    /// (metadata check) so the dialog can point at the COM tab.</summary>
    public ProjectReference AddDotNetReference(string assemblyPath)
    {
        var catalog = AssemblyCatalog.Read(assemblyPath);
        var stored = MakeRelative(assemblyPath);
        return AddReference(new ProjectReference(
            ReferenceKind.DotNetAssembly, catalog.AssemblyName, stored)
        {
            Version = catalog.Version,
        });
    }

    /// <summary>Add an OCX control library reference. Its coclasses
    /// become toolbox entries and host for real in the designer
    /// when the type library loads and bitness matches.</summary>
    public ProjectReference AddOcxReference(string ocxPath, string name)
    {
        var reference = AddReference(new ProjectReference(
            ReferenceKind.OcxControl,
            string.IsNullOrWhiteSpace(name)
                ? ProjectReference.FileStem(ocxPath) : name.Trim(),
            MakeRelative(ocxPath)));
        SyncCustomControls();
        RaiseChanged();
        return reference;
    }

    /// <summary>Add a component picked from the registered COM/OCX
    /// list (no browsing). Controls join the toolbox Custom group
    /// like browsed OCXs. Duplicate identity is ignored.</summary>
    public ProjectReference AddRegisteredCom(
        RegisteredComComponent component)
    {
        var reference = AddReference(component.ToProjectReference());
        SyncCustomControls();
        RaiseChanged();
        return reference;
    }

    /// <summary>True when this registered component is already a
    /// project reference (dialog pre-checks it).</summary>
    public bool IsRegisteredComAdded(RegisteredComComponent component)
    {
        var candidate = component.ToProjectReference();
        return Project.References.Any(r =>
            ReferenceDialogState.SameReference(r, candidate));
    }

    public bool RemoveReference(ProjectReference reference)
    {
        if (!Project.References.Remove(reference)) return false;
        _activeXCache = null;
        // Toolbox entries from a removed .NET assembly go with it.
        if (reference.Kind == ReferenceKind.DotNetAssembly)
            Project.ToolboxControls.RemoveAll(entry =>
                entry.AssemblyName.Equals(reference.Name,
                    StringComparison.OrdinalIgnoreCase));
        SyncCustomControls();
        RaiseChanged();
        return true;
    }

    /// <summary>Choose/unchoose a custom control for the toolbox
    /// Custom group (VB7Toolbox= in the .vbp).</summary>
    public void SetToolboxControl(ToolboxControlEntry entry, bool chosen)
    {
        var existing = Project.ToolboxControls.FirstOrDefault(e =>
            e.AssemblyPath.Equals(entry.AssemblyPath,
                StringComparison.OrdinalIgnoreCase) &&
            e.FullTypeName.Equals(entry.FullTypeName,
                StringComparison.OrdinalIgnoreCase));
        if (chosen && existing is null)
            Project.ToolboxControls.Add(entry);
        else if (!chosen && existing is not null)
            Project.ToolboxControls.Remove(existing);
        else
            return;
        SyncCustomControls();
        RaiseChanged();
    }

    public bool IsToolboxControlChosen(string assemblyPath,
        string fullTypeName) =>
        Project.ToolboxControls.Any(e =>
            e.FullTypeName.Equals(fullTypeName,
                StringComparison.OrdinalIgnoreCase) &&
            (e.AssemblyPath.Equals(assemblyPath,
                 StringComparison.OrdinalIgnoreCase) ||
             e.AssemblyName.Equals(
                 ProjectReference.FileStem(assemblyPath),
                 StringComparison.OrdinalIgnoreCase)));

    /// <summary>Resolved .NET reference assembly paths that exist.</summary>
    public IReadOnlyList<string> ResolvedDotNetReferences() =>
        Project.References
            .Where(r => r.Kind == ReferenceKind.DotNetAssembly)
            .Select(r => r.ResolvePath(ProjectDirectory))
            .Where(p => p is not null && File.Exists(p))
            .Cast<string>().ToList();

    /// <summary>Catalog of a referenced .NET assembly, or null when
    /// the file is missing/not a .NET assembly (the reference stays
    /// listed; the UI shows it as broken, never crashes).</summary>
    public AssemblyCatalogInfo? CatalogFor(ProjectReference reference)
    {
        if (reference.Kind != ReferenceKind.DotNetAssembly) return null;
        var path = reference.ResolvePath(ProjectDirectory);
        if (path is null || !File.Exists(path)) return null;
        try { return AssemblyCatalog.Read(path); }
        catch (InvalidDataException) { return null; }
    }

    /// <summary>Custom-control descriptors from all referenced .NET
    /// assemblies (metadata only). Every control/component type is
    /// included — not only toolbox-placeable ones — so a form that
    /// already contains an abstract/generic/no-parameterless-ctor
    /// custom control still gets its full inspector/event surface
    /// instead of placeholder rows.</summary>
    public IReadOnlyList<CustomControlInfo> CustomControlInfos()
    {
        var result = new List<CustomControlInfo>();
        foreach (var reference in Project.References.Where(r =>
                     r.Kind == ReferenceKind.DotNetAssembly))
        {
            if (CatalogFor(reference) is not { } catalog) continue;
            foreach (var type in catalog.Types.Where(t =>
                         t.IsControl || t.IsComponent))
                result.Add(catalog.ToCustomControlInfo(type.FullName)!);
        }
        return result;
    }

    private IReadOnlyList<AxTypeLibrary>? _activeXCache;
    private IReadOnlyList<string> _activeXDiagnostics =
        Array.Empty<string>();

    /// <summary>Why each OCX/COM reference produced no type-library
    /// model (helper missing/crashed, file not found, …). Empty
    /// when every reference loaded. Shown on the designer
    /// placeholder and in the Output log — a model that silently
    /// fails to load looks like a generic placeholder rectangle
    /// (2026-12-13 user test).</summary>
    public IReadOnlyList<string> ActiveXDiagnostics
    {
        get
        {
            _ = ActiveXTypeLibraries(); // ensure the cache is filled
            return _activeXDiagnostics;
        }
    }

    /// <summary>OCX type-library models for the project's OCX/COM
    /// references (real ActiveX hosting). Read on Windows via
    /// AxTypeLibReader from the referenced file (bare VB6 file names
    /// are searched in System32/SysWOW64), falling back to the
    /// registered type library by GUID. Off Windows, or when the
    /// file/registration is missing, the reference contributes no
    /// model and its controls render/compile as placeholders with
    /// the reason. Cached until references change.</summary>
    public IReadOnlyList<AxTypeLibrary> ActiveXTypeLibraries()
    {
        if (_activeXCache is not null) return _activeXCache;
        var result = new List<AxTypeLibrary>();
        // Publish the cache before filling it: a re-entrant call
        // (COM callbacks during type-library reading, refresh
        // handlers) returns the partially built list instead of
        // recursing into another full read.
        _activeXCache = result;
        var diagnostics = new List<string>();
        _activeXDiagnostics = diagnostics;
        foreach (var reference in Project.References.Where(r =>
                     r.Kind is ReferenceKind.OcxControl or
                               ReferenceKind.ComTypeLibrary))
        {
            var path = ResolveOcxPath(reference);
            string? error = null;
            if (path is not null &&
                AxTypeLibReader.TryRead(path, out var library,
                    out error) &&
                library is not null)
            {
                result.Add(library);
                continue;
            }
            if (reference.Guid is not null &&
                Guid.TryParse(reference.Guid, out var guid) &&
                AxTypeLibReader.TryReadRegistered(guid,
                    reference.Version, out var registered,
                    out var registeredError) &&
                registered is not null)
            {
                result.Add(registered);
                continue;
            }
            else if (path is null)
            {
                error = "OCX file not found" +
                    (reference.Path.Length > 0
                        ? $": {reference.Path}" : "") +
                    (reference.Guid is not null
                        ? $" (type library {reference.Guid} also " +
                          "not readable from the registry)"
                        : "");
            }
            diagnostics.Add(
                $"{reference.Name}: {error ?? "type library could " +
                    "not be read"}");
        }
        return result;
    }

    /// <summary>PE bitness of every OCX/COM reference whose file
    /// can be located (header bytes only — never loads the OCX).
    /// Drives the x86-IDE relaunch offer for 32-bit OCX projects.</summary>
    public IReadOnlyList<AxBitness> OcxReferenceBitnesses()
    {
        var result = new List<AxBitness>();
        foreach (var reference in Project.References.Where(r =>
                     r.Kind is ReferenceKind.OcxControl or
                               ReferenceKind.ComTypeLibrary))
        {
            var path = ResolveOcxPath(reference);
            result.Add(path is null
                ? AxBitness.Unknown
                : PeBitness.ReadFile(path));
        }
        return result;
    }

    private string? ResolveOcxPath(ProjectReference reference)
    {
        var resolved = reference.ResolvePath(ProjectDirectory);
        if (resolved is not null && File.Exists(resolved))
            return resolved;
        // VB6 Object= lines often carry a bare file name
        // (MSCOMCTL.OCX) that lives in the Windows system folders.
        var fileName = Path.GetFileName(
            reference.Path.Replace('\\', '/'));
        if (fileName.Length == 0) return null;
        var windows = Environment.GetFolderPath(
            Environment.SpecialFolder.Windows);
        foreach (var folder in new[] { "SysWOW64", "System32" })
        {
            var candidate = Path.Combine(windows, folder, fileName);
            if (File.Exists(candidate)) return candidate;
        }
        return null;
    }

    /// <summary>Toolbox Custom-group entries: chosen .NET controls
    /// plus OCX controls (one per coclass when the type library is
    /// readable, else one per OCX reference). A chosen control whose
    /// assembly is missing still appears (placing it yields a
    /// placeholder with a clear message, not a crash).</summary>
    public IReadOnlyList<PaletteItem> CustomPaletteItems()
    {
        var infos = CustomControlInfos();
        var items = new List<PaletteItem>();
        foreach (var entry in Project.ToolboxControls)
        {
            var info = infos.FirstOrDefault(i =>
                i.AssemblyName.Equals(entry.AssemblyName,
                    StringComparison.OrdinalIgnoreCase) &&
                i.FullTypeName.Equals(entry.FullTypeName,
                    StringComparison.OrdinalIgnoreCase));
            items.Add(info is not null
                ? PaletteItem.ForCustom(info)
                : new PaletteItem(entry.FrmTypeName, entry.ShortTypeName,
                    ControlCatalog.CustomGroup, entry.ShortTypeName,
                    2415, 1215, entry.AssemblyName, entry.FullTypeName,
                    entry.AssemblyPath));
        }
        var libraries = ActiveXTypeLibraries();
        var ocxReferences = Project.References.Where(r =>
            r.Kind == ReferenceKind.OcxControl).ToList();
        if (libraries.Count > 0 && ocxReferences.Count > 0)
        {
            foreach (var library in libraries)
            {
                var controls = library.Classes
                    .Where(c => c.IsControl).ToList();
                foreach (var coclass in controls.Count > 0
                             ? controls : library.Classes)
                    // library.Path is the .ocx file: toolbox icon
                    // source (its PE icon/bitmap resource).
                    items.Add(PaletteItem.ForOcx(coclass,
                        library.Path));
            }
        }
        else
        {
            foreach (var reference in ocxReferences)
                items.Add(PaletteItem.ForOcx(reference.Name,
                    ResolveOcxPath(reference)));
        }
        return items;
    }

    /// <summary>How a browsed reference path is stored in the .vbp
    /// (relative when in/near the project tree). Used by the Add
    /// Reference dialog's staged state so staged and applied paths
    /// agree.</summary>
    public string StoredReferencePath(string path) =>
        MakeRelative(path);

    /// <summary>Atomically replace the reference + toolbox lists
    /// (Add Reference dialog OK). The dialog stages and validates
    /// first (ReferenceDialogState.Apply); this swap is the only
    /// mutation, so Cancel truly leaves the project untouched.</summary>
    public void ReplaceReferences(
        IReadOnlyList<ProjectReference> references,
        IReadOnlyList<ToolboxControlEntry> toolboxControls)
    {
        Project.References.Clear();
        Project.References.AddRange(references);
        Project.ToolboxControls.Clear();
        Project.ToolboxControls.AddRange(toolboxControls);
        _activeXCache = null;
        SyncCustomControls();
        RaiseChanged();
    }

    /// <summary>Push current custom-control descriptors and OCX
    /// type-library models into every open form's designer
    /// session.</summary>
    public void SyncCustomControls()
    {
        var infos = CustomControlInfos();
        var libraries = ActiveXTypeLibraries();
        foreach (var document in _documents)
            if (document.Designer is { } designer)
            {
                designer.CustomControls = infos;
                designer.ActiveXTypeLibraries = libraries;
                designer.ActiveXDiagnostics = _activeXDiagnostics;
            }
    }

    private string MakeRelative(string path)
    {
        var full = Path.GetFullPath(path);
        var relative = Path.GetRelativePath(ProjectDirectory, full);
        // Keep the stored path portable when the file is in/near the
        // project tree; absolute otherwise.
        return relative.StartsWith(".." + Path.DirectorySeparatorChar +
                                   ".." + Path.DirectorySeparatorChar)
            ? full
            : relative.Replace(Path.DirectorySeparatorChar, '\\');
    }

    // ---- saving -------------------------------------------------------------

    public void SaveProject()
    {
        var text = Project.Serialize();
        SourceText.WriteFile(ProjectPath, text, _projectFormat);
        _savedProjectText = text;
        RaiseChanged();
    }

    public void SaveAll()
    {
        foreach (var document in _documents)
            if (document.IsDirty) document.Save();
        SaveProject();
    }

    // ---- output / lookup ------------------------------------------------------

    /// <summary>Default Make output: &lt;projectdir&gt;/bin.</summary>
    public string DefaultOutputDirectory =>
        Path.Combine(ProjectDirectory, "bin");

    /// <summary>Where Make's exe ends up: ExeName when set (a missing
    /// .exe extension is appended), else Name + ".exe". Note vb7c
    /// itself always writes Name.exe — see BuildService.</summary>
    public string ExpectedExePath(string outputDirectory)
    {
        var fileName = Project.ExeName ?? Project.Name + ".exe";
        if (!fileName.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
            fileName += ".exe";
        return Path.Combine(outputDirectory, fileName);
    }

    /// <summary>Find a document by item name or by file stem
    /// (case-insensitive) — compiler diagnostics name modules either
    /// way, so the error list resolves through this.</summary>
    public ProjectDocument? FindDocument(string nameOrFileStem) =>
        _documents.FirstOrDefault(d =>
            d.Item.Name.Equals(nameOrFileStem,
                StringComparison.OrdinalIgnoreCase) ||
            Path.GetFileNameWithoutExtension(d.FullPath).Equals(
                nameOrFileStem, StringComparison.OrdinalIgnoreCase));

    // ---- validation -------------------------------------------------------------

    private static readonly Regex IdentifierPattern =
        new(@"^[A-Za-z_][A-Za-z0-9_]*$", RegexOptions.Compiled);

    private static void ValidateName(string name)
    {
        if (!IdentifierPattern.IsMatch(name))
            throw new ArgumentException(
                $"'{name}' is not a valid VB6 name");
    }

    private void ValidateNewName(string name)
    {
        ValidateName(name.Trim());
        if (_documents.Any(d => d.Item.Name.Equals(name.Trim(),
                StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException(
                $"Name '{name.Trim()}' is already in use in this project");
    }

    // Bounded coalescing notification: a Changed handler that
    // mutates the project again (refresh -> apply -> refresh)
    // queues one more round instead of recursing until
    // StackOverflow (Add Reference OK path, 2026-12-13).
    private readonly ChangeGuard _changeGuard = new();

    private void RaiseChanged() => _changeGuard.Raise(Changed);
}

/// <summary>The VB6 "Standard EXE" new-project template.</summary>
public static class ProjectTemplate
{
    /// <summary>Template files that already exist in the target
    /// folder (&lt;projectName&gt;.vbp and/or Form1.frm), as full
    /// paths. Empty when creating there clobbers nothing. The shell
    /// uses this to warn and offer overwrite/cancel.</summary>
    public static IReadOnlyList<string> FindConflicts(
        string directory, string projectName)
    {
        var conflicts = new List<string>();
        foreach (var fileName in new[]
                     { projectName.Trim() + ".vbp", "Form1.frm" })
        {
            var path = Path.Combine(directory, fileName);
            if (File.Exists(path)) conflicts.Add(path);
        }
        return conflicts;
    }

    /// <summary>
    /// Write &lt;projectName&gt;.vbp + Form1.frm into directory
    /// (created when missing): Name/Type=EXE/Form=Form1.frm/
    /// Startup=Form1, and a form captioned with the project name
    /// holding a Label and a CommandButton whose Click handler shows
    /// a MsgBox. Compiles with vb7c WinForms mode as-is. Throws
    /// ArgumentException on an invalid project name and IOException
    /// when template files already exist and overwrite is false
    /// (never overwrites silently; the shell asks the user, using
    /// <see cref="FindConflicts"/> to name the files at stake).
    /// </summary>
    public static void CreateStandardExe(
        string directory, string projectName, bool overwrite = false)
    {
        projectName = projectName.Trim();
        if (!Regex.IsMatch(projectName, @"^[A-Za-z_][A-Za-z0-9_]*$"))
            throw new ArgumentException(
                $"'{projectName}' is not a valid VB6 project name");
        var conflicts = FindConflicts(directory, projectName);
        if (conflicts.Count > 0 && !overwrite)
            throw new IOException(
                "A project already exists there:\n" +
                string.Join("\n", conflicts.Select(c => "- " + c)));
        Directory.CreateDirectory(directory);
        var vbpPath = Path.Combine(directory, projectName + ".vbp");
        var frmPath = Path.Combine(directory, "Form1.frm");

        var form = DesignerSession.NewForm("Form1");
        form.SetProperty(form.Document.Root, "Caption",
            new FrmValue.String(projectName));
        var label = form.AddControl(
            ControlCatalog.FindPaletteItem("Label")!,
            left: 240, top: 240);
        form.SetBounds(label, 240, 240, 3600, 360, snap: false);
        form.SetProperty(label, "Caption",
            new FrmValue.String("Hello, VB7!"));
        var button = form.AddControl(
            ControlCatalog.FindPaletteItem("CommandButton")!,
            left: 240, top: 840);
        form.SetBounds(button, 240, 840, 1800, 480, snap: false);
        form.SetProperty(button, "Caption",
            new FrmValue.String("Click Me"));
        var handler = form.EnsureHandler(button, "Click");
        form.ReplaceCode(form.Document.Code.Replace(
            $"Private Sub {handler}()\nEnd Sub",
            $"Private Sub {handler}()\n" +
            $"    MsgBox \"Hello from {projectName}!\"\nEnd Sub"));
        form.Save(frmPath);

        SourceText.WriteFile(vbpPath,
            $"Name={projectName}\n" +
            "Type=EXE\n" +
            "Form=Form1.frm\n" +
            "Startup=Form1\n", SourceFormat.Default);
    }
}
