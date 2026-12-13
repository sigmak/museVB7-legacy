using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using VB7.Compiler.ActiveX;

namespace VB7.Compiler;

public sealed record CompileResult(byte[] Dll, string GeneratedCSharp,
    string AssemblyName, bool IsWinForms = false, string? StartupForm = null,
    // Embedded icon manifest resources (resource name -> .ico
    // bytes): the publish path re-embeds these in its temporary
    // SDK project, since it recompiles the generated C#.
    IReadOnlyDictionary<string, byte[]>? IconResources = null,
    // Made-exe architecture from hosted OCX bitness (win-x86 for a
    // 32-bit OCX, else win-x64); vb7c uses it for the apphost
    // template, deps.json and publish RID.
    AxBitnessDecision? ActiveXDecision = null,
    // Non-fatal compile warnings (e.g. OCX control compiled to the
    // placeholder because no type-library model was supplied).
    IReadOnlyList<string>? Warnings = null,
    // Project uses ADODB: vb7c adds the Microsoft.Data.SqlClient
    // NuGet package to the generated publish project (only then,
    // so non-database programs stay light).
    bool UsesAdo = false);

/// <summary>One source file of a project compile (.bas/.cls/.frm).
/// SourcePath (when known) anchors relative form-icon paths.</summary>
public sealed record ModuleInput(string Source, string ModuleName,
    ModuleKind KindHint, string? SourcePath = null);

/// <summary>
/// Project compile options. WinForms=false: headless dll (phase 2,
/// VBControl stubs, runs anywhere). WinForms=true: real WinForms exe
/// payload (phase 3A) — StartupForm from .vbp Startup=, or null for
/// Sub Main startup. WinFormsAssemblyPath overrides the search for
/// VB7.WinForms.dll.
/// </summary>
public sealed record CompileOptions(
    bool WinForms = false,
    string? StartupForm = null,
    string? WinFormsAssemblyPath = null,
    VersionInfo? Version = null,
    // External .NET reference assemblies (full paths): added as
    // Roslyn metadata references, their types usable via
    // DotNet.Call/New, their WinForms controls placeable on forms
    // (VB7Ext.<Assembly>.<Type>). vb7c copies them to bin/.
    IReadOnlyList<string>? ReferenceAssemblies = null,
    // Custom-control descriptors; when null they are built from the
    // reference assemblies' metadata catalogs automatically.
    IReadOnlyList<CustomControlInfo>? CustomControls = null,
    // Project icon (.ico bytes, VB7Icon= in the .vbp): embedded as
    // a manifest resource; forms without their own VB7Icon use it.
    // vb7c also stamps it into the exe PE resources.
    byte[]? ProjectIcon = null,
    // Project folder: fallback anchor for relative form-icon paths
    // when a ModuleInput has no SourcePath.
    string? ProjectDirectory = null,
    // OCX type-library models for the project's ActiveX references
    // (read on Windows by AxTypeLibReader; tests inject fixtures).
    // Controls whose model is present compile to the generated
    // Ax<Name> wrapper over VbAxHost (real hosting); controls
    // without one fall back to the placeholder with a warning.
    IReadOnlyList<AxTypeLibrary>? ActiveXTypeLibraries = null);

/// <summary>
/// VB6 source -> AST -> C# -> Roslyn -> framework-dependent dll/exe.
/// The output references VB7.Runtime.dll (and VB7.WinForms.dll for
/// form programs) plus the shared .NET runtime, so it stays small
/// (the PascalABC.NET deployment model).
/// </summary>
public static class VbCompiler
{
    public static CompileResult Compile(string source, string moduleName, string assemblyName) =>
        CompileProject(
            new[] { new ModuleInput(source, moduleName, ModuleKind.Standard) },
            assemblyName);

    /// <summary>
    /// Project-unit compile: several .bas/.cls/.frm modules into one
    /// small framework-dependent dll. With WinForms options the dll is
    /// a Windows GUI executable payload; pair it with
    /// <see cref="CreateAppHost"/> + <see cref="RuntimeConfigJson(bool)"/>
    /// for a runnable win-x64 exe.
    /// </summary>
    public static CompileResult CompileProject(
        IReadOnlyList<ModuleInput> inputs, string assemblyName,
        CompileOptions? options = null)
    {
        options ??= new CompileOptions();
        var asts = inputs
            .Select(i => VbParser.ParseModule(i.Source, i.ModuleName, i.KindHint))
            .ToList();
        var referenceAssemblies = (options.ReferenceAssemblies ??
            Array.Empty<string>()).ToList();
        foreach (var reference in referenceAssemblies)
            if (!File.Exists(reference))
                throw new CompileException(
                    $"Referenced assembly not found: {reference}. " +
                    "Restore the file or remove the reference from " +
                    "the project (Project > References).");
        var customControls = options.CustomControls ??
            BuildCustomControlInfos(referenceAssemblies);
        var iconResources = ResolveIconResources(inputs, asts, options);
        var codeGen = new CodeGen(asts,
            new CodeGenOptions(options.WinForms, options.StartupForm,
                referenceAssemblies, customControls,
                HasProjectIcon: iconResources.ContainsKey(
                    IconResources.ProjectIcon),
                FormIconForms: iconResources.Keys
                    .Where(k => k.StartsWith("VB7.FormIcon.",
                        StringComparison.Ordinal))
                    .Select(k => k["VB7.FormIcon.".Length..^".ico".Length])
                    .ToList()));
        if (options.WinForms)
            codeGen.SetActiveX(options.ActiveXTypeLibraries,
                ResolveFrxBlobs(inputs, asts, options));
        var csharp = codeGen.Generate();
        if (options.Version is { } version)
        {
            // Assembly attributes must follow the using clauses.
            var lines = csharp.Split('\n');
            var insertAt = 0;
            while (insertAt < lines.Length &&
                   (lines[insertAt].StartsWith("using ") ||
                    lines[insertAt].StartsWith("//") ||
                    lines[insertAt].Trim().Length == 0))
                insertAt++;
            csharp = string.Join("\n", lines.Take(insertAt)) + "\n" +
                     version.ToAssemblyAttributes(assemblyName) +
                     string.Join("\n", lines.Skip(insertAt));
        }

        var tree = CSharpSyntaxTree.ParseText(csharp, path: assemblyName + ".cs");
        var references = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!)
            .Split(Path.PathSeparator)
            .Select(p => (MetadataReference)MetadataReference.CreateFromFile(p))
            .ToList();
        references.Add(MetadataReference.CreateFromFile(typeof(VB).Assembly.Location));
        foreach (var reference in referenceAssemblies)
            references.Add(MetadataReference.CreateFromFile(reference));
        if (options.WinForms)
        {
            foreach (var reference in WinFormsReferences(options))
                references.Add(MetadataReference.CreateFromFile(reference));
        }

        var hasMain = options.WinForms && options.StartupForm is not null ||
            asts.Any(ast => ast.Kind == ModuleKind.Standard &&
                ast.Procs.Any(p => !p.IsFunction &&
                    string.Equals(p.Name, "Main", StringComparison.OrdinalIgnoreCase)));
        var compilation = CSharpCompilation.Create(
            assemblyName,
            new[] { tree },
            references,
            new CSharpCompilationOptions(
                options.WinForms
                    ? OutputKind.WindowsApplication
                    : hasMain
                        ? OutputKind.ConsoleApplication
                        : OutputKind.DynamicallyLinkedLibrary,
                optimizationLevel: OptimizationLevel.Release,
                mainTypeName: hasMain ? "Program" : null));

        using var stream = new MemoryStream();
        var manifestResources = iconResources.Select(pair =>
            new ResourceDescription(pair.Key,
                () => new MemoryStream(pair.Value), isPublic: true));
        var result = compilation.Emit(stream,
            manifestResources: manifestResources);
        if (!result.Success)
        {
            var errors = result.Diagnostics
                .Where(d => d.Severity == DiagnosticSeverity.Error)
                .Select(d => d.ToString());
            throw new CompileException(
                "Generated C# failed to compile:\n" + string.Join("\n", errors) +
                "\n--- generated C# ---\n" + csharp);
        }
        return new CompileResult(stream.ToArray(), csharp, assemblyName,
            options.WinForms, options.StartupForm, iconResources,
            codeGen.ActiveXDecision, codeGen.ActiveXWarnings,
            codeGen.UsesAdo);
    }

    /// <summary>.frx blobs referenced by OCX controls on the forms,
    /// keyed "Form:Control:Property". The .frx file sits next to the
    /// .frm (the reference names it); blob length is to the next
    /// referenced offset or EOF (FrxFile). Missing .frx/blob simply
    /// yields no entry — codegen comments it, never crashes.</summary>
    private static Dictionary<string, byte[]> ResolveFrxBlobs(
        IReadOnlyList<ModuleInput> inputs, List<ModuleAst> asts,
        CompileOptions options)
    {
        var blobs = new Dictionary<string, byte[]>();
        for (var i = 0; i < inputs.Count; i++)
        {
            var designer = asts[i].Designer;
            if (designer is null) continue;
            var anchor = inputs[i].SourcePath is { } sourcePath
                ? Path.GetDirectoryName(Path.GetFullPath(sourcePath))
                : options.ProjectDirectory;
            if (anchor is null) continue;
            var knownOffsets = FrxFile.ReferencedOffsets(designer);
            var frxCache = new Dictionary<string, byte[]?>(
                StringComparer.OrdinalIgnoreCase);
            foreach (var control in designer.AllControls())
            {
                if (!CustomControlType.IsExternalOcxType(
                        control.TypeName) ||
                    CustomControlType.IsCustom(control.TypeName))
                    continue;
                foreach (var property in control.Properties)
                {
                    if (property.Value is not
                        FrmValue.FrxReference reference ||
                        FrxFile.ParseOffset(reference.Offset) is not
                            { } offset)
                        continue;
                    var frxPath = Path.GetFullPath(Path.Combine(anchor,
                        reference.File.Replace('\\',
                            Path.DirectorySeparatorChar)));
                    if (!frxCache.TryGetValue(frxPath, out var frxBytes))
                    {
                        frxBytes = File.Exists(frxPath)
                            ? File.ReadAllBytes(frxPath) : null;
                        frxCache[frxPath] = frxBytes;
                    }
                    if (frxBytes is not null &&
                        FrxFile.ReadBlob(frxBytes, offset,
                            knownOffsets) is { } blob)
                        blobs[asts[i].Name + ":" + control.Name + ":" +
                              property.Name] = blob;
                }
            }
        }
        return blobs;
    }

    /// <summary>Icon manifest resources for a WinForms compile:
    /// the project icon plus each form's VB7Icon .frm property
    /// (relative to the .frm file, else the project folder).
    /// Missing/invalid icon files are clear compile errors.
    /// Headless compiles embed nothing (no window icon there).</summary>
    private static Dictionary<string, byte[]> ResolveIconResources(
        IReadOnlyList<ModuleInput> inputs, List<ModuleAst> asts,
        CompileOptions options)
    {
        var resources = new Dictionary<string, byte[]>();
        if (!options.WinForms) return resources;
        if (options.ProjectIcon is { } projectIcon)
        {
            IcoFile.Parse(projectIcon, "project icon");
            resources[IconResources.ProjectIcon] = projectIcon;
        }
        for (var i = 0; i < inputs.Count; i++)
        {
            var designer = asts[i].Designer;
            if (designer is null) continue;
            var iconPath = designer.Root.GetString("VB7Icon");
            if (string.IsNullOrWhiteSpace(iconPath)) continue;
            var anchor = inputs[i].SourcePath is { } sourcePath
                ? Path.GetDirectoryName(Path.GetFullPath(sourcePath))
                : options.ProjectDirectory;
            var fullPath = Path.IsPathRooted(iconPath)
                ? iconPath
                : Path.GetFullPath(Path.Combine(
                    anchor ?? Environment.CurrentDirectory,
                    iconPath.Replace('\\', Path.DirectorySeparatorChar)));
            var (bytes, _) = IcoFile.Load(fullPath,
                $"Icon of form {designer.Root.Name} " +
                $"(VB7Icon = \"{iconPath}\")");
            resources[IconResources.FormIcon(designer.Root.Name)] = bytes;
        }
        return resources;
    }

    /// <summary>
    /// Reference assemblies for a WinForms compile: the WindowsDesktop
    /// targeting pack (System.Windows.Forms + System.Drawing.Common)
    /// and VB7.WinForms.dll. The pack is found in the .NET SDK packs
    /// folder or the NuGet cache (EnableWindowsTargeting downloads it
    /// there on Linux); VB7_WINDOWSDESKTOP_REF overrides the folder.
    /// </summary>
    private static IEnumerable<string> WinFormsReferences(CompileOptions options)
    {
        var refDir = FindWindowsDesktopRefDir()
            ?? throw new CompileException(
                "Microsoft.WindowsDesktop.App.Ref targeting pack not found. " +
                "Install the .NET 10 SDK (Windows) or build a WinForms " +
                "project once with EnableWindowsTargeting=true so NuGet " +
                "caches the pack, or set VB7_WINDOWSDESKTOP_REF to the " +
                "pack's ref/net10.0 folder.");
        // Reference the whole targeting pack, as the SDK's
        // FrameworkReference does: WinForms types forward to
        // System.Windows.Forms.Primitives / System.Private.Windows.*
        // and Roslyn needs those assemblies present (DataGridView).
        foreach (var dll in Directory.GetFiles(refDir, "*.dll").OrderBy(d => d))
            yield return dll;
        yield return FindWinFormsAssembly(options)
            ?? throw new CompileException(
                "VB7.WinForms.dll not found next to the compiler. Build " +
                "src/VB7.WinForms or set VB7_WINFORMS_DLL to its path.");
    }

    /// <summary>Custom-control descriptors for every designable
    /// control/component type in the reference assemblies, from
    /// metadata catalogs (assemblies are not loaded).</summary>
    public static IReadOnlyList<CustomControlInfo> BuildCustomControlInfos(
        IEnumerable<string> referenceAssemblies)
    {
        var result = new List<CustomControlInfo>();
        foreach (var path in referenceAssemblies)
        {
            AssemblyCatalogInfo catalog;
            try { catalog = AssemblyCatalog.Read(path); }
            catch (InvalidDataException ex)
            {
                throw new CompileException(ex.Message);
            }
            // Every control/component type, not only placeable
            // ones: code may declare variables of any of them.
            foreach (var type in catalog.Types.Where(t =>
                         t.IsControl || t.IsComponent))
                result.Add(catalog.ToCustomControlInfo(type.FullName)!);
        }
        return result;
    }

    public static string? FindWindowsDesktopRefDir()
    {
        var env = Environment.GetEnvironmentVariable("VB7_WINDOWSDESKTOP_REF");
        if (!string.IsNullOrEmpty(env) && Directory.Exists(env)) return env;

        var candidates = new List<string>();
        void AddPackRoot(string? root, string packName)
        {
            if (string.IsNullOrEmpty(root)) return;
            var packDir = Path.Combine(root, packName);
            if (!Directory.Exists(packDir)) return;
            foreach (var version in Directory.GetDirectories(packDir)
                         .OrderByDescending(d => d))
            {
                var refDir = Path.Combine(version, "ref", "net10.0");
                if (File.Exists(Path.Combine(refDir, "System.Windows.Forms.dll")))
                    candidates.Add(refDir);
            }
        }

        // SDK packs: <dotnet>/packs/Microsoft.WindowsDesktop.App.Ref/<ver>/ref/net10.0
        var runtimeDir = Path.GetDirectoryName(typeof(object).Assembly.Location);
        var dotnetRoot = runtimeDir is null
            ? null
            : Directory.GetParent(runtimeDir)?.Parent?.Parent?.FullName;
        AddPackRoot(dotnetRoot is null ? null : Path.Combine(dotnetRoot, "packs"),
            "Microsoft.WindowsDesktop.App.Ref");
        AddPackRoot(Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
            ".dotnet", "packs"), "Microsoft.WindowsDesktop.App.Ref");
        // NuGet cache: ~/.nuget/packages/microsoft.windowsdesktop.app.ref/<ver>/ref/net10.0
        AddPackRoot(Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
            ".nuget", "packages"), "microsoft.windowsdesktop.app.ref");
        return candidates.FirstOrDefault();
    }

    /// <summary>Locate VB7.WinForms.dll: explicit option, environment,
    /// next to VB7.Runtime.dll / the compiler, or the repo layout
    /// (src/VB7.WinForms/bin/&lt;config&gt;/net10.0-windows) above the
    /// compiler folder. Public so vb7c can copy it to the output.</summary>
    public static string? FindWinFormsAssembly(CompileOptions? options = null)
    {
        if (options?.WinFormsAssemblyPath is { } explicitPath &&
            File.Exists(explicitPath))
            return explicitPath;
        var env = Environment.GetEnvironmentVariable("VB7_WINFORMS_DLL");
        if (!string.IsNullOrEmpty(env) && File.Exists(env)) return env;

        var seeds = new[]
        {
            Path.GetDirectoryName(typeof(VB).Assembly.Location),
            AppContext.BaseDirectory,
            Environment.CurrentDirectory,
        };
        foreach (var seed in seeds)
        {
            if (seed is null) continue;
            var beside = Path.Combine(seed, "VB7.WinForms.dll");
            if (File.Exists(beside)) return beside;
            // Walk up looking for the repo layout.
            var dir = new DirectoryInfo(seed);
            for (var depth = 0; dir is not null && depth < 8; depth++, dir = dir.Parent)
            {
                foreach (var config in new[] { "Release", "Debug" })
                {
                    var candidate = Path.Combine(dir.FullName, "src", "VB7.WinForms",
                        "bin", config, "net10.0-windows", "VB7.WinForms.dll");
                    if (File.Exists(candidate)) return candidate;
                    candidate = Path.Combine(dir.FullName, "VB7.WinForms",
                        "bin", config, "net10.0-windows", "VB7.WinForms.dll");
                    if (File.Exists(candidate)) return candidate;
                }
            }
        }
        return null;
    }

    /// <summary>
    /// Produce a Windows apphost exe for a compiled dll: copy the
    /// .NET apphost template from the Microsoft.NETCore.App.Host
    /// pack for <paramref name="runtimeId"/> (win-x64 default;
    /// win-x86 when the project hosts a 32-bit OCX) and embed the
    /// dll name, exactly as `dotnet publish` does
    /// (the template carries a 64-char placeholder hash). This keeps
    /// Make a single Roslyn compile — no SDK publish step, no
    /// self-contained bundle. VB7_APPHOST (win-x64) /
    /// VB7_APPHOST_X86 (win-x86) override the template path.
    /// When <paramref name="version"/> is given, a Win32 VERSIONINFO
    /// resource is stamped into the exe (the bare template has no
    /// resource directory, so Explorer showed no file properties);
    /// <paramref name="exeFileName"/> is the final exe name after a
    /// possible ExeName rename, used for InternalName/
    /// OriginalFilename. When <paramref name="icon"/> (.ico bytes)
    /// is given it is stamped as the exe icon in the same pass.
    /// </summary>
    public static byte[] CreateAppHost(string dllFileName,
        VersionInfo? version = null, string? exeFileName = null,
        byte[]? icon = null, string runtimeId = "win-x64",
        bool guiSubsystem = true)
    {
        var template = FindAppHostTemplate(runtimeId)
            ?? throw new CompileException(
                $"{runtimeId} apphost template not found " +
                $"(Microsoft.NETCore.App.Host.{runtimeId} pack). " +
                "Install the .NET 10 SDK or publish a " +
                $"{runtimeId} project once so NuGet caches the pack" +
                (runtimeId == "win-x86"
                    ? " (a 32-bit OCX project needs the win-x86 host " +
                      "pack; `dotnet publish -r win-x86` fetches it)"
                    : "") +
                ", or set " +
                (runtimeId == "win-x86"
                    ? "VB7_APPHOST_X86" : "VB7_APPHOST") +
                " to apphost.exe.");
        var bytes = File.ReadAllBytes(template);
        // Placeholder embedded by the host pack (dotnet/runtime
        // HostWriter): replaced with the dll name, NUL-padded.
        // Verified against SDK publish output on this machine.
        const string placeholder =
            "c3ab8ff13720e8ad9047dd39466b3c8974e592c2fa383d4a3960714caef0c4f2";
        var placeholderBytes = System.Text.Encoding.UTF8.GetBytes(placeholder);
        var index = IndexOf(bytes, placeholderBytes);
        if (index < 0)
            throw new CompileException(
                $"apphost template {template} has no embedded-name placeholder");
        var nameBytes = System.Text.Encoding.UTF8.GetBytes(dllFileName);
        if (nameBytes.Length > placeholderBytes.Length)
            throw new CompileException($"dll name '{dllFileName}' is too long for apphost");
        Array.Clear(bytes, index, placeholderBytes.Length);
        nameBytes.CopyTo(bytes, index);
        // Subsystem: 2 = Windows GUI (no console window), as SDK
        // publish does for WinExe; 3 = console (the type-library
        // helper, whose stdout is the protocol channel).
        var peOffset = BitConverter.ToInt32(bytes, 0x3C);
        var subsystemOffset = peOffset + 4 + 20 + 68;
        if (subsystemOffset + 2 <= bytes.Length)
            BitConverter.GetBytes((ushort)(guiSubsystem ? 2 : 3))
                .CopyTo(bytes, subsystemOffset);
        if (version is not null || icon is not null)
        {
            var assemblyName = Path.GetFileNameWithoutExtension(dllFileName);
            bytes = PeVersionResource.Stamp(bytes,
                version ?? new VersionInfo(),
                exeFileName ?? assemblyName + ".exe", assemblyName, icon);
        }
        return bytes;
    }

    private static int IndexOf(byte[] haystack, byte[] needle)
    {
        for (var i = 0; i + needle.Length <= haystack.Length; i++)
        {
            var match = true;
            for (var j = 0; j < needle.Length; j++)
                if (haystack[i + j] != needle[j]) { match = false; break; }
            if (match) return i;
        }
        return -1;
    }

    private static string? FindAppHostTemplate(string runtimeId)
    {
        var env = Environment.GetEnvironmentVariable(
            runtimeId == "win-x86" ? "VB7_APPHOST_X86" : "VB7_APPHOST");
        if (!string.IsNullOrEmpty(env) && File.Exists(env)) return env;

        var roots = new List<string>();
        var runtimeDir = Path.GetDirectoryName(typeof(object).Assembly.Location);
        var dotnetRoot = runtimeDir is null
            ? null
            : Directory.GetParent(runtimeDir)?.Parent?.Parent?.FullName;
        if (dotnetRoot is not null)
            roots.Add(Path.Combine(dotnetRoot, "packs",
                "Microsoft.NETCore.App.Host." + runtimeId));
        var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        roots.Add(Path.Combine(home, ".dotnet", "packs",
            "Microsoft.NETCore.App.Host." + runtimeId));
        roots.Add(Path.Combine(home, ".nuget", "packages",
            "microsoft.netcore.app.host." + runtimeId));

        foreach (var root in roots)
        {
            if (!Directory.Exists(root)) continue;
            foreach (var version in Directory.GetDirectories(root)
                         .OrderByDescending(d => d))
            {
                var candidate = Path.Combine(version, "runtimes",
                    runtimeId, "native", "apphost.exe");
                if (File.Exists(candidate)) return candidate;
            }
        }
        return null;
    }

    public static string RuntimeConfigJson() => RuntimeConfigJson(winForms: false);

    public static string RuntimeConfigJson(bool winForms) => winForms
        ? """
          {
            "runtimeOptions": {
              "tfm": "net10.0",
              "frameworks": [
                { "name": "Microsoft.NETCore.App", "version": "10.0.0" },
                { "name": "Microsoft.WindowsDesktop.App", "version": "10.0.0" }
              ]
            }
          }
          """
        : """
          {
            "runtimeOptions": {
              "tfm": "net10.0",
              "framework": { "name": "Microsoft.NETCore.App", "version": "10.0.0" }
            }
          }
          """;

    /// <summary>Minimal deps.json for a WinForms exe (app + VB7
    /// libraries are app-local; frameworks come from runtimeconfig).</summary>
    public static string DepsJson(string assemblyName) =>
        DepsJson(assemblyName, Array.Empty<string>());

    /// <summary>deps.json including external reference assemblies
    /// (app-local dlls copied to bin/ by vb7c). runtimeId is win-x86
    /// for a project hosting a 32-bit OCX.</summary>
    public static string DepsJson(string assemblyName,
        IReadOnlyList<string> referenceAssemblyFiles,
        string runtimeId = "win-x64")
    {
        string Name(string file) => Path.GetFileNameWithoutExtension(file);
        var extraDeps = string.Concat(referenceAssemblyFiles.Select(f =>
            ", \"" + Name(f) + "\": \"1.0.0\""));
        var extraTargets = string.Concat(referenceAssemblyFiles.Select(f =>
            ",\n              \"" + Name(f) + "/1.0.0\": { \"runtime\": { \"" +
            Path.GetFileName(f) + "\": {} } }"));
        var extraLibraries = string.Concat(referenceAssemblyFiles.Select(f =>
            ",\n            \"" + Name(f) +
            "/1.0.0\": { \"type\": \"project\", \"serviceable\": false, \"sha512\": \"\" }"));
        return $$"""
        {
          "runtimeTarget": { "name": ".NETCoreApp,Version=v10.0/{{runtimeId}}", "signature": "" },
          "compilationOptions": {},
          "targets": {
            ".NETCoreApp,Version=v10.0/{{runtimeId}}": {
              "{{assemblyName}}/1.0.0": {
                "runtime": { "{{assemblyName}}.dll": {} },
                "dependencies": { "VB7.Runtime": "1.0.0", "VB7.WinForms": "1.0.0"{{extraDeps}} }
              },
              "VB7.Runtime/1.0.0": { "runtime": { "VB7.Runtime.dll": {} } },
              "VB7.WinForms/1.0.0": {
                "dependencies": { "VB7.Runtime": "1.0.0" },
                "runtime": { "VB7.WinForms.dll": {} }
              }{{extraTargets}}
            }
          },
          "libraries": {
            "{{assemblyName}}/1.0.0": { "type": "project", "serviceable": false, "sha512": "" },
            "VB7.Runtime/1.0.0": { "type": "project", "serviceable": false, "sha512": "" },
            "VB7.WinForms/1.0.0": { "type": "project", "serviceable": false, "sha512": "" }{{extraLibraries}}
          }
        }
        """;
    }
}
