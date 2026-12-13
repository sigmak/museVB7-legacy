using System.Diagnostics;
using VB7.Compiler;
using VB7.Compiler.ActiveX;

// vb7c — VB7 command-line compiler (roadmap phase 3A: WinForms forms)
// usage: vb7c <input.bas|.cls|.frm|.vbp> <output-dir> [--headless]
//        [--deploy framework|single-file|self-contained|
//                  self-contained-single-file|self-contained-compressed]
//        [--keep-generated]
//
// A project with forms compiles to a framework-dependent
// WinForms exe (win-x64, or win-x86 when it hosts a 32-bit OCX;
// apphost + dll + runtimeconfig + deps.json +
// VB7.Runtime.dll + VB7.WinForms.dll) — the PascalABC.NET model:
// small exe, shared .NET 10 Desktop Runtime. --headless keeps the
// phase-2 dll output with VBControl stubs (runs anywhere, used by
// the samples harness). .bas/.cls inputs always produce a dll.
//
// --deploy (phase 5) picks another deployment form for form
// projects. Non-default forms run `dotnet publish` on a temporary
// SDK project wrapping the generated C#, so they need the .NET 10
// SDK at build time; the framework default needs no SDK.
// Sizes/trade-offs: compiler/DEPLOYMENT.md.
//
// Generated C# goes to obj/ next to the input project, not into
// the output folder: bin/ holds only runnable files (and
// single-file output really is one exe). --keep-generated, or
// VB7KeepGenerated=1 in the .vbp, keeps the .cs in the output
// folder for inspection.
var positional = new List<string>();
var headless = false;
var keepGenerated = false;
var keepGeneratedFromCli = false;
var deploy = DeploymentMode.FrameworkDependent;
var deployFromCli = false;
for (var i = 0; i < args.Length; i++)
{
    switch (args[i])
    {
        case "--headless":
            headless = true;
            break;
        case "--keep-generated":
            keepGenerated = true;
            keepGeneratedFromCli = true;
            break;
        case "--deploy" when i + 1 < args.Length:
            try { deploy = DeploymentModes.Parse(args[++i]); deployFromCli = true; }
            catch (CompileException ex)
            {
                Console.Error.WriteLine("vb7c: " + ex.Message);
                return 2;
            }
            break;
        case var arg when arg.StartsWith("--deploy="):
            try { deploy = DeploymentModes.Parse(arg["--deploy=".Length..]); deployFromCli = true; }
            catch (CompileException ex)
            {
                Console.Error.WriteLine("vb7c: " + ex.Message);
                return 2;
            }
            break;
        case var arg when arg.StartsWith("--"):
            Console.Error.WriteLine($"vb7c: unknown option {arg}");
            return 2;
        default:
            positional.Add(args[i]);
            break;
    }
}
if (positional.Count < 2)
{
    Console.Error.WriteLine(
        "usage: vb7c <input.bas|.cls|.frm|.vbp> <output-dir> " +
        "[--headless] [--deploy <mode>] [--keep-generated]");
    return 2;
}

var inputPath = Path.GetFullPath(positional[0]);
var outDir = Path.GetFullPath(positional[1]);
Directory.CreateDirectory(outDir);

try
{
    var project = await LoadInputs(inputPath);
    if (!deployFromCli) deploy = project.Deployment;
    if (!keepGeneratedFromCli) keepGenerated = project.KeepGenerated;
    var hasForms = project.Inputs.Any(i => i.KindHint == ModuleKind.Form);
    var winForms = hasForms && !headless;
    string? startupForm = null;
    if (winForms)
    {
        startupForm = project.StartupForm;
        if (startupForm is null && !project.StartupIsSubMain)
        {
            // No Startup= in the .vbp: first form wins (VB6 default
            // is the first form added to the project).
            var firstForm = project.Inputs.First(i => i.KindHint == ModuleKind.Form);
            startupForm = FrmParser.HasDesignerSection(firstForm.Source)
                ? FrmParser.Parse(firstForm.Source).Name
                : firstForm.ModuleName;
        }
    }

    // Version information (VB6 Make tab). Auto-increment computes
    // the next revision up front so the exe carries it, but the
    // .vbp is only rewritten after a successful build. Projects
    // with no version keys get the VB6 default 1.0.0, so the exe
    // file properties are never blank.
    var version = project.Version;
    if (version is not null && project.AutoIncrementVersion)
        version = version.Incremented();
    var effectiveVersion = version ?? new VersionInfo();
    // Final exe name after the IDE's ExeName rename; stamped into
    // the exe as InternalName/OriginalFilename.
    var exeFileName = project.ExeName is null
        ? project.AssemblyName + ".exe"
        : project.ExeName.EndsWith(".exe",
              StringComparison.OrdinalIgnoreCase)
            ? project.ExeName
            : project.ExeName + ".exe";
    // OCX/COM references: read the type library on Windows so OCX
    // controls compile to the generated ActiveX wrapper (real
    // hosting) and the made exe targets the OCX bitness. Without a
    // model (off Windows / file missing / unregistered) the control
    // falls back to the placeholder with a warning, never silently.
    var activeXLibraries = new List<AxTypeLibrary>();
    foreach (var comReference in project.ComReferences)
    {
        var path = ResolveOcxPath(comReference, project.ProjectDirectory);
        if (path is not null &&
            AxTypeLibReader.TryRead(path, out var library, out _) &&
            library is not null)
        {
            activeXLibraries.Add(library);
            Console.WriteLine($"reference: {comReference.Name} " +
                $"({path}) ActiveX type library {library.Name} " +
                $"v{library.Version}, {library.Bitness.Describe()}, " +
                $"{library.Classes.Count} coclass(es)");
            continue;
        }
        if (comReference.Guid is not null &&
            Guid.TryParse(comReference.Guid, out var typeLibGuid) &&
            AxTypeLibReader.TryReadRegistered(typeLibGuid,
                comReference.Version, out var registered, out _) &&
            registered is not null)
        {
            activeXLibraries.Add(registered);
            Console.WriteLine($"reference: {comReference.Name} " +
                $"registered ActiveX type library {registered.Name} " +
                $"v{registered.Version}, " +
                $"{registered.Bitness.Describe()}");
            continue;
        }
        Console.WriteLine($"reference: {comReference.Name} " +
            $"({comReference.Path}) COM/OCX type library not read " +
            (OperatingSystem.IsWindows()
                ? "(file/registration missing)"
                : "(building off Windows)") +
            "; OCX controls compile to the placeholder");
    }
    // Exe icon: project icon (VB7Icon= in the .vbp), else the
    // startup form's VB7Icon (VB6 IconForm behavior), else the
    // shipped VB7 default — never the generic apphost icon.
    // Missing/invalid icon files are clear errors.
    byte[]? projectIcon = null;
    byte[]? exeIcon = null;
    var exeIconSource = "VB7 default";
    if (winForms)
    {
        if (project.IconPath is not null)
        {
            var iconFullPath = Path.IsPathRooted(project.IconPath)
                ? project.IconPath
                : Path.GetFullPath(Path.Combine(project.ProjectDirectory,
                    project.IconPath.Replace('\\',
                        Path.DirectorySeparatorChar)));
            (projectIcon, _) = IcoFile.Load(iconFullPath,
                $"Project icon (VB7Icon = {project.IconPath})");
            exeIcon = projectIcon;
            exeIconSource = project.IconPath;
        }
        else if (startupForm is not null &&
                 StartupFormIcon(project, startupForm) is { } formIcon)
        {
            exeIcon = formIcon.Bytes;
            exeIconSource = formIcon.Source;
        }
        exeIcon ??= DefaultIcon.Bytes;
    }
    var result = VbCompiler.CompileProject(project.Inputs, project.AssemblyName,
        new CompileOptions(winForms, startupForm, Version: effectiveVersion,
            ReferenceAssemblies: project.ReferenceAssemblies,
            ProjectIcon: projectIcon,
            ProjectDirectory: project.ProjectDirectory,
            ActiveXTypeLibraries: activeXLibraries));
    foreach (var warning in result.Warnings ??
                            Array.Empty<string>())
        Console.WriteLine("warning:   " + warning);
    var runtimeId = result.ActiveXDecision?.RuntimeId ?? "win-x64";
    if (result.ActiveXDecision is { } decision &&
        decision.RuntimeId != "win-x64")
        Console.WriteLine($"activex:   {decision.Reason}");
    var csPath = BuildOutputLayout.GeneratedSourcePath(
        inputPath, outDir, project.AssemblyName, keepGenerated);
    Directory.CreateDirectory(Path.GetDirectoryName(csPath)!);
    if (!keepGenerated)
        BuildOutputLayout.RemoveStaleGeneratedSource(
            outDir, project.AssemblyName);
    if (deploy != DeploymentMode.FrameworkDependent ||
        (result.UsesAdo && winForms))
    {
        if (!winForms)
            throw new CompileException(
                $"--deploy {deploy.CliName()} needs a form project " +
                "(headless/.bas/.cls output is a plain dll).");
        await File.WriteAllTextAsync(csPath, result.GeneratedCSharp);
        Console.WriteLine($"generated: {csPath}");
        if (result.UsesAdo)
            Console.WriteLine("ado:       ADODB used; Microsoft.Data.SqlClient " +
                              "package added to the publish project");
        await PublishDeployment(deploy, inputPath, project.AssemblyName,
            result.GeneratedCSharp, outDir, project.ReferenceAssemblies,
            effectiveVersion, exeFileName, exeIcon,
            result.IconResources, runtimeId, result.UsesAdo);
        Console.WriteLine($"icon:      {exeIconSource}");
        await PersistIncrementedVersion(inputPath, project, version);
        Console.WriteLine($"startup:   {(startupForm is null ? "Sub Main" : startupForm)}");
        Console.WriteLine($"version:   {effectiveVersion.FileVersionText}" +
            (project.AutoIncrementVersion
                ? " (auto-incremented, .vbp updated)" : ""));
        return 0;
    }
    var dllPath = Path.Combine(outDir, project.AssemblyName + ".dll");
    await File.WriteAllTextAsync(csPath, result.GeneratedCSharp);
    // Roslyn emit alone creates no Win32 version resource, so stamp
    // the dll too (Explorer properties for the dll beside the exe).
    var dllBytes = PeVersionResource.Stamp(result.Dll, effectiveVersion,
        project.AssemblyName + ".dll", project.AssemblyName);
    await File.WriteAllBytesAsync(dllPath, dllBytes);
    await File.WriteAllTextAsync(
        Path.Combine(outDir, project.AssemblyName + ".runtimeconfig.json"),
        VbCompiler.RuntimeConfigJson(winForms));
    var runtimeDest = Path.Combine(outDir, "VB7.Runtime.dll");
    File.Copy(typeof(VB7.VB).Assembly.Location, runtimeDest, overwrite: true);
    // External .NET references are runtime files: copy to bin/.
    foreach (var reference in project.ReferenceAssemblies)
    {
        var destination = Path.Combine(outDir, Path.GetFileName(reference));
        File.Copy(reference, destination, overwrite: true);
        Console.WriteLine($"reference: {destination}  " +
                          $"{new FileInfo(destination).Length:N0} bytes");
    }

    Console.WriteLine($"generated: {csPath}");
    if (winForms)
    {
        var exePath = Path.Combine(outDir, project.AssemblyName + ".exe");
        var apphost = VbCompiler.CreateAppHost(
            project.AssemblyName + ".dll", effectiveVersion, exeFileName,
            exeIcon, runtimeId);
        await File.WriteAllBytesAsync(exePath, apphost);
        await File.WriteAllTextAsync(
            Path.Combine(outDir, project.AssemblyName + ".deps.json"),
            VbCompiler.DepsJson(project.AssemblyName,
                project.ReferenceAssemblies
                    .Select(Path.GetFileName).Cast<string>().ToList(),
                runtimeId));
        var winFormsDll = VbCompiler.FindWinFormsAssembly()
            ?? throw new CompileException("VB7.WinForms.dll not found");
        var winFormsDest = Path.Combine(outDir, "VB7.WinForms.dll");
        File.Copy(winFormsDll, winFormsDest, overwrite: true);

        Console.WriteLine($"compiled:  {exePath}  {apphost.Length:N0} bytes (apphost, {runtimeId})");
        Console.WriteLine($"           {dllPath}  {dllBytes.Length:N0} bytes");
        Console.WriteLine($"runtime:   {runtimeDest}  {new FileInfo(runtimeDest).Length:N0} bytes");
        Console.WriteLine($"           {winFormsDest}  {new FileInfo(winFormsDest).Length:N0} bytes");
        Console.WriteLine($"startup:   {(startupForm is null ? "Sub Main" : startupForm)}");
        Console.WriteLine($"icon:      {exeIconSource}");
        Console.WriteLine("run:       on Windows with .NET 10 Desktop Runtime" +
                          (runtimeId == "win-x86" ? " (32-bit)" : "") +
                          ": " + Path.GetFileName(exePath));
    }
    else
    {
        Console.WriteLine($"compiled:  {dllPath}  {dllBytes.Length:N0} bytes");
        Console.WriteLine($"runtime:   {runtimeDest}  {new FileInfo(runtimeDest).Length:N0} bytes");
        if (result.UsesAdo)
            Console.WriteLine("ado:       ADODB used; Microsoft.Data.SqlClient.dll " +
                              "(+ dependencies) must sit beside the program");
        Console.WriteLine($"run:       dotnet {dllPath}");
    }
    await PersistIncrementedVersion(inputPath, project, version);
    Console.WriteLine($"version:   {effectiveVersion.FileVersionText}" +
        (project.AutoIncrementVersion
            ? " (auto-incremented, .vbp updated)" : ""));
    return 0;
}
catch (CompileException ex)
{
    Console.Error.WriteLine("vb7c: " + ex.Message);
    return 1;
}

/// <summary>Locate an OCX/COM reference file: stored path first,
/// then the Windows system folders for bare VB6 file names
/// (MSCOMCTL.OCX lives in SysWOW64).</summary>
static string? ResolveOcxPath(ProjectReference reference,
    string projectDirectory)
{
    var resolved = reference.ResolvePath(projectDirectory);
    if (resolved is not null && File.Exists(resolved)) return resolved;
    var fileName = Path.GetFileName(reference.Path.Replace('\\', '/'));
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

static async Task<ProjectInputs> LoadInputs(string inputPath)
{
    var ext = Path.GetExtension(inputPath).ToLowerInvariant();
    if (ext != ".vbp")
    {
        var kind = ext switch
        {
            ".cls" => ModuleKind.Class,
            ".frm" => ModuleKind.Form,
            _ => ModuleKind.Standard,
        };
        var name = Path.GetFileNameWithoutExtension(inputPath);
        // SourceText: legacy CP949/CRLF VB6 files decode correctly
        // (plain ReadAllText would garble Korean captions/comments).
        var source = SourceText.Decode(
            await File.ReadAllBytesAsync(inputPath)).Text;
        return new ProjectInputs(
            new List<ModuleInput> { new(source, name, kind, inputPath) },
            name,
            StartupForm: null, StartupIsSubMain: false,
            DeploymentMode.FrameworkDependent, KeepGenerated: false,
            Version: null, AutoIncrementVersion: false,
            ReferenceAssemblies: new List<string>(),
            ComReferences: new List<ProjectReference>(), ExeName: null,
            IconPath: null,
            ProjectDirectory: Path.GetDirectoryName(inputPath)!);
    }

    // .vbp project file: Form=Form1.frm / Module=Mod1; Mod1.bas /
    // Class=Class1; Class1.cls / Name="Project1" / Startup="Form1"
    // (Startup="Sub Main" for Sub Main startup).
    var projectDir = Path.GetDirectoryName(inputPath)!;
    var inputs = new List<ModuleInput>();
    var assemblyName = Path.GetFileNameWithoutExtension(inputPath);
    string? startupForm = null;
    var startupIsSubMain = false;
    var deployment = DeploymentMode.FrameworkDependent;
    var keepGenerated = false;
    var version = new VersionInfo();
    var hasVersionKeys = false;
    var autoIncrementVersion = false;
    var referenceAssemblies = new List<string>();
    var comReferences = new List<ProjectReference>();
    string? exeName = null;
    string? iconPath = null;
    var vbpText = SourceText.Decode(
        await File.ReadAllBytesAsync(inputPath)).Text;
    foreach (var rawLine in vbpText.Split('\n'))
    {
        var line = rawLine.Trim();
        var eq = line.IndexOf('=');
        if (eq < 0) continue;
        var key = line[..eq].Trim();
        var value = line[(eq + 1)..].Trim().Trim('"');
        switch (key.ToLowerInvariant())
        {
            case "name":
                assemblyName = value;
                break;
            case "vb7deploy":
                // VB7 extension key (phase 5); unknown values are
                // ignored here (the IDE preserves them verbatim).
                if (DeploymentModes.TryParse(value, out var parsed))
                    deployment = parsed;
                break;
            case "vb7keepgenerated":
                // VB7 extension key: keep generated C# in the
                // output folder instead of obj/.
                keepGenerated = value is "1" or "-1" ||
                    value.Equals("true", StringComparison.OrdinalIgnoreCase);
                break;
            case "majorver" or "minorver" or "revisionver":
                if (int.TryParse(value, out var versionNumber))
                {
                    hasVersionKeys = true;
                    version = key.ToLowerInvariant() switch
                    {
                        "majorver" => version with { Major = versionNumber },
                        "minorver" => version with { Minor = versionNumber },
                        _ => version with { Revision = versionNumber },
                    };
                }
                break;
            case "versioncomments" or "versioncompanyname" or
                 "versionfiledescription" or "versionlegalcopyright" or
                 "versionlegaltrademarks" or "versionproductname" or
                 "vb7productversion":
                hasVersionKeys = true;
                version = key.ToLowerInvariant() switch
                {
                    "versioncomments" => version with { Comments = value },
                    "versioncompanyname" => version with { Company = value },
                    "versionfiledescription" =>
                        version with { FileDescription = value },
                    "versionlegalcopyright" =>
                        version with { Copyright = value },
                    "versionlegaltrademarks" =>
                        version with { Trademark = value },
                    "versionproductname" =>
                        version with { ProductName = value },
                    _ => version with { ProductVersion = value },
                };
                break;
            case "vb7autoincrementversion":
                autoIncrementVersion = value is "1" or "-1" ||
                    value.Equals("true", StringComparison.OrdinalIgnoreCase);
                hasVersionKeys = true;
                break;
            case "reference":
            case "object":
            case "vb7reference":
            case "vb7ocx":
            {
                // External references: .NET assemblies join the
                // compile; COM/OCX type libraries are read for
                // real ActiveX hosting (see above).
                if (ProjectReference.TryParseVbpLine(key, value,
                        out var reference))
                {
                    if (reference.Kind == ReferenceKind.DotNetAssembly)
                    {
                        var resolved = reference.ResolvePath(projectDir)
                            ?? throw new CompileException(
                                $"Reference has no path: {value}");
                        if (!File.Exists(resolved))
                            throw new CompileException(
                                "Referenced assembly not found: " +
                                $"{reference.Path} (resolved: {resolved}). " +
                                "Restore the file or remove the " +
                                "reference from the project.");
                        referenceAssemblies.Add(resolved);
                    }
                    else
                    {
                        comReferences.Add(reference);
                    }
                }
                break;
            }
            case "vb7icon":
                // VB7 extension key: project icon .ico path,
                // relative to the project folder.
                iconPath = value.Length == 0 ? null : value;
                break;
            case "exename32":
                // Make output name; vb7c still writes Name.exe and
                // the IDE renames, but the version resource must
                // carry the final name.
                exeName = value;
                break;
            case "startup":
                if (value.Equals("Sub Main", StringComparison.OrdinalIgnoreCase))
                    startupIsSubMain = true;
                else
                    startupForm = value;
                break;
            case "form":
            {
                var path = ResolveProjectFile(projectDir, value);
                inputs.Add(new ModuleInput(
                    SourceText.Decode(
                        await File.ReadAllBytesAsync(path)).Text,
                    Path.GetFileNameWithoutExtension(path),
                    ModuleKind.Form, path));
                break;
            }
            case "module":
            case "class":
            {
                var parts = value.Split(';');
                var moduleName = parts[0].Trim();
                var fileName = parts.Length > 1 ? parts[1].Trim() : moduleName;
                var path = ResolveProjectFile(projectDir, fileName);
                inputs.Add(new ModuleInput(
                    SourceText.Decode(
                        await File.ReadAllBytesAsync(path)).Text,
                    moduleName,
                    key.Equals("class", StringComparison.OrdinalIgnoreCase)
                        ? ModuleKind.Class
                        : ModuleKind.Standard, path));
                break;
            }
        }
    }
    if (inputs.Count == 0)
        throw new CompileException($"No Form/Module/Class entries in {inputPath}");
    return new ProjectInputs(inputs, assemblyName, startupForm,
        startupIsSubMain, deployment, keepGenerated,
        hasVersionKeys ? version : null, autoIncrementVersion,
        referenceAssemblies, comReferences, exeName, iconPath,
        projectDir);
}

static string ResolveProjectFile(string projectDir, string value)
{
    var path = Path.IsPathRooted(value) ? value : Path.Combine(projectDir, value);
    path = path.Replace('\\', Path.DirectorySeparatorChar);
    if (!File.Exists(path))
        throw new CompileException($"Project file not found: {value}");
    return path;
}

/// <summary>
/// Non-default deployment (phase 5): wrap the generated C# in a
/// temporary SDK project and `dotnet publish` it into the output
/// directory. The temporary project and publish staging live under
/// obj/ next to the input (intermediates never touch the output
/// folder) and are deleted afterwards. Needs the .NET 10 SDK on
/// PATH (or DOTNET_ROOT / ~/.dotnet). Publish output is reported
/// as total size/file count; failures surface the publish tail.
/// </summary>
/// <summary>The startup form's VB7Icon, loaded for the exe icon
/// when the project sets none (VB6 IconForm behavior). Null when
/// the startup form has no icon; missing/invalid files throw.</summary>
static (byte[] Bytes, string Source)? StartupFormIcon(
    ProjectInputs project, string startupForm)
{
    foreach (var input in project.Inputs.Where(
                 i => i.KindHint == ModuleKind.Form))
    {
        if (!FrmParser.HasDesignerSection(input.Source)) continue;
        var designer = FrmParser.Parse(input.Source);
        if (!designer.Root.Name.Equals(startupForm,
                StringComparison.OrdinalIgnoreCase))
            continue;
        var iconPath = designer.Root.GetString("VB7Icon");
        if (string.IsNullOrWhiteSpace(iconPath)) return null;
        var anchor = input.SourcePath is { } sourcePath
            ? Path.GetDirectoryName(Path.GetFullPath(sourcePath))!
            : project.ProjectDirectory;
        var fullPath = Path.IsPathRooted(iconPath)
            ? iconPath
            : Path.GetFullPath(Path.Combine(anchor,
                iconPath.Replace('\\', Path.DirectorySeparatorChar)));
        var (bytes, _) = IcoFile.Load(fullPath,
            $"Icon of startup form {startupForm} " +
            $"(VB7Icon = \"{iconPath}\")");
        return (bytes, $"{iconPath} (startup form {startupForm})");
    }
    return null;
}

static async Task PublishDeployment(DeploymentMode deploy,
    string inputPath, string assemblyName, string generatedCSharp,
    string outDir, IReadOnlyList<string> referenceAssemblies,
    VersionInfo version, string exeFileName, byte[]? exeIcon,
    IReadOnlyDictionary<string, byte[]>? iconResources,
    string runtimeId = "win-x64", bool usesAdo = false)
{
    var dotnet = FindDotnet()
        ?? throw new CompileException(
            $"--deploy {deploy.CliName()} needs the .NET 10 SDK " +
            "(dotnet not found on PATH, DOTNET_ROOT, or ~/.dotnet). " +
            "The framework deployment needs no SDK.");
    var runtimeDll = typeof(VB7.VB).Assembly.Location;
    var winFormsDll = VbCompiler.FindWinFormsAssembly()
        ?? throw new CompileException("VB7.WinForms.dll not found");

    var tempDir = BuildOutputLayout.PublishTempDirectory(
        inputPath, Guid.NewGuid().ToString("N"));
    var publishDir = Path.Combine(tempDir, "publish");
    Directory.CreateDirectory(tempDir);
    try
    {
        var projectPath = Path.Combine(tempDir, assemblyName + ".csproj");
        await File.WriteAllTextAsync(
            Path.Combine(tempDir, assemblyName + ".cs"), generatedCSharp);
        // Icon manifest resources: write the .ico files into the
        // temp project and embed them under the same logical
        // names the Roslyn compile used.
        var embedded = new List<(string, string)>();
        var iconIndex = 0;
        foreach (var (logicalName, bytes) in
                 iconResources ?? new Dictionary<string, byte[]>())
        {
            var fileName = $"vb7-icon-{iconIndex++}.ico";
            await File.WriteAllBytesAsync(
                Path.Combine(tempDir, fileName), bytes);
            embedded.Add((logicalName, fileName));
        }
        await File.WriteAllTextAsync(projectPath,
            DeploymentPublish.ProjectXml(
                assemblyName, runtimeDll, winFormsDll,
                referenceAssemblies, runtimeId, embedded, usesAdo));

        var start = new ProcessStartInfo(dotnet)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        foreach (var argument in DeploymentPublish.PublishArguments(
                     deploy, projectPath, publishDir, runtimeId, usesAdo))
            start.ArgumentList.Add(argument);
        using var process = Process.Start(start)
            ?? throw new CompileException($"Could not start {dotnet}");
        var stdout = process.StandardOutput.ReadToEndAsync();
        var stderr = process.StandardError.ReadToEndAsync();
        await process.WaitForExitAsync();
        var output = (await stdout) + (await stderr);
        if (process.ExitCode != 0)
        {
            var tail = string.Join("\n",
                output.Replace("\r\n", "\n").Split('\n')
                    .Where(l => l.Trim().Length > 0).TakeLast(15));
            throw new CompileException(
                $"dotnet publish failed for --deploy {deploy.CliName()}:\n" +
                tail);
        }

        long totalBytes = 0;
        var fileCount = 0;
        foreach (var file in Directory.GetFiles(
                     publishDir, "*", SearchOption.AllDirectories))
        {
            var relative = Path.GetRelativePath(publishDir, file);
            var destination = Path.Combine(outDir, relative);
            Directory.CreateDirectory(Path.GetDirectoryName(destination)!);
            File.Copy(file, destination, overwrite: true);
            totalBytes += new FileInfo(file).Length;
            fileCount++;
        }
        var exePath = Path.Combine(outDir, assemblyName + ".exe");
        // The SDK stamps the publish apphost from the assembly
        // attributes, but with InternalName/OriginalFilename =
        // "<name>.dll"; re-stamp so the exe the user right-clicks
        // carries the project version info under its final name.
        // The resource tree (manifest included) is preserved and
        // the single-file bundle overlay is never moved.
        PeVersionResource.StampFile(exePath, version, exeFileName,
            assemblyName, exeIcon);
        Console.WriteLine($"compiled:  {exePath}  " +
                          $"{new FileInfo(exePath).Length:N0} bytes");
        Console.WriteLine($"deploy:    {deploy.CliName()}  " +
                          $"{totalBytes:N0} bytes in {fileCount} file(s)");
        Console.WriteLine(deploy == DeploymentMode.SingleFile
            ? "run:       on Windows with .NET 10 Desktop Runtime: " +
              Path.GetFileName(exePath)
            : "run:       on Windows, no .NET install needed: " +
              Path.GetFileName(exePath));
    }
    finally
    {
        try { Directory.Delete(tempDir, recursive: true); }
        catch (IOException) { /* temp cleanup is best-effort */ }
        catch (UnauthorizedAccessException) { /* ditto */ }
    }
}

static string? FindDotnet()
{
    var exeName = OperatingSystem.IsWindows() ? "dotnet.exe" : "dotnet";
    var roots = new[]
    {
        Environment.GetEnvironmentVariable("DOTNET_ROOT"),
        Path.Combine(
            Environment.GetFolderPath(
                Environment.SpecialFolder.UserProfile), ".dotnet"),
    };
    foreach (var root in roots)
    {
        if (string.IsNullOrEmpty(root)) continue;
        var candidate = Path.Combine(root, exeName);
        if (File.Exists(candidate)) return candidate;
    }
    foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? "")
                 .Split(Path.PathSeparator))
    {
        if (dir.Length == 0) continue;
        var candidate = Path.Combine(dir, exeName);
        if (File.Exists(candidate)) return candidate;
    }
    return null;
}

/// <summary>After a successful build with auto-increment on, write
/// the incremented RevisionVer back to the .vbp (other lines kept
/// verbatim; the key is appended when absent).</summary>
static async Task PersistIncrementedVersion(string inputPath,
    ProjectInputs project, VersionInfo? version)
{
    if (version is null || !project.AutoIncrementVersion ||
        !inputPath.EndsWith(".vbp", StringComparison.OrdinalIgnoreCase))
        return;
    var (vbpText, vbpFormat) = SourceText.Decode(
        await File.ReadAllBytesAsync(inputPath));
    var lines = vbpText.Split('\n').ToList();
    var replaced = false;
    for (var i = 0; i < lines.Count; i++)
    {
        var eq = lines[i].IndexOf('=');
        if (eq > 0 && lines[i][..eq].Trim().Equals("RevisionVer",
                StringComparison.OrdinalIgnoreCase))
        {
            lines[i] = "RevisionVer=" + version.Revision;
            replaced = true;
            break;
        }
    }
    if (!replaced)
    {
        if (lines.Count > 0 && lines[^1] == "")
            lines.Insert(lines.Count - 1, "RevisionVer=" + version.Revision);
        else
            lines.Add("RevisionVer=" + version.Revision);
    }
    // Preserve the .vbp's encoding/line endings (CP949/CRLF legacy
    // projects stay as they are).
    await File.WriteAllBytesAsync(inputPath,
        SourceText.Encode(string.Join("\n", lines), vbpFormat));
}

sealed record ProjectInputs(List<ModuleInput> Inputs, string AssemblyName,
    string? StartupForm, bool StartupIsSubMain, DeploymentMode Deployment,
    bool KeepGenerated, VersionInfo? Version, bool AutoIncrementVersion,
    List<string> ReferenceAssemblies,
    List<ProjectReference> ComReferences,
    string? ExeName, string? IconPath, string ProjectDirectory);

