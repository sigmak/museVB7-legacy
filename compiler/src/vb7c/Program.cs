using System.Diagnostics;
using VB7.Compiler;

// vb7c — VB7 command-line compiler (roadmap phase 3A: WinForms forms)
// usage: vb7c <input.bas|.cls|.frm|.vbp> <output-dir> [--headless]
//        [--deploy framework|single-file|self-contained|
//                  self-contained-single-file|self-contained-compressed]
//        [--keep-generated]
//
// A project with forms compiles to a win-x64 framework-dependent
// WinForms exe (apphost + dll + runtimeconfig + deps.json +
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

    var result = VbCompiler.CompileProject(project.Inputs, project.AssemblyName,
        new CompileOptions(winForms, startupForm));
    var csPath = BuildOutputLayout.GeneratedSourcePath(
        inputPath, outDir, project.AssemblyName, keepGenerated);
    Directory.CreateDirectory(Path.GetDirectoryName(csPath)!);
    if (!keepGenerated)
        BuildOutputLayout.RemoveStaleGeneratedSource(
            outDir, project.AssemblyName);
    if (deploy != DeploymentMode.FrameworkDependent)
    {
        if (!winForms)
            throw new CompileException(
                $"--deploy {deploy.CliName()} needs a form project " +
                "(headless/.bas/.cls output is a plain dll).");
        await File.WriteAllTextAsync(csPath, result.GeneratedCSharp);
        Console.WriteLine($"generated: {csPath}");
        await PublishDeployment(deploy, inputPath, project.AssemblyName,
            result.GeneratedCSharp, outDir);
        Console.WriteLine($"startup:   {(startupForm is null ? "Sub Main" : startupForm)}");
        return 0;
    }
    var dllPath = Path.Combine(outDir, project.AssemblyName + ".dll");
    await File.WriteAllTextAsync(csPath, result.GeneratedCSharp);
    await File.WriteAllBytesAsync(dllPath, result.Dll);
    await File.WriteAllTextAsync(
        Path.Combine(outDir, project.AssemblyName + ".runtimeconfig.json"),
        VbCompiler.RuntimeConfigJson(winForms));
    var runtimeDest = Path.Combine(outDir, "VB7.Runtime.dll");
    File.Copy(typeof(VB7.VB).Assembly.Location, runtimeDest, overwrite: true);

    Console.WriteLine($"generated: {csPath}");
    if (winForms)
    {
        var exePath = Path.Combine(outDir, project.AssemblyName + ".exe");
        var apphost = VbCompiler.CreateAppHost(project.AssemblyName + ".dll");
        await File.WriteAllBytesAsync(exePath, apphost);
        await File.WriteAllTextAsync(
            Path.Combine(outDir, project.AssemblyName + ".deps.json"),
            VbCompiler.DepsJson(project.AssemblyName));
        var winFormsDll = VbCompiler.FindWinFormsAssembly()
            ?? throw new CompileException("VB7.WinForms.dll not found");
        var winFormsDest = Path.Combine(outDir, "VB7.WinForms.dll");
        File.Copy(winFormsDll, winFormsDest, overwrite: true);

        Console.WriteLine($"compiled:  {exePath}  {apphost.Length:N0} bytes (apphost, win-x64)");
        Console.WriteLine($"           {dllPath}  {result.Dll.Length:N0} bytes");
        Console.WriteLine($"runtime:   {runtimeDest}  {new FileInfo(runtimeDest).Length:N0} bytes");
        Console.WriteLine($"           {winFormsDest}  {new FileInfo(winFormsDest).Length:N0} bytes");
        Console.WriteLine($"startup:   {(startupForm is null ? "Sub Main" : startupForm)}");
        Console.WriteLine("run:       on Windows with .NET 10 Desktop Runtime: " +
                          Path.GetFileName(exePath));
    }
    else
    {
        Console.WriteLine($"compiled:  {dllPath}  {result.Dll.Length:N0} bytes");
        Console.WriteLine($"runtime:   {runtimeDest}  {new FileInfo(runtimeDest).Length:N0} bytes");
        Console.WriteLine($"run:       dotnet {dllPath}");
    }
    return 0;
}
catch (CompileException ex)
{
    Console.Error.WriteLine("vb7c: " + ex.Message);
    return 1;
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
        var source = await File.ReadAllTextAsync(inputPath);
        return new ProjectInputs(
            new List<ModuleInput> { new(source, name, kind) }, name,
            StartupForm: null, StartupIsSubMain: false,
            DeploymentMode.FrameworkDependent, KeepGenerated: false);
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
    foreach (var rawLine in await File.ReadAllLinesAsync(inputPath))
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
                    await File.ReadAllTextAsync(path),
                    Path.GetFileNameWithoutExtension(path),
                    ModuleKind.Form));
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
                    await File.ReadAllTextAsync(path),
                    moduleName,
                    key.Equals("class", StringComparison.OrdinalIgnoreCase)
                        ? ModuleKind.Class
                        : ModuleKind.Standard));
                break;
            }
        }
    }
    if (inputs.Count == 0)
        throw new CompileException($"No Form/Module/Class entries in {inputPath}");
    return new ProjectInputs(inputs, assemblyName, startupForm,
        startupIsSubMain, deployment, keepGenerated);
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
static async Task PublishDeployment(DeploymentMode deploy,
    string inputPath, string assemblyName, string generatedCSharp,
    string outDir)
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
        await File.WriteAllTextAsync(projectPath,
            DeploymentPublish.ProjectXml(
                assemblyName, runtimeDll, winFormsDll));

        var start = new ProcessStartInfo(dotnet)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        foreach (var argument in DeploymentPublish.PublishArguments(
                     deploy, projectPath, publishDir))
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

sealed record ProjectInputs(List<ModuleInput> Inputs, string AssemblyName,
    string? StartupForm, bool StartupIsSubMain, DeploymentMode Deployment,
    bool KeepGenerated);
