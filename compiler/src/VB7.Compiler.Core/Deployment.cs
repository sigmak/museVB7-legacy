namespace VB7.Compiler;

// ---------------------------------------------------------------------
// Deployment forms for a compiled form program (roadmap phase 5).
//
// FrameworkDependent is the default and the PascalABC.NET model:
// vb7c emits apphost + dll + VB7.Runtime/VB7.WinForms (~260KB for a
// sample) and the target machine provides the .NET 10 Desktop
// Runtime. The other forms need the .NET SDK at build time: vb7c
// writes the generated C# into a temporary SDK project and runs
// `dotnet publish` (see DeploymentPublish). Measured sizes and
// trade-offs: compiler/DEPLOYMENT.md.
//
// Trimmed and NativeAOT forms are deliberately absent: the SDK
// rejects both for WinForms (error NETSDK1175, measured 2026-12-12
// for a sample app and for the IDE itself).
// ---------------------------------------------------------------------

public enum DeploymentMode
{
    /// <summary>apphost + dlls; target needs .NET 10 Desktop Runtime.
    /// Smallest, fastest Make, no SDK needed at build time.</summary>
    FrameworkDependent,

    /// <summary>One exe bundling the app dlls; target still needs
    /// .NET 10 Desktop Runtime.</summary>
    SingleFile,

    /// <summary>App + .NET runtime in a folder (~220 files); target
    /// needs nothing installed.</summary>
    SelfContained,

    /// <summary>App + .NET runtime in one exe; target needs nothing
    /// installed. Largest file, slowest first start (extraction).</summary>
    SelfContainedSingleFile,

    /// <summary>Self-contained single file with bundle compression:
    /// roughly half the size, slower first start.</summary>
    SelfContainedCompressed,
}

public static class DeploymentModes
{
    public static IReadOnlyList<DeploymentMode> All { get; } =
        Enum.GetValues<DeploymentMode>();

    /// <summary>Stable name used by vb7c --deploy and the .vbp
    /// VB7Deploy= key.</summary>
    public static string CliName(this DeploymentMode mode) => mode switch
    {
        DeploymentMode.FrameworkDependent => "framework",
        DeploymentMode.SingleFile => "single-file",
        DeploymentMode.SelfContained => "self-contained",
        DeploymentMode.SelfContainedSingleFile =>
            "self-contained-single-file",
        DeploymentMode.SelfContainedCompressed =>
            "self-contained-compressed",
        _ => throw new ArgumentOutOfRangeException(nameof(mode)),
    };

    /// <summary>Short label for the IDE project-properties combo.</summary>
    public static string Label(this DeploymentMode mode) => mode switch
    {
        DeploymentMode.FrameworkDependent =>
            "Framework-dependent (small, needs .NET 10 Desktop Runtime)",
        DeploymentMode.SingleFile =>
            "Single file (needs .NET 10 Desktop Runtime)",
        DeploymentMode.SelfContained =>
            "Self-contained folder (no runtime needed)",
        DeploymentMode.SelfContainedSingleFile =>
            "Self-contained single file (no runtime needed)",
        DeploymentMode.SelfContainedCompressed =>
            "Self-contained single file, compressed (no runtime needed)",
        _ => throw new ArgumentOutOfRangeException(nameof(mode)),
    };

    public static bool TryParse(string? name, out DeploymentMode mode)
    {
        mode = DeploymentMode.FrameworkDependent;
        if (string.IsNullOrWhiteSpace(name)) return false;
        foreach (var candidate in All)
        {
            if (candidate.CliName().Equals(name.Trim(),
                    StringComparison.OrdinalIgnoreCase))
            {
                mode = candidate;
                return true;
            }
        }
        return false;
    }

    public static DeploymentMode Parse(string name) =>
        TryParse(name, out var mode)
            ? mode
            : throw new CompileException(
                $"Unknown deployment mode '{name}'. Expected one of: " +
                string.Join(", ", All.Select(m => m.CliName())));
}

/// <summary>
/// SDK-publish plumbing for the non-default deployment forms: the
/// temporary project vb7c generates from the compiled C#, and the
/// `dotnet publish` argument list per mode. Kept pure (no process
/// execution) so the IDE core tests can verify it headlessly.
/// </summary>
public static class DeploymentPublish
{
    /// <summary>
    /// Temporary SDK project wrapping the generated C#. The VB7
    /// libraries are plain dll references (copied/bundled by
    /// publish). WarningLevel 0: generated-code warnings (unused
    /// VB6 variables etc.) must not reach the IDE error list.
    /// </summary>
    public static string ProjectXml(string assemblyName,
        string runtimeDllPath, string winFormsDllPath,
        IReadOnlyList<string>? referenceAssemblyPaths = null,
        // win-x86 when the project hosts a 32-bit OCX: the publish
        // must produce a 32-bit exe or the OCX cannot load.
        string runtimeId = "win-x64",
        // Icon manifest resources (logical name -> file in the
        // temp project folder): the publish recompile must embed
        // the same VB7.ProjectIcon/FormIcon resources the Roslyn
        // compile did, or form icons vanish in publish modes.
        IReadOnlyList<(string LogicalName, string FileName)>?
            embeddedResources = null,
        // ADODB project: add Microsoft.Data.SqlClient so publish
        // copies it (and its dependencies) into bin/. Only then —
        // non-database programs never carry it (~7.8MB measured).
        bool usesAdo = false)
    {
        var extraReferences = string.Concat(
            (referenceAssemblyPaths ?? Array.Empty<string>()).Select(path =>
                "\n            <Reference Include=\"" +
                Escape(Path.GetFileNameWithoutExtension(path)) + "\">\n" +
                "              <HintPath>" + Escape(path) + "</HintPath>\n" +
                "            </Reference>"));
        var adoPackage = usesAdo
            ? "\n            <PackageReference Include=\"Microsoft.Data.SqlClient\" Version=\"6.1.0\" />"
            : "";
        var extraResources = string.Concat(
            (embeddedResources ??
             Array.Empty<(string, string)>()).Select(resource =>
                "\n            <EmbeddedResource Include=\"" +
                Escape(resource.FileName) + "\" LogicalName=\"" +
                Escape(resource.LogicalName) + "\" />"));
        return $"""
        <Project Sdk="Microsoft.NET.Sdk">
          <PropertyGroup>
            <OutputType>WinExe</OutputType>
            <TargetFramework>net10.0-windows</TargetFramework>
            <UseWindowsForms>true</UseWindowsForms>
            <EnableWindowsTargeting>true</EnableWindowsTargeting>
            <ImplicitUsings>disable</ImplicitUsings>
            <Nullable>enable</Nullable>
            <AssemblyName>{Escape(assemblyName)}</AssemblyName>
            <PlatformTarget>{(runtimeId == "win-x86" ? "x86" : "x64")}</PlatformTarget>
            <ApplicationHighDpiMode>PerMonitorV2</ApplicationHighDpiMode>
            <SatelliteResourceLanguages>en</SatelliteResourceLanguages>
            <DebugType>none</DebugType>
            <!-- Version info is already in the generated C# as
                 assembly attributes (VB6 Make tab); SDK-generated
                 attributes would duplicate them. -->
            <GenerateAssemblyInfo>false</GenerateAssemblyInfo>
            <WarningLevel>0</WarningLevel>
          </PropertyGroup>
          <ItemGroup>
            <Reference Include="VB7.Runtime">
              <HintPath>{Escape(runtimeDllPath)}</HintPath>
            </Reference>
            <Reference Include="VB7.WinForms">
              <HintPath>{Escape(winFormsDllPath)}</HintPath>
            </Reference>{extraReferences}{extraResources}{adoPackage}
          </ItemGroup>
        </Project>
        """;
    }

    private static string Escape(string value) => value
        .Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");

    /// <summary>Arguments for `dotnet publish` for one mode.
    /// FrameworkDependent never reaches publish (vb7c emits it
    /// directly), so it is rejected here.</summary>
    public static IReadOnlyList<string> PublishArguments(
        DeploymentMode mode, string projectPath, string outputDirectory,
        string runtimeId = "win-x64", bool usesAdo = false)
    {
        var args = new List<string>
        {
            "publish", projectPath,
            "-c", "Release",
            "-r", runtimeId,
            "-o", outputDirectory,
            "--nologo",
        };
        switch (mode)
        {
            case DeploymentMode.SingleFile:
                args.Add("--self-contained");
                args.Add("false");
                args.Add("-p:PublishSingleFile=true");
                break;
            case DeploymentMode.SelfContained:
                args.Add("--self-contained");
                args.Add("true");
                break;
            case DeploymentMode.SelfContainedSingleFile:
                args.Add("--self-contained");
                args.Add("true");
                args.Add("-p:PublishSingleFile=true");
                break;
            case DeploymentMode.SelfContainedCompressed:
                args.Add("--self-contained");
                args.Add("true");
                args.Add("-p:PublishSingleFile=true");
                args.Add("-p:EnableCompressionInSingleFile=true");
                break;
            case DeploymentMode.FrameworkDependent when usesAdo:
                // ADODB framework build: publish (framework-dependent)
                // so the SqlClient package lands in bin/.
                args.Add("--self-contained");
                args.Add("false");
                break;
            default:
                throw new CompileException(
                    "Framework-dependent deployment does not use " +
                    "dotnet publish; vb7c emits it directly.");
        }
        return args;
    }
}
