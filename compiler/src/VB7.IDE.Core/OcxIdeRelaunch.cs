using VB7.Compiler.ActiveX;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// 32-bit OCX first-class path (2026-12-13): most legacy OCX are
// 32-bit and the user wants to actually use them. The designer can
// only host the real control when the IDE process bitness matches
// the OCX, so when a project references a 32-bit OCX while the IDE
// runs as x64, the IDE offers one-click relaunch as win-x86 with
// the same project open. Release packages ship both IDE builds
// side by side (win-x64\ and win-x86\); from a source tree the
// relaunch can publish the x86 IDE first. The made exe already
// targets win-x86 for such projects (AxProjectBitness.Decide).
// Decision logic here is pure/headless-tested; the shell only
// shows the dialog and starts the process.
// ---------------------------------------------------------------------

public enum OcxRelaunchAction
{
    /// <summary>No relaunch needed (no mismatched OCX).</summary>
    None,
    /// <summary>x86 IDE exe found: launch it with the project.</summary>
    Relaunch,
    /// <summary>No x86 IDE yet, but the source tree is present:
    /// publish it, then launch.</summary>
    PublishThenRelaunch,
    /// <summary>Neither available: show instructions.</summary>
    ShowInstructions,
}

public sealed record OcxRelaunchPlan(
    OcxRelaunchAction Action,
    AxBitness NeededBitness,
    string? IdeExePath,
    string? PublishCommand,
    string? PublishOutputDirectory,
    string Message)
{
    public static readonly OcxRelaunchPlan None = new(
        OcxRelaunchAction.None, AxBitness.Unknown, null, null, null, "");
}

public static class OcxIdeRelaunch
{
    /// <summary>The IDE bitness this project wants for real OCX
    /// design-time hosting, or Unknown when no OCX reference has a
    /// known bitness. Mixed 32+64 is a compile error elsewhere;
    /// here the majority-legacy 32-bit wins the offer.</summary>
    public static AxBitness NeededIdeBitness(
        IEnumerable<AxBitness> ocxBitnesses)
    {
        var list = ocxBitnesses.ToList();
        if (list.Contains(AxBitness.X86)) return AxBitness.X86;
        if (list.Contains(AxBitness.X64)) return AxBitness.X64;
        return AxBitness.Unknown;
    }

    public static OcxRelaunchPlan Plan(
        IEnumerable<AxBitness> ocxBitnesses,
        AxBitness processBitness,
        string ideExeDirectory,
        Func<string, bool>? fileExists = null,
        Func<string, string?>? getEnvironmentVariable = null)
    {
        fileExists ??= File.Exists;
        getEnvironmentVariable ??= Environment.GetEnvironmentVariable;
        var needed = NeededIdeBitness(ocxBitnesses);
        if (needed == AxBitness.Unknown || needed == processBitness)
            return OcxRelaunchPlan.None;

        var rid = needed == AxBitness.X86 ? "win-x86" : "win-x64";
        var label = needed == AxBitness.X86
            ? "32-bit OCX" : "64-bit OCX";
        var exe = FindSiblingIde(ideExeDirectory, rid, fileExists,
            getEnvironmentVariable);
        if (exe is not null)
            return new OcxRelaunchPlan(
                OcxRelaunchAction.Relaunch, needed, exe, null, null,
                $"이 프로젝트는 {label}를 참조합니다. 실제 컨트롤을 " +
                $"디자인하려면 {rid} IDE가 필요합니다. 지금 프로젝트를 " +
                $"{rid} IDE로 다시 열까요?");

        var sourceProject = FindIdeSourceProject(ideExeDirectory,
            fileExists);
        if (sourceProject is not null)
        {
            var output = Path.Combine(
                Path.GetDirectoryName(ideExeDirectory) ??
                    ideExeDirectory,
                "VB7.IDE-" + rid);
            var command = PublishCommand(sourceProject, rid, output);
            return new OcxRelaunchPlan(
                OcxRelaunchAction.PublishThenRelaunch, needed,
                Path.Combine(output, "VB7.IDE.exe"), command, output,
                $"이 프로젝트는 {label}를 참조합니다. {rid} IDE를 " +
                "먼저 빌드(publish)한 뒤 같은 프로젝트로 다시 " +
                "열까요? 처음 한 번만 시간이 걸립니다.");
        }

        return new OcxRelaunchPlan(
            OcxRelaunchAction.ShowInstructions, needed, null,
            $"dotnet publish src/VB7.IDE -c Release -r {rid} " +
            "--self-contained false", null,
            $"이 프로젝트는 {label}를 참조합니다. 실제 컨트롤을 " +
            $"디자인하려면 {rid} IDE로 여세요. 릴리스 패키지의 " +
            $"{rid} 폴더에 있는 VB7.IDE.exe를 실행하거나, 소스에서 " +
            $"dotnet publish src/VB7.IDE -c Release -r {rid} " +
            "--self-contained false 로 빌드하세요. 만든 프로그램은 " +
            $"이미 {rid}로 빌드됩니다.");
    }

    /// <summary>Locate the other-bitness IDE exe in the layouts VB7
    /// ships: sibling win-x86/win-x64 folders (release package),
    /// VB7.IDE-win-x86 folder, or VB7_IDE_X86/VB7_IDE_X64 override.</summary>
    public static string? FindSiblingIde(
        string ideExeDirectory, string runtimeId,
        Func<string, bool>? fileExists = null,
        Func<string, string?>? getEnvironmentVariable = null)
    {
        fileExists ??= File.Exists;
        getEnvironmentVariable ??= Environment.GetEnvironmentVariable;
        var env = getEnvironmentVariable(
            runtimeId == "win-x86" ? "VB7_IDE_X86" : "VB7_IDE_X64");
        if (!string.IsNullOrEmpty(env) && fileExists(env)) return env;

        var parent = Path.GetDirectoryName(
            ideExeDirectory.TrimEnd(
                Path.DirectorySeparatorChar,
                Path.AltDirectorySeparatorChar));
        var candidates = new List<string>
        {
            Path.Combine(ideExeDirectory, runtimeId, "VB7.IDE.exe"),
        };
        if (parent is not null)
        {
            candidates.Add(Path.Combine(parent, runtimeId,
                "VB7.IDE.exe"));
            candidates.Add(Path.Combine(parent,
                "VB7.IDE-" + runtimeId, "VB7.IDE.exe"));
            candidates.Add(Path.Combine(parent,
                "VB7-" + runtimeId, "VB7.IDE.exe"));
        }
        return candidates.FirstOrDefault(fileExists);
    }

    /// <summary>Walk up from the IDE folder looking for the source
    /// tree (src/VB7.IDE/VB7.IDE.csproj), for publish-on-demand.</summary>
    public static string? FindIdeSourceProject(
        string startDirectory, Func<string, bool>? fileExists = null)
    {
        fileExists ??= File.Exists;
        var dir = startDirectory;
        for (var depth = 0; depth < 8 && dir is not null; depth++)
        {
            var candidate = Path.Combine(dir, "src", "VB7.IDE",
                "VB7.IDE.csproj");
            if (fileExists(candidate)) return candidate;
            candidate = Path.Combine(dir, "VB7.IDE.csproj");
            if (fileExists(candidate) &&
                dir.EndsWith("VB7.IDE", StringComparison.Ordinal))
                return candidate;
            dir = Path.GetDirectoryName(dir);
        }
        return null;
    }

    public static string PublishCommand(
        string ideProjectPath, string runtimeId,
        string outputDirectory) =>
        $"dotnet publish \"{ideProjectPath}\" -c Release " +
        $"-r {runtimeId} --self-contained false " +
        $"-o \"{outputDirectory}\"";
}
