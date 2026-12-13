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
// relaunch publishes the x86 IDE first. The made exe already
// targets win-x86 for such projects (AxProjectBitness.Decide).
// Decision logic here is pure/headless-tested; the shell only
// shows dialogs and starts processes.
//
// Publish reliability (2026-12-13 user test: menu click -> long
// silent wait -> "publish failed, check Output"): the source-tree
// publish used the default apphost, so restore had to download
// the RID-specific Microsoft.NETCore.App.Host.win-x86 pack from
// NuGet — slow, and it fails outright when NuGet is unreachable
// even though every other package is already cached from building
// the x64 IDE. The publish now uses -p:UseAppHost=false: no host
// pack, no runtime pack (framework-dependent), only the
// architecture-neutral WindowsDesktop ref pack that ships with
// the SDK/VS plus already-cached NuGet packages. The published
// VB7.IDE.dll is launched through the 32-bit dotnet host
// (C:\Program Files (x86)\dotnet\dotnet.exe), which must exist
// anyway because the x86 IDE needs the 32-bit .NET 10 Desktop
// Runtime. Output goes to a per-user cache folder (never inside
// the running IDE's bin folder, where files can be locked) and
// is reused while it is newer than the IDE source/build.
// ---------------------------------------------------------------------

public enum OcxRelaunchAction
{
    /// <summary>No relaunch needed (no mismatched OCX).</summary>
    None,
    /// <summary>Other-bitness IDE found (sibling exe or fresh
    /// cache): launch it with the project.</summary>
    Relaunch,
    /// <summary>No usable IDE yet, but the source tree is present:
    /// publish it, then launch.</summary>
    PublishThenRelaunch,
    /// <summary>Cannot proceed automatically: show instructions
    /// (what is missing and exactly what to do).</summary>
    ShowInstructions,
}

public sealed record OcxRelaunchPlan(
    OcxRelaunchAction Action,
    AxBitness NeededBitness,
    /// <summary>Entry to launch: VB7.IDE.exe for a sibling build,
    /// VB7.IDE.dll when <see cref="LaunchViaDotnetHost"/>.</summary>
    string? IdeExePath,
    string? PublishCommand,
    string? PublishOutputDirectory,
    string Message,
    /// <summary>True when IdeExePath is a dll to run through the
    /// same-bitness dotnet host (UseAppHost=false publish).</summary>
    bool LaunchViaDotnetHost = false,
    /// <summary>Same-bitness dotnet.exe used for the launch.</summary>
    string? DotnetHostPath = null)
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

    /// <summary>Per-user cache for the on-demand published IDE:
    /// %LOCALAPPDATA%\VB7\ide-cache\&lt;rid&gt;. Outside the source
    /// tree and the running IDE folder, so publish never fights
    /// locked files and survives re-downloads of the source.</summary>
    public static string DefaultCacheDirectory() => Path.Combine(
        Environment.GetFolderPath(
            Environment.SpecialFolder.LocalApplicationData),
        "VB7", "ide-cache");

    public static OcxRelaunchPlan Plan(
        IEnumerable<AxBitness> ocxBitnesses,
        AxBitness processBitness,
        string ideExeDirectory,
        Func<string, bool>? fileExists = null,
        Func<string, string?>? getEnvironmentVariable = null,
        string? cacheDirectory = null,
        Func<string, DateTime?>? fileLastWriteTimeUtc = null,
        DateTime? newestSourceTimeUtc = null,
        string? dotnetHostPath = null,
        bool dotnetHostChecked = false)
    {
        fileExists ??= File.Exists;
        getEnvironmentVariable ??= Environment.GetEnvironmentVariable;
        fileLastWriteTimeUtc ??= path => File.Exists(path)
            ? File.GetLastWriteTimeUtc(path) : null;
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

        // Source-tree path launches VB7.IDE.dll through the
        // same-bitness dotnet host. Without that host the x86 IDE
        // cannot run at all (it needs the 32-bit .NET 10 Desktop
        // Runtime), so say so immediately instead of publishing
        // first and failing at launch.
        var host = dotnetHostChecked
            ? dotnetHostPath
            : FindDotnetHost(rid, fileExists, getEnvironmentVariable);
        var sourceProject = FindIdeSourceProject(ideExeDirectory,
            fileExists);
        var output = cacheDirectory is not null
            ? Path.Combine(cacheDirectory, rid)
            : Path.Combine(ParentDirectory(ideExeDirectory),
                "VB7.IDE-" + rid);
        var cachedDll = Path.Combine(output, "VB7.IDE.dll");

        if (host is null)
            return new OcxRelaunchPlan(
                OcxRelaunchAction.ShowInstructions, needed, null,
                sourceProject is null ? null
                    : PublishCommand(sourceProject, rid, output),
                output,
                RuntimeMissingMessage(rid, label));

        if (fileExists(cachedDll) &&
            IsCacheFresh(fileLastWriteTimeUtc(cachedDll),
                newestSourceTimeUtc,
                sourceProject is null
                    ? null
                    : fileLastWriteTimeUtc(sourceProject)))
            return new OcxRelaunchPlan(
                OcxRelaunchAction.Relaunch, needed, cachedDll,
                null, output,
                $"이 프로젝트는 {label}를 참조합니다. 실제 컨트롤을 " +
                $"디자인하려면 {rid} IDE가 필요합니다. 지금 프로젝트를 " +
                $"{rid} IDE로 다시 열까요?",
                LaunchViaDotnetHost: true, DotnetHostPath: host);

        if (sourceProject is not null)
        {
            var command = PublishCommand(sourceProject, rid, output);
            return new OcxRelaunchPlan(
                OcxRelaunchAction.PublishThenRelaunch, needed,
                cachedDll, command, output,
                $"이 프로젝트는 {label}를 참조합니다. {rid} IDE를 " +
                "먼저 빌드(publish)한 뒤 같은 프로젝트로 다시 " +
                "열까요? 처음 한 번만 시간이 걸립니다.",
                LaunchViaDotnetHost: true, DotnetHostPath: host);
        }

        return new OcxRelaunchPlan(
            OcxRelaunchAction.ShowInstructions, needed, null,
            $"dotnet publish src/VB7.IDE -c Release -r {rid} " +
            "--self-contained false -p:UseAppHost=false",
            output,
            $"이 프로젝트는 {label}를 참조합니다. 실제 컨트롤을 " +
            $"디자인하려면 {rid} IDE로 여세요. 릴리스 패키지의 " +
            $"{rid} 폴더에 있는 VB7.IDE.exe를 실행하거나, 소스에서 " +
            $"dotnet publish src/VB7.IDE -c Release -r {rid} " +
            "--self-contained false -p:UseAppHost=false 로 빌드한 뒤 " +
            $"{rid} dotnet 호스트로 VB7.IDE.dll을 실행하세요. " +
            $"만든 프로그램은 이미 {rid}로 빌드됩니다.");
    }

    /// <summary>What to tell the user when the same-bitness dotnet
    /// host (i.e. that bitness of the .NET 10 Desktop Runtime) is
    /// not installed: exact missing piece + where to get it.</summary>
    public static string RuntimeMissingMessage(
        string runtimeId, string label)
    {
        var bits = runtimeId == "win-x86" ? "32비트" : "64비트";
        var folder = runtimeId == "win-x86"
            ? @"C:\Program Files (x86)\dotnet\dotnet.exe"
            : @"C:\Program Files\dotnet\dotnet.exe";
        return $"이 프로젝트는 {label}를 참조해서 {runtimeId} IDE가 " +
            $"필요한데, {bits} .NET 10 Desktop Runtime이 설치되어 " +
            $"있지 않습니다({folder} 없음).\n\n" +
            "https://dotnet.microsoft.com/download/dotnet/10.0 에서 " +
            $"{bits} Desktop Runtime(.NET Desktop Runtime 10, " +
            $"{(runtimeId == "win-x86" ? "x86" : "x64")})을 설치한 뒤 " +
            "다시 시도하세요. 만든 프로그램도 같은 런타임이 필요합니다.";
    }

    /// <summary>Cache reuse decision: the published IDE dll is
    /// reused only when it exists and is at least as new as the
    /// IDE source/build stamps the shell supplies. Any unknown
    /// stamp means "republish" — never launch a stale IDE.</summary>
    public static bool IsCacheFresh(
        DateTime? cachedDllTimeUtc, params DateTime?[] sourceTimesUtc)
    {
        if (cachedDllTimeUtc is null) return false;
        foreach (var source in sourceTimesUtc)
            if (source is not null && source > cachedDllTimeUtc)
                return false;
        return true;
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

        var parent = ParentDirectoryOrNull(ideExeDirectory);
        var candidates = new List<string>
        {
            Path.Combine(ideExeDirectory, runtimeId, "VB7.IDE.exe"),
            Path.Combine(ideExeDirectory,
                "VB7.IDE-" + runtimeId, "VB7.IDE.exe"),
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

    /// <summary>Locate the same-bitness dotnet host used to launch
    /// the UseAppHost=false published IDE dll. The 32-bit host
    /// lives under Program Files (x86) and only exists when a
    /// 32-bit .NET runtime/SDK is installed.</summary>
    public static string? FindDotnetHost(
        string runtimeId,
        Func<string, bool>? fileExists = null,
        Func<string, string?>? getEnvironmentVariable = null)
    {
        fileExists ??= File.Exists;
        getEnvironmentVariable ??= Environment.GetEnvironmentVariable;
        var env = getEnvironmentVariable(
            runtimeId == "win-x86" ? "VB7_DOTNET_X86" : "VB7_DOTNET_X64");
        if (!string.IsNullOrEmpty(env) && fileExists(env)) return env;

        var candidates = new List<string>();
        if (runtimeId == "win-x86")
        {
            var programFilesX86 = getEnvironmentVariable(
                "ProgramFiles(x86)");
            if (!string.IsNullOrEmpty(programFilesX86))
                candidates.Add(Path.Combine(programFilesX86,
                    "dotnet", "dotnet.exe"));
            candidates.Add(
                @"C:\Program Files (x86)\dotnet\dotnet.exe");
        }
        else
        {
            var programFiles = getEnvironmentVariable("ProgramFiles");
            if (!string.IsNullOrEmpty(programFiles))
                candidates.Add(Path.Combine(programFiles,
                    "dotnet", "dotnet.exe"));
            candidates.Add(@"C:\Program Files\dotnet\dotnet.exe");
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
            dir = ParentDirectoryOrNull(dir);
        }
        return null;
    }

    /// <summary>Publish arguments (single source of truth for the
    /// process launch and the displayed command).
    /// -p:UseAppHost=false is load-bearing: with an apphost,
    /// restore must download the RID-specific host pack
    /// (Microsoft.NETCore.App.Host.win-x86) from NuGet, which is
    /// slow and fails when NuGet is unreachable; without it the
    /// framework-dependent publish needs only SDK targeting packs
    /// and already-cached packages, and the dll is launched via
    /// the same-bitness dotnet host.</summary>
    public static string[] PublishArguments(
        string ideProjectPath, string runtimeId,
        string outputDirectory) => new[]
    {
        "publish", ideProjectPath,
        "-c", "Release",
        "-r", runtimeId,
        "--self-contained", "false",
        "-p:UseAppHost=false",
        "-o", outputDirectory,
    };

    public static string PublishCommand(
        string ideProjectPath, string runtimeId,
        string outputDirectory) =>
        "dotnet " + string.Join(" ",
            PublishArguments(ideProjectPath, runtimeId, outputDirectory)
                .Select(QuoteArgument));

    private static string QuoteArgument(string argument) =>
        argument.Contains(' ') ? $"\"{argument}\"" : argument;

    /// <summary>The part of dotnet output worth showing in a
    /// failure dialog: error lines (error/NU/MSB/NETSDK) when
    /// present, otherwise the last lines. Bounded so the dialog
    /// stays readable; the full log is in the Output panel.</summary>
    public static string ErrorTail(
        string output, int maxLines = 25, int maxChars = 3500)
    {
        var lines = output
            .Replace("\r\n", "\n")
            .Split('\n')
            .Select(line => line.TrimEnd())
            .Where(line => line.Length > 0)
            .ToList();
        if (lines.Count == 0) return "(dotnet 출력 없음)";
        var errors = lines.Where(IsErrorLine).ToList();
        var picked = errors.Count > 0
            ? errors.TakeLast(maxLines).ToList()
            : lines.TakeLast(maxLines).ToList();
        var text = string.Join("\n", picked);
        if (text.Length > maxChars)
            text = "…" + text[^maxChars..];
        return text;
    }

    private static bool IsErrorLine(string line) =>
        line.Contains("error", StringComparison.OrdinalIgnoreCase) ||
        line.Contains(": NU", StringComparison.Ordinal) ||
        line.Contains(" NU1", StringComparison.Ordinal) ||
        line.Contains("MSB", StringComparison.Ordinal) ||
        line.Contains("NETSDK", StringComparison.Ordinal);

    /// <summary>Failure dialog text: what failed, the actual
    /// dotnet error tail (not just "check Output"), the command,
    /// and the likely fixes.</summary>
    public static string PublishFailureMessage(
        string runtimeId, string command, int? exitCode,
        string output)
    {
        var bits = runtimeId == "win-x86" ? "32비트" : "64비트";
        return $"{runtimeId} IDE publish에 실패했습니다" +
            (exitCode is null ? "" : $" (종료 코드 {exitCode})") +
            ".\n\n" + ErrorTail(output) + "\n\n" +
            "명령: " + command + "\n\n" +
            "확인할 것: 인터넷/NuGet 연결(첫 publish는 패키지를 " +
            $"받을 수 있음), {bits} .NET 10 Desktop Runtime 설치, " +
            "백신이 출력 폴더를 막지 않는지. 전체 로그는 Output " +
            "패널에 있습니다.";
    }

    // AppContext.BaseDirectory ends with a separator, and
    // Path.GetDirectoryName("...\\net10.0-windows\\") returns the
    // directory itself, not its parent — the old publish output
    // landed inside the running IDE folder and the sibling search
    // never found it again, so every click republished. Always
    // trim before taking the parent.
    private static string? ParentDirectoryOrNull(string directory) =>
        Path.GetDirectoryName(directory.TrimEnd(
            Path.DirectorySeparatorChar,
            Path.AltDirectorySeparatorChar));

    private static string ParentDirectory(string directory) =>
        ParentDirectoryOrNull(directory) ?? directory;
}
