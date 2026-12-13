using System.Diagnostics;
using System.Runtime.InteropServices;

namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// Safe type-library reading (Farpoint Spread crash, 2026-12-13).
//
// Selecting Farpoint Spread 8.0 (OLEDB), a 32-bit OCX, in the
// 64-bit IDE threw System.ExecutionEngineException — unrecoverable,
// the IDE died. The type library was being read in-process via
// LoadTypeLibEx/ITypeLib COM interop: a mismatched-bitness or just
// badly-behaved OCX can corrupt the host runtime, and no try/catch
// survives that.
//
// Rule from now on, by construction:
//   * PE bitness is checked from the file header BEFORE any COM
//     call (header bytes only, no loading).
//   * The type library is ALWAYS read in the VB7.TypeLibHelper
//     child process, launched at the OCX's own bitness (win-x86
//     helper for a 32-bit OCX, win-x64 for 64-bit). The model comes
//     back as JSON. If the helper crashes, the IDE shows the reason
//     and the control is a placeholder — the IDE stays alive.
//   * There is no in-process fallback. If the helper or the
//     matching-bitness runtime is missing, the error says exactly
//     what to install; silently loading the OCX in-process is how
//     we got here.
// ---------------------------------------------------------------------

/// <summary>Which helper process a type-library read routes to.
/// Pure decision logic, headless-tested for the full matrix.</summary>
public sealed record AxTypeLibRoute(
    AxBitness HelperBitness,
    string RuntimeId,
    bool AssumedLegacy32Bit)
{
    /// <summary>Route by OCX bitness, never by host bitness: the
    /// helper must match the OCX. Unknown bitness (missing file /
    /// not a PE / registered-only) assumes legacy 32-bit, the same
    /// assumption the made-exe RID decision makes. ARM64 OCX has no
    /// VB7 helper: returns null and the caller reports it.</summary>
    public static AxTypeLibRoute? Decide(AxBitness ocxBitness) =>
        ocxBitness switch
        {
            AxBitness.X86 => new(AxBitness.X86, "win-x86", false),
            AxBitness.X64 => new(AxBitness.X64, "win-x64", false),
            AxBitness.Unknown => new(AxBitness.X86, "win-x86", true),
            _ => null, // Arm64
        };
}

/// <summary>Public, crash-safe type-library reader used by the IDE
/// and vb7c. Same signatures as before; the implementation is now
/// bitness-gate + helper process, never in-process COM.</summary>
public static class AxTypeLibReader
{
    public static bool IsSupported => OperatingSystem.IsWindows();

    public static bool TryRead(string path, out AxTypeLibrary? library,
        out string? error)
    {
        library = null;
        error = null;
        if (!IsSupported)
        {
            error = "type libraries can only be read on Windows";
            return false;
        }
        if (!File.Exists(path))
        {
            error = $"OCX file not found: {path}";
            return false;
        }
        // Bitness gate FIRST: header bytes only, before any COM.
        var bitness = PeBitness.ReadFile(path);
        var route = AxTypeLibRoute.Decide(bitness);
        if (route is null)
        {
            error = $"{Path.GetFileName(path)} is {bitness.Describe()}; " +
                    "VB7 cannot read or host an ARM64 ActiveX control";
            return false;
        }
        return AxTypeLibHelperClient.Run(
            route, new[] { "--file", Path.GetFullPath(path) },
            out library, out error);
    }

    /// <summary>Read a registered type library by GUID + version.
    /// The server file is located through the registry (advapi32
    /// reads only — no COM activation, no loading) so bitness is
    /// known before the helper is chosen; when no file is found the
    /// helper resolves the registration itself at assumed-legacy
    /// 32-bit.</summary>
    public static bool TryReadRegistered(Guid typeLibId, string? version,
        out AxTypeLibrary? library, out string? error)
    {
        library = null;
        error = null;
        if (!IsSupported)
        {
            error = "type libraries can only be read on Windows";
            return false;
        }
        var registeredPath = RegisteredTypeLibPath(typeLibId, version);
        if (registeredPath is not null && File.Exists(registeredPath))
            return TryRead(registeredPath, out library, out error);
        var route = AxTypeLibRoute.Decide(AxBitness.Unknown)!;
        return AxTypeLibHelperClient.Run(
            route,
            new[] { "--registered", typeLibId.ToString("B"),
                    version ?? "" },
            out library, out error);
    }

    // ---- registry path lookup (no COM, no loading) --------------------
    // HKCR\TypeLib\{guid}\{major.minor}\{lcid}\win32|win64 -> path.
    // Both registry views are probed (KEY_WOW64_32KEY / _64KEY) so a
    // 64-bit IDE finds 32-bit registrations and vice versa.

    internal static string? RegisteredTypeLibPath(
        Guid typeLibId, string? version)
    {
        var (major, minor) = ParseVersion(version);
        foreach (var view in new[] { "win32", "win64" })
        foreach (var lcid in new[] { "0", "9", "409" })
        {
            var path = RegistryDefaultValue(
                $@"TypeLib\{typeLibId:B}\{major}.{minor}\{lcid}\{view}",
                wow64Flag: view == "win32" ? 0x0200 : 0x0100);
            if (!string.IsNullOrWhiteSpace(path))
                return Environment.ExpandEnvironmentVariables(
                    path.Trim().Trim('"'));
        }
        return null;
    }

    private static (ushort Major, ushort Minor) ParseVersion(
        string? version)
    {
        if (version is null) return (1, 0);
        var parts = version.Split('.');
        ushort.TryParse(parts.ElementAtOrDefault(0), out var major);
        ushort.TryParse(parts.ElementAtOrDefault(1), out var minor);
        return (major == 0 ? (ushort)1 : major, minor);
    }

    private static string? RegistryDefaultValue(
        string subKey, int wow64Flag)
    {
        if (!IsSupported) return null;
        const int hkeyClassesRoot = unchecked((int)0x80000000);
        const int keyRead = 0x20019;
        if (RegOpenKeyEx(new IntPtr(hkeyClassesRoot), subKey, 0,
                keyRead | wow64Flag, out var key) != 0)
            return null;
        try
        {
            uint size = 0;
            if (RegQueryValueEx(key, null, IntPtr.Zero, out _,
                    IntPtr.Zero, ref size) != 0 || size == 0)
                return null;
            var buffer = Marshal.AllocHGlobal((int)size);
            try
            {
                if (RegQueryValueEx(key, null, IntPtr.Zero, out _,
                        buffer, ref size) != 0)
                    return null;
                return Marshal.PtrToStringUni(buffer);
            }
            finally { Marshal.FreeHGlobal(buffer); }
        }
        finally { RegCloseKey(key); }
    }

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)]
    private static extern int RegOpenKeyEx(IntPtr key, string subKey,
        int options, int access, out IntPtr result);

    [DllImport("advapi32.dll", CharSet = CharSet.Unicode)]
    private static extern int RegQueryValueEx(IntPtr key, string? name,
        IntPtr reserved, out uint type, IntPtr data, ref uint size);

    [DllImport("advapi32.dll")]
    private static extern int RegCloseKey(IntPtr key);
}

/// <summary>Launches VB7.TypeLibHelper at the OCX's bitness and
/// parses its JSON model. Every failure — missing helper, missing
/// matching runtime, helper crash, timeout, malformed output — is
/// a readable error, never an exception into the IDE.</summary>
internal static class AxTypeLibHelperClient
{
    internal const string HelperDllName = "VB7.TypeLibHelper.dll";
    private static readonly TimeSpan Timeout = TimeSpan.FromSeconds(60);

    internal static bool Run(AxTypeLibRoute route, string[] args,
        out AxTypeLibrary? library, out string? error)
    {
        library = null;
        error = null;
        var helperDll = LocateHelperDll();
        if (helperDll is null)
        {
            error = HelperDllName + " not found next to the IDE/vb7c; " +
                    "reinstall or rebuild VB7 (the type library is " +
                    "never read in-process: a bad OCX must not be " +
                    "able to crash the IDE)";
            return false;
        }
        var launch = ResolveLaunch(route, helperDll, out error);
        if (launch is null) return false;
        var (fileName, prefixArgs) = launch.Value;

        var start = new ProcessStartInfo
        {
            FileName = fileName,
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
        };
        foreach (var arg in prefixArgs) start.ArgumentList.Add(arg);
        foreach (var arg in args) start.ArgumentList.Add(arg);

        string stdout, stderr;
        int exitCode;
        try
        {
            using var process = Process.Start(start)
                ?? throw new InvalidOperationException(
                    "helper process did not start");
            var stdoutTask = process.StandardOutput.ReadToEndAsync();
            var stderrTask = process.StandardError.ReadToEndAsync();
            if (!process.WaitForExit((int)Timeout.TotalMilliseconds))
            {
                try { process.Kill(entireProcessTree: true); }
                catch { /* already gone */ }
                error = $"type-library helper ({route.RuntimeId}) " +
                        "timed out reading the OCX; the control " +
                        "shows as a placeholder";
                return false;
            }
            stdout = stdoutTask.GetAwaiter().GetResult();
            stderr = stderrTask.GetAwaiter().GetResult();
            exitCode = process.ExitCode;
        }
        catch (Exception ex) when (ex is InvalidOperationException or
                                       System.ComponentModel
                                           .Win32Exception or IOException)
        {
            error = $"cannot start type-library helper " +
                    $"({route.RuntimeId}): {ex.Message}. " +
                    RuntimeHint(route);
            return false;
        }

        if (AxTypeLibraryJson.TryParseResult(stdout,
                out library, out error))
            return true;
        // Helper crashed (e.g. the OCX took it down): report, the
        // IDE survives. That is the whole point of the helper.
        if (exitCode != 0 && string.IsNullOrWhiteSpace(stdout))
            error = $"type-library helper ({route.RuntimeId}) " +
                    $"crashed reading the OCX (exit code {exitCode})" +
                    (string.IsNullOrWhiteSpace(stderr)
                        ? "" : ": " + stderr.Trim()) +
                    "; the IDE is unaffected and the control shows " +
                    "as a placeholder. " + RuntimeHint(route);
        return false;
    }

    private static string RuntimeHint(AxTypeLibRoute route) =>
        route.HelperBitness == AxBitness.X86
            ? "For 32-bit OCX work the 32-bit .NET 10 runtime " +
              "(x86) must be installed."
            : "The 64-bit .NET 10 runtime must be installed.";

    internal static string? LocateHelperDll()
    {
        var env = Environment.GetEnvironmentVariable(
            "VB7_TYPELIB_HELPER");
        if (!string.IsNullOrEmpty(env) && File.Exists(env))
            return env;
        var baseDir = AppContext.BaseDirectory;
        foreach (var candidate in new[]
                 {
                     Path.Combine(baseDir, HelperDllName),
                     Path.Combine(baseDir, "typelib-helper",
                         HelperDllName),
                 })
            if (File.Exists(candidate)) return candidate;
        return null;
    }

    /// <summary>How to launch the helper at the route's bitness:
    /// same-bitness via the dotnet host; cross-bitness via a
    /// generated apphost exe for the target RID (cached under
    /// %TEMP%\VB7\TypeLibHelper\&lt;rid&gt;), falling back to an
    /// installed matching-bitness dotnet.exe. Null + error when
    /// neither is available — never an in-process fallback.</summary>
    /// <summary>Pick the dotnet host executable for a helper that
    /// must run at THIS process's bitness. Bare "dotnet" is wrong:
    /// PATH lookup finds whichever install comes first (usually the
    /// 64-bit one), so an x86 IDE launched a 64-bit helper that
    /// died reading a 32-bit OCX and the designer fell back to a
    /// placeholder (2026-12-13 user test). The x86 IDE itself is
    /// launched via the x86 dotnet host, so Environment.ProcessPath
    /// is the right host when it is dotnet; otherwise the
    /// Program Files location for this bitness; bare "dotnet" only
    /// as a last resort. Pure decision, headless-tested.</summary>
    internal static string ChooseSameBitnessDotnet(
        string? processPath, string? matchingDotnetExe)
    {
        if (!string.IsNullOrEmpty(processPath))
        {
            var name = Path.GetFileNameWithoutExtension(processPath);
            if (name.Equals("dotnet", StringComparison.OrdinalIgnoreCase))
                return processPath;
        }
        return matchingDotnetExe ?? "dotnet";
    }

    internal static (string FileName, string[] PrefixArgs)?
        ResolveLaunch(AxTypeLibRoute route, string helperDll,
            out string? error)
    {
        error = null;
        if (route.HelperBitness == PeBitness.CurrentProcess)
            return (ChooseSameBitnessDotnet(
                        Environment.ProcessPath,
                        MatchingDotnetExe(PeBitness.CurrentProcess)),
                    new[] { helperDll });

        // Cross-bitness: apphost exe for the target RID.
        try
        {
            var exe = EnsureHelperAppHost(route, helperDll);
            if (exe is not null) return (exe, Array.Empty<string>());
        }
        catch (Exception ex) when (ex is CompileException or
                                       IOException or
                                       UnauthorizedAccessException)
        {
            error = ex.Message;
        }

        var dotnet = MatchingDotnetExe(route.HelperBitness);
        if (dotnet is not null)
            return (dotnet, new[] { helperDll });

        error ??= $"no {route.RuntimeId} apphost template and no " +
                  $"{route.HelperBitness.Describe()} dotnet.exe found";
        error += ". " + RuntimeHint(route) +
                 " Installing the .NET 10 SDK and publishing a " +
                 $"{route.RuntimeId} project once also fetches the " +
                 "apphost pack VB7 uses to launch the helper.";
        return null;
    }

    private static string? MatchingDotnetExe(AxBitness bitness)
    {
        var programFiles = bitness == AxBitness.X86
            ? Environment.GetFolderPath(
                Environment.SpecialFolder.ProgramFilesX86)
            : Environment.GetFolderPath(
                Environment.SpecialFolder.ProgramFiles);
        if (programFiles.Length == 0) return null;
        var candidate = Path.Combine(programFiles, "dotnet",
            "dotnet.exe");
        return File.Exists(candidate) ? candidate : null;
    }

    /// <summary>Materialize (once, cached) a console apphost exe +
    /// helper dll + runtimeconfig for the target RID. The helper
    /// has no package dependencies (linked sources only), so dll +
    /// runtimeconfig beside the exe is the whole deployment.</summary>
    private static string? EnsureHelperAppHost(
        AxTypeLibRoute route, string helperDll)
    {
        var cacheDir = Path.Combine(Path.GetTempPath(), "VB7",
            "TypeLibHelper", route.RuntimeId);
        var exe = Path.Combine(cacheDir, "VB7.TypeLibHelper.exe");
        var cachedDll = Path.Combine(cacheDir, HelperDllName);
        var runtimeConfig = Path.Combine(cacheDir,
            "VB7.TypeLibHelper.runtimeconfig.json");
        var helperStamp = new FileInfo(helperDll);
        if (File.Exists(exe) && File.Exists(cachedDll) &&
            new FileInfo(cachedDll).Length == helperStamp.Length &&
            new FileInfo(cachedDll).LastWriteTimeUtc >=
                helperStamp.LastWriteTimeUtc)
            return exe;

        Directory.CreateDirectory(cacheDir);
        File.Copy(helperDll, cachedDll, overwrite: true);
        File.WriteAllText(runtimeConfig,
            VbCompiler.RuntimeConfigJson(winForms: false));
        var apphost = VbCompiler.CreateAppHost(HelperDllName,
            runtimeId: route.RuntimeId, guiSubsystem: false);
        File.WriteAllBytes(exe, apphost);
        return exe;
    }
}
