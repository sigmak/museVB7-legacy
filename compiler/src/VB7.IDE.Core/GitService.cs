using System.Diagnostics;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// Source control (Git) integration v1 (user request, 2026-12-13:
// "소스코드 버전 관리 기능이 없네? 이거는 중요한 기능인데").
//
// Deliberately lightweight: the system git CLI, no library. Scope:
// detect a repository around the project folder, branch + dirty
// state for the status bar, per-file markers for the explorer,
// Initialize Repository (git init + .gitignore for bin/obj),
// Commit (stage the project folder, message from the shell), and
// Push/Pull when a remote exists. No merge-conflict UI and no
// history graph in v1 — conflicts surface as git's own output in
// the IDE Output panel.
//
// Parsing and command construction are pure/headless (IdeCheck);
// only RunAsync touches a process. Tests use temp dirs only.
// ---------------------------------------------------------------------

/// <summary>One `git status --porcelain` entry. Path is relative to
/// the repository root, forward slashes (git's own format).</summary>
public sealed record GitStatusEntry(
    string IndexStatus, string WorkTreeStatus, string Path,
    string? OriginalPath = null)
{
    public bool IsUntracked => IndexStatus == "?" && WorkTreeStatus == "?";

    /// <summary>Short marker for the project explorer: "?" new,
    /// "A" added, "D" deleted, "R" renamed, "M" modified.</summary>
    public string Marker => IsUntracked ? "?"
        : IndexStatus != " " && IndexStatus != "?"
            ? IndexStatus
            : WorkTreeStatus;
}

/// <summary>Parsed repository state for one project folder.</summary>
public sealed record GitRepoStatus(
    bool IsRepository,
    string? Root,
    string? Branch,
    int Ahead,
    int Behind,
    IReadOnlyList<GitStatusEntry> Entries,
    bool HasRemote)
{
    public bool IsDirty => Entries.Count > 0;

    public static GitRepoStatus NotARepository { get; } =
        new(false, null, null, 0, 0, Array.Empty<GitStatusEntry>(), false);

    /// <summary>Status-bar text, e.g. "⎇ main ● 3 changed ↑1".
    /// Empty when the project is not in a repository.</summary>
    public string StatusText => !IsRepository
        ? ""
        : $"⎇ {Branch ?? "(detached)"}" +
          (IsDirty ? $" ● {Entries.Count} changed" : " ✓ clean") +
          (Ahead > 0 ? $" ↑{Ahead}" : "") +
          (Behind > 0 ? $" ↓{Behind}" : "");

    /// <summary>Marker for a project-relative file path
    /// (either slash style), or null when git sees no change.</summary>
    public string? MarkerFor(string projectRelativePath, string projectDir)
    {
        if (!IsRepository || Root is null) return null;
        var full = Path.GetFullPath(
            Path.Combine(projectDir, projectRelativePath));
        var relative = Path.GetRelativePath(Root, full)
            .Replace('\\', '/');
        return Entries.FirstOrDefault(e =>
            e.Path.Equals(relative, StringComparison.OrdinalIgnoreCase))
            ?.Marker;
    }
}

public sealed class GitService
{
    /// <summary>The .gitignore Initialize Repository writes: build
    /// output and intermediates never belong in source control
    /// (bin/ = runnable files, obj/ = generated C# + publish temp).</summary>
    public const string GitIgnoreContent =
        "# VB7 build output (runnable files; rebuild with Make)\n" +
        "bin/\n" +
        "# VB7 intermediates (generated C#, publish temp)\n" +
        "obj/\n" +
        "# Visual Studio / user files\n" +
        "*.user\n" +
        ".vs/\n";

    // ---- pure: parsing ---------------------------------------------------

    /// <summary>Parse `git status --porcelain=v1 --branch` output:
    /// the "## branch...upstream [ahead N, behind M]" header plus
    /// XY path entries (renames "old -&gt; new", quoted paths).</summary>
    public static (string? Branch, int Ahead, int Behind,
        IReadOnlyList<GitStatusEntry> Entries) ParsePorcelain(string output)
    {
        string? branch = null;
        var ahead = 0;
        var behind = 0;
        var entries = new List<GitStatusEntry>();
        foreach (var rawLine in output.Replace("\r\n", "\n").Split('\n'))
        {
            if (rawLine.Length == 0) continue;
            if (rawLine.StartsWith("## ", StringComparison.Ordinal))
            {
                var header = rawLine[3..];
                if (header.StartsWith("No commits yet on ",
                        StringComparison.Ordinal))
                {
                    branch = header["No commits yet on ".Length..].Trim();
                    continue;
                }
                if (header.StartsWith("HEAD (no branch)",
                        StringComparison.Ordinal))
                    continue; // detached: branch stays null
                var dots = header.IndexOf("...", StringComparison.Ordinal);
                var bracket = header.IndexOf(" [", StringComparison.Ordinal);
                var nameEnd = dots >= 0 ? dots
                    : bracket >= 0 ? bracket : header.Length;
                branch = header[..nameEnd].Trim();
                if (bracket >= 0)
                {
                    var inside = header[(bracket + 2)..].TrimEnd(']');
                    foreach (var part in inside.Split(','))
                    {
                        var trimmed = part.Trim();
                        if (trimmed.StartsWith("ahead ") &&
                            int.TryParse(trimmed[6..], out var a))
                            ahead = a;
                        else if (trimmed.StartsWith("behind ") &&
                                 int.TryParse(trimmed[7..], out var b))
                            behind = b;
                    }
                }
                continue;
            }
            if (rawLine.Length < 4) continue;
            var index = rawLine[..1];
            var workTree = rawLine[1..2];
            var path = rawLine[3..];
            string? original = null;
            var arrow = path.IndexOf(" -> ", StringComparison.Ordinal);
            if (arrow >= 0)
            {
                original = Unquote(path[..arrow]);
                path = path[(arrow + 4)..];
            }
            entries.Add(new GitStatusEntry(
                index, workTree, Unquote(path), original));
        }
        return (branch, ahead, behind, entries);
    }

    private static string Unquote(string path)
    {
        path = path.Trim();
        if (path.Length >= 2 && path[0] == '"' && path[^1] == '"')
            path = path[1..^1].Replace("\\\"", "\"").Replace("\\\\", "\\");
        return path;
    }

    // ---- pure: command construction ----------------------------------------

    public static string[] StatusArguments() =>
        new[] { "status", "--porcelain=v1", "--branch" };

    public static string[] InitArguments() => new[] { "init" };

    /// <summary>Stage everything under the project folder (run with
    /// the project folder as working directory).</summary>
    public static string[] StageAllArguments() =>
        new[] { "add", "-A", "--", "." };

    public static string[] CommitArguments(string message) =>
        new[] { "commit", "-m", message };

    public static string[] PushArguments() => new[] { "push" };

    public static string[] PullArguments() =>
        new[] { "pull", "--ff-only" };

    public static string[] RemoteArguments() => new[] { "remote" };

    // ---- repository detection / .gitignore ----------------------------------

    /// <summary>Repository root containing directory (a .git folder
    /// or file in it or any parent), or null.</summary>
    public static string? FindRepositoryRoot(string directory)
    {
        var dir = new DirectoryInfo(Path.GetFullPath(directory));
        while (dir is not null)
        {
            var git = Path.Combine(dir.FullName, ".git");
            if (Directory.Exists(git) || File.Exists(git))
                return dir.FullName;
            dir = dir.Parent;
        }
        return null;
    }

    /// <summary>Write .gitignore into directory, or append the VB7
    /// entries an existing one is missing. Never removes user
    /// lines. Returns true when the file changed.</summary>
    public static bool EnsureGitIgnore(string directory)
    {
        var path = Path.Combine(directory, ".gitignore");
        if (!File.Exists(path))
        {
            File.WriteAllText(path, GitIgnoreContent);
            return true;
        }
        var existing = File.ReadAllText(path);
        var lines = existing.Replace("\r\n", "\n").Split('\n')
            .Select(l => l.Trim()).ToHashSet(StringComparer.Ordinal);
        var missing = GitIgnoreContent.Replace("\r\n", "\n").Split('\n')
            .Where(l => l.Trim().Length > 0 &&
                        !l.TrimStart().StartsWith('#') &&
                        !lines.Contains(l.Trim()))
            .ToList();
        if (missing.Count == 0) return false;
        var separator = existing.EndsWith('\n') ? "" : "\n";
        File.AppendAllText(path,
            separator + "# VB7 build output/intermediates\n" +
            string.Join("\n", missing) + "\n");
        return true;
    }

    // ---- running git ----------------------------------------------------------

    /// <summary>True when a git CLI answers on PATH.</summary>
    public async Task<bool> IsGitAvailableAsync(
        CancellationToken ct = default)
    {
        try
        {
            var (exitCode, _) = await RunGitAsync(
                Environment.CurrentDirectory,
                new[] { "--version" }, ct);
            return exitCode == 0;
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception
                                       or InvalidOperationException)
        {
            return false;
        }
    }

    /// <summary>Branch/dirty/remote state for a project folder.
    /// NotARepository when no .git is found upward.</summary>
    public async Task<GitRepoStatus> GetStatusAsync(
        string projectDirectory, CancellationToken ct = default)
    {
        var root = FindRepositoryRoot(projectDirectory);
        if (root is null) return GitRepoStatus.NotARepository;
        var (_, statusOutput) = await RunGitAsync(
            root, StatusArguments(), ct);
        var (branch, ahead, behind, entries) =
            ParsePorcelain(statusOutput);
        var (_, remoteOutput) = await RunGitAsync(
            root, RemoteArguments(), ct);
        return new GitRepoStatus(true, root, branch, ahead, behind,
            entries, remoteOutput.Trim().Length > 0);
    }

    /// <summary>git init in the project folder + .gitignore.
    /// Returns git's output; throws on failure.</summary>
    public async Task<string> InitializeRepositoryAsync(
        string projectDirectory, CancellationToken ct = default)
    {
        Directory.CreateDirectory(projectDirectory);
        var (exitCode, output) = await RunGitAsync(
            projectDirectory, InitArguments(), ct);
        if (exitCode != 0)
            throw new InvalidOperationException(
                "git init failed:\n" + output.Trim());
        EnsureGitIgnore(projectDirectory);
        return output;
    }

    /// <summary>Stage the whole project folder and commit it.
    /// Returns git's output; throws with git's message on failure
    /// (nothing to commit, missing identity, …).</summary>
    public async Task<string> CommitAllAsync(
        string projectDirectory, string message,
        CancellationToken ct = default)
    {
        if (string.IsNullOrWhiteSpace(message))
            throw new ArgumentException(
                "Commit message is empty.", nameof(message));
        var root = FindRepositoryRoot(projectDirectory)
            ?? throw new InvalidOperationException(
                "Not a Git repository. Initialize one first " +
                "(Source Control ▸ Initialize Repository).");
        var (stageExit, stageOutput) = await RunGitAsync(
            projectDirectory, StageAllArguments(), ct);
        if (stageExit != 0)
            throw new InvalidOperationException(
                "git add failed:\n" + stageOutput.Trim());
        var (exitCode, output) = await RunGitAsync(
            root, CommitArguments(message.Trim()), ct);
        if (exitCode != 0)
            throw new InvalidOperationException(
                "git commit failed:\n" + output.Trim());
        return output;
    }

    public Task<string> PushAsync(
        string projectDirectory, CancellationToken ct = default) =>
        RunRemoteAsync(projectDirectory, PushArguments(), "push", ct);

    /// <summary>Fast-forward only: a diverged branch fails with
    /// git's message instead of opening a merge the IDE cannot
    /// resolve (no conflict UI in v1).</summary>
    public Task<string> PullAsync(
        string projectDirectory, CancellationToken ct = default) =>
        RunRemoteAsync(projectDirectory, PullArguments(), "pull", ct);

    private async Task<string> RunRemoteAsync(
        string projectDirectory, string[] arguments, string verb,
        CancellationToken ct)
    {
        var root = FindRepositoryRoot(projectDirectory)
            ?? throw new InvalidOperationException(
                "Not a Git repository. Initialize one first " +
                "(Source Control ▸ Initialize Repository).");
        var (_, remoteOutput) = await RunGitAsync(
            root, RemoteArguments(), ct);
        if (remoteOutput.Trim().Length == 0)
            throw new InvalidOperationException(
                $"No Git remote is configured, so there is nowhere " +
                $"to {verb}. Add one with: git remote add origin <url>");
        var (exitCode, output) = await RunGitAsync(root, arguments, ct);
        if (exitCode != 0)
            throw new InvalidOperationException(
                $"git {verb} failed:\n" + output.Trim());
        return output;
    }

    /// <summary>Run git in a working directory, capturing
    /// stdout+stderr. Throws Win32Exception when git is not
    /// installed (the shell turns that into a clear message).</summary>
    public async Task<(int ExitCode, string Output)> RunGitAsync(
        string workingDirectory, IReadOnlyList<string> arguments,
        CancellationToken ct = default)
    {
        var start = new ProcessStartInfo("git")
        {
            WorkingDirectory = workingDirectory,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        foreach (var argument in arguments)
            start.ArgumentList.Add(argument);
        using var process = Process.Start(start)
            ?? throw new InvalidOperationException(
                "Could not start git. Is Git installed and on PATH?");
        var stdout = process.StandardOutput.ReadToEndAsync(ct);
        var stderr = process.StandardError.ReadToEndAsync(ct);
        try
        {
            await process.WaitForExitAsync(ct);
        }
        catch (OperationCanceledException)
        {
            try { process.Kill(entireProcessTree: true); }
            catch (InvalidOperationException) { /* already exited */ }
            throw;
        }
        return (process.ExitCode, (await stdout) + (await stderr));
    }
}
