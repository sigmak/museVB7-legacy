namespace VB7.Ide;

// ---------------------------------------------------------------------
// Startup flow (first Windows user test, 2026-12-13): cancelling the
// New Project dialog at startup used to exit the IDE. The decision
// lives here, headless, so it is testable: cancel = open the IDE
// empty (no project), from where File > New/Open/Recent all work.
// The dialog itself is in the WinForms shell (VB7.IDE.Dialogs) and
// reports one of these actions.
// ---------------------------------------------------------------------

/// <summary>What the user chose in the startup / New Project dialog.</summary>
public enum StartupAction
{
    /// <summary>Create a new Standard EXE project.</summary>
    CreateNew,

    /// <summary>Open an existing .vbp chosen in the dialog.</summary>
    OpenExisting,

    /// <summary>Cancelled: start with no project open.</summary>
    StartEmpty,
}

/// <summary>Result of a startup choice. Session is null exactly when
/// the IDE starts empty (cancelled dialog).</summary>
public sealed record StartupOutcome(ProjectSession? Session)
{
    public bool IsEmpty => Session is null;
}

public static class StartupFlow
{
    /// <summary>Dialog cancelled/closed: the IDE opens empty instead
    /// of exiting. Closing that empty IDE exits normally.</summary>
    public static StartupOutcome Cancelled() => new(null);

    /// <summary>Open an existing project chosen at startup. Throws a
    /// clear FileNotFoundException when the .vbp or files it
    /// references are missing (see ProjectSession.Open).</summary>
    public static StartupOutcome Open(string vbpPath) =>
        new(ProjectSession.Open(vbpPath));

    /// <summary>Create a new project. When a project of the same name
    /// already exists in the folder, overwrite must be true — the
    /// shell asks the user first; nothing is clobbered silently.</summary>
    public static StartupOutcome Create(
        string directory, string projectName, bool overwrite = false) =>
        new(ProjectSession.CreateNew(directory, projectName, overwrite));
}
