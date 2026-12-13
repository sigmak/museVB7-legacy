
namespace VB7.Ide;

// VB7 integrated IDE (roadmap phase 4).
// usage: VB7.IDE [Project1.vbp]
//
// Startup (fixed after the first Windows user test, 2026-12-13):
// with a .vbp path argument that project opens directly. With no
// argument the New Project dialog shows first — Create, Open
// Existing…, or Cancel. Cancelling opens the IDE empty (no
// project) instead of exiting; File > New/Open/Recent work from
// there, and closing the empty IDE exits normally. A bad path
// argument shows the error and falls back to the dialog.
internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        ApplicationConfiguration.Initialize();
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);

        // Exception guard: a designer/IDE exception (e.g. the
        // TabControl adornment crash, 2026-12-13) shows a message,
        // logs to the Output panel, and the IDE recovers instead
        // of stopping. Nothing is swallowed silently.
        Application.SetUnhandledExceptionMode(
            UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) =>
        {
            var form = Application.OpenForms.OfType<MainForm>()
                .FirstOrDefault();
            if (form is not null)
                form.ReportUnhandledException(e.Exception);
            else
                MessageBox.Show(
                    $"{e.Exception.GetType().Name}: {e.Exception.Message}",
                    "VB7 IDE", MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
        };
        AppDomain.CurrentDomain.UnhandledException += (_, e) =>
        {
            if (e.ExceptionObject is Exception ex)
                MessageBox.Show(
                    $"{ex.GetType().Name}: {ex.Message}",
                    "VB7 IDE", MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
        };

        ProjectSession? session = null;
        if (args.Length > 0)
        {
            try
            {
                session = StartupFlow.Open(args[0]).Session;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Could not open {args[0]}:\n{ex.Message}",
                    "VB7 IDE", MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }
        if (session is null &&
            (args.Length == 0 || !File.Exists(args[0])))
        {
            // No (usable) argument: offer Create / Open Existing.
            // Cancel is not an exit — it starts empty.
            using var dialog = new NewProjectDialog();
            dialog.StartPosition = FormStartPosition.CenterScreen;
            if (dialog.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    session = dialog.Choice switch
                    {
                        StartupAction.OpenExisting => StartupFlow.Open(
                            dialog.SelectedProjectPath!).Session,
                        StartupAction.CreateNew => StartupFlow.Create(
                            dialog.ProjectDirectory, dialog.ProjectName,
                            dialog.Overwrite).Session,
                        _ => null,
                    };
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message, "VB7 IDE",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    session = null; // fall through to the empty IDE
                }
            }
        }
        Application.Run(new MainForm(session));
    }
}
