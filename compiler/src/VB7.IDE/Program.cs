
namespace VB7.Ide;

// VB7 integrated IDE (roadmap phase 4).
// usage: VB7.IDE [Project1.vbp]
//
// Startup choice (kept simple, documented here): with a .vbp path
// argument that project opens directly. With no argument the New
// Project dialog shows first (template/name/location, plus the
// Recent Projects menu once inside); cancelling it exits instead of
// opening an empty IDE with nothing to edit. A bad path argument
// shows the error and falls back to the New Project dialog.
internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        ApplicationConfiguration.Initialize();
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);

        ProjectSession? session = null;
        if (args.Length > 0 && File.Exists(args[0]))
        {
            try
            {
                session = ProjectSession.Open(args[0]);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    $"Could not open {args[0]}:\n{ex.Message}",
                    "VB7 IDE", MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }
        if (session is null)
        {
            using var dialog = new NewProjectDialog();
            dialog.StartPosition = FormStartPosition.CenterScreen;
            if (dialog.ShowDialog() != DialogResult.OK)
                return; // cancelled: exit (see header comment)
            try
            {
                session = ProjectSession.CreateNew(
                    dialog.ProjectDirectory, dialog.ProjectName);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "VB7 IDE",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
        }
        Application.Run(new MainForm(session));
    }
}
