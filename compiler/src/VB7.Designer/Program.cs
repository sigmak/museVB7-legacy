namespace VB7.Designer;

// VB7 form designer (roadmap phase 3B).
// usage: VB7.Designer [Form1.frm]
// Theme/palette/canvas/inspector live in VB7.Designer.UI (phase 4).
// Modern designer UX (component palette + Object Inspector, after
// Delphi; snap guides / multi-select / searchable properties after
// modern IDEs) over the VB6 .frm format — not a VB6 IDE replica.
internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        ApplicationConfiguration.Initialize();
        Application.SetHighDpiMode(HighDpiMode.PerMonitorV2);
        var session = args.Length > 0 && File.Exists(args[0])
            ? DesignerSession.Open(args[0])
            : DesignerSession.NewForm();
        Application.Run(new MainForm(session));
    }
}

