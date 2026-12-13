using System.Drawing;
using System.Windows.Forms;

namespace VB7.WinForms;

// ---------------------------------------------------------------------
// VB6 form base class + dialogs (roadmap phase 3A).
// Generated form classes derive from VbForm; VB6 form members
// (Caption, ScaleWidth, WindowState as Integer, Show vbModal, Unload,
// Cls/Print/Line/Circle/PSet/Point in twips) live here so user code
// compiles unchanged. Default-instance semantics (Form2.Show) are
// generated per form class; see WinFormsCodeGen.
// ---------------------------------------------------------------------

public class VbForm : Form
{
    private VbDrawingSurface? _surface;
    private VbDrawingSurface Surface => _surface ??= new VbDrawingSurface(this);

    public string Caption { get => Text; set => Text = value; }

    // Geometry in twips, hiding the pixel members (see VbControls).
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }

    /// <summary>VB6 ScaleWidth/ScaleHeight (twips; ScaleMode other
    /// than twips is a documented limit).</summary>
    public int ScaleWidth
    {
        get => VbConvert.PxToTwips(ClientSize.Width);
        set => ClientSize = new Size(VbConvert.TwipsToPx(value), ClientSize.Height);
    }

    public int ScaleHeight
    {
        get => VbConvert.PxToTwips(ClientSize.Height);
        set => ClientSize = new Size(ClientSize.Width, VbConvert.TwipsToPx(value));
    }

    public int ScaleLeft { get; set; }
    public int ScaleTop { get; set; }
    public int ScaleMode { get; set; } = 1; // 1 = twips

    /// <summary>VB6 WindowState: 0 Normal, 1 Minimized, 2 Maximized.</summary>
    public new int WindowState
    {
        get => base.WindowState switch
        {
            FormWindowState.Minimized => 1,
            FormWindowState.Maximized => 2,
            _ => 0,
        };
        set => base.WindowState = value switch
        {
            1 => FormWindowState.Minimized,
            2 => FormWindowState.Maximized,
            _ => FormWindowState.Normal,
        };
    }

    public int MousePointer
    {
        get => 0;
        set => Cursor = VbConvert.MousePointerToCursor(value);
    }

    public int CurrentX { get => Surface.CurrentX; set => Surface.CurrentX = value; }
    public int CurrentY { get => Surface.CurrentY; set => Surface.CurrentY = value; }
    public int DrawWidth { get => Surface.DrawWidth; set => Surface.DrawWidth = value; }

    /// <summary>VB6 Show [vbModal | vbModeless].</summary>
    public new void Show() => base.Show();

    public void Show(object? modal)
    {
        if (modal is not null && VB.CLng(modal) == 1) ShowDialog();
        else base.Show();
    }

    /// <summary>VB6 Unload Me.</summary>
    public void Unload() => Close();

    public void SetFocus() => Focus();

    /// <summary>VB6 Move left[, top[, width[, height]]] in twips.</summary>
    public new void Move(params object?[] args) => VbMove.Apply(this, args);

    public void Cls() => Surface.Cls();
    public void Line(int x1, int y1, int x2, int y2, int? color = null) =>
        Surface.Line(x1, y1, x2, y2, color);
    public void Circle(int x, int y, int radius, int? color = null) =>
        Surface.Circle(x, y, radius, color);
    public void PSet(int x, int y, int? color = null) => Surface.PSet(x, y, color);
    public int Point(int x, int y) => Surface.Point(x, y);

    /// <summary>VB6 form Print: draws at CurrentX/CurrentY (twips).</summary>
    public void Print(params object?[] args) =>
        Surface.PrintText(string.Join(" ", args.Select(VB.CStr)));

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        _surface?.Paint(e.Graphics);
    }
}

/// <summary>Form-level helpers called from generated code.</summary>
public static class VbForms
{
    /// <summary>VB6 Unload statement: closes the form (Form_Unload /
    /// Form_QueryUnload run through FormClosing wiring).</summary>
    public static void Unload(object? form)
    {
        switch (form)
        {
            case null:
                throw new VBRuntimeException(91);
            case Form f:
                f.Close();
                break;
            case VBControl control:
                control.Hide();
                break;
            default:
                throw new VBRuntimeException(13, "Unload: not a form");
        }
    }

    /// <summary>LoadPicture: image from file; empty path clears
    /// (returns null), missing file is VB6 error 53.</summary>
    public static Image? LoadPicture(object? path)
    {
        var file = VB.CStr(path);
        if (file.Length == 0) return null;
        if (!File.Exists(file)) throw new VBRuntimeException(53);
        // Copy so the file is not locked for the app's lifetime.
        using var stream = File.OpenRead(file);
        return Image.FromStream(new MemoryStream(ReadAll(stream)));
    }

    private static byte[] ReadAll(Stream stream)
    {
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return ms.ToArray();
    }
}

/// <summary>Real WinForms MsgBox/InputBox for form programs.
/// (Headless/console programs keep the VB7.Runtime stubs.)</summary>
public static class VbDialogs
{
    /// <summary>VB6 MsgBox(prompt[, buttons[, title]]). Buttons is the
    /// VB6 bit field: type + icon + default button. Returns the VB6
    /// result constant (vbOK=1, vbCancel=2, vbAbort=3, vbRetry=4,
    /// vbIgnore=5, vbYes=6, vbNo=7).</summary>
    public static int MsgBox(object? prompt, object? buttons = null, object? title = null)
    {
        var flags = buttons is null ? 0 : VB.CLng(buttons);
        var buttonSet = (flags & 0xF) switch
        {
            1 => MessageBoxButtons.OKCancel,
            2 => MessageBoxButtons.AbortRetryIgnore,
            3 => MessageBoxButtons.YesNoCancel,
            4 => MessageBoxButtons.YesNo,
            5 => MessageBoxButtons.RetryCancel,
            _ => MessageBoxButtons.OK,
        };
        var icon = (flags & 0xF0) switch
        {
            16 => MessageBoxIcon.Error,       // vbCritical
            32 => MessageBoxIcon.Question,    // vbQuestion
            48 => MessageBoxIcon.Warning,     // vbExclamation
            64 => MessageBoxIcon.Information, // vbInformation
            _ => MessageBoxIcon.None,
        };
        var defaultButton = (flags & 0xF00) switch
        {
            256 => MessageBoxDefaultButton.Button2,
            512 => MessageBoxDefaultButton.Button3,
            _ => MessageBoxDefaultButton.Button1,
        };
        var result = MessageBox.Show(
            VB.CStr(prompt),
            title is null ? "" : VB.CStr(title),
            buttonSet, icon, defaultButton);
        return result switch
        {
            DialogResult.OK => 1,
            DialogResult.Cancel => 2,
            DialogResult.Abort => 3,
            DialogResult.Retry => 4,
            DialogResult.Ignore => 5,
            DialogResult.Yes => 6,
            DialogResult.No => 7,
            _ => 2,
        };
    }

    /// <summary>VB6 InputBox(prompt[, title[, default]]). Cancel
    /// returns "" as in VB6.</summary>
    public static string InputBox(object? prompt, object? title = null,
        object? def = null)
    {
        using var dialog = new Form
        {
            Text = title is null ? "" : VB.CStr(title),
            FormBorderStyle = FormBorderStyle.FixedDialog,
            StartPosition = FormStartPosition.CenterParent,
            MinimizeBox = false,
            MaximizeBox = false,
            ShowInTaskbar = false,
            ClientSize = new Size(360, 130),
        };
        var label = new Label
        {
            Text = VB.CStr(prompt),
            Location = new Point(12, 12),
            Size = new Size(336, 40),
        };
        var textBox = new TextBox
        {
            Text = def is null ? "" : VB.CStr(def),
            Location = new Point(12, 56),
            Size = new Size(336, 23),
        };
        var ok = new Button
        {
            Text = "OK",
            DialogResult = DialogResult.OK,
            Location = new Point(192, 92),
            Size = new Size(75, 26),
        };
        var cancel = new Button
        {
            Text = "Cancel",
            DialogResult = DialogResult.Cancel,
            Location = new Point(273, 92),
            Size = new Size(75, 26),
        };
        dialog.Controls.AddRange(new Control[] { label, textBox, ok, cancel });
        dialog.AcceptButton = ok;
        dialog.CancelButton = cancel;
        return dialog.ShowDialog() == DialogResult.OK ? textBox.Text : "";
    }
}

/// <summary>Loads form/project icons embedded as manifest
/// resources by the compiler (VB7Icon in the .frm/.vbp; the .ico
/// bytes travel inside the dll, no loose file at runtime).</summary>
public static class VbIcon
{
    // Icon(Stream) may keep reading from the stream, so the
    // stream is cached alongside the icon for the process life.
    private static readonly Dictionary<string, (Icon Icon, MemoryStream Stream)>
        Cache = new();

    public static Icon FromResource(
        System.Reflection.Assembly assembly, string resourceName)
    {
        var key = assembly.FullName + "|" + resourceName;
        lock (Cache)
        {
            if (Cache.TryGetValue(key, out var cached))
                return cached.Icon;
            using var resource = assembly.GetManifestResourceStream(resourceName)
                ?? throw new InvalidOperationException(
                    $"Embedded icon resource '{resourceName}' is " +
                    $"missing from {assembly.GetName().Name}.dll. " +
                    "Rebuild the project with vb7c.");
            var stream = new MemoryStream();
            resource.CopyTo(stream);
            stream.Position = 0;
            var icon = new Icon(stream);
            Cache[key] = (icon, stream);
            return icon;
        }
    }
}
