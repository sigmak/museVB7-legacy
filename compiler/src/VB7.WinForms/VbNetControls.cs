using System.Drawing;
using System.Windows.Forms;

namespace VB7.WinForms;

// ---------------------------------------------------------------------
// .NET (WinForms) controls exposed in the VB7 Toolbox as VB7.*
// designer types (2026-12-13 toolbox expansion). Same wrapper rules
// as the VB6 controls in VbControls.cs: Left/Top/Width/Height are
// twips, BackColor/ForeColor are OLE integers, Caption aliases Text
// where that is the natural VB6-ish name, and every wrapper carries
// Index for control arrays. Everything else keeps its WinForms name,
// so user code uses the .NET API directly (Nodes, Items, TabPages…).
// ---------------------------------------------------------------------

public class VbTreeView : TreeView, IVbControl
{
    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbListView : ListView, IVbControl
{
    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbTabControl : TabControl, IVbControl
{
    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbTabPage : TabPage, IVbControl
{
    public int Index { get; set; } = -1;
    public string Caption { get => Text; set => Text = value; }
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbDateTimePicker : DateTimePicker, IVbControl
{
    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

/// <summary>NumericUpDown with Double-typed Value/Minimum/Maximum/
/// Increment (WinForms uses Decimal, which VB6 code has no literal
/// for; Double is the VB6-friendly surface).</summary>
public class VbNumericUpDown : NumericUpDown, IVbControl
{
    public int Index { get; set; } = -1;
    public new double Value
    {
        get => (double)base.Value;
        set => base.Value = (decimal)Math.Clamp(value,
            (double)base.Minimum, (double)base.Maximum);
    }
    public new double Minimum
    {
        get => (double)base.Minimum;
        set => base.Minimum = (decimal)value;
    }
    public new double Maximum
    {
        get => (double)base.Maximum;
        set => base.Maximum = (decimal)value;
    }
    public new double Increment
    {
        get => (double)base.Increment;
        set => base.Increment = (decimal)value;
    }
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbRichTextBox : RichTextBox, IVbControl
{
    public int Index { get; set; } = -1;
    public bool MultiLine { get => Multiline; set => Multiline = value; }
    public bool Locked { get => ReadOnly; set => ReadOnly = value; }
    public int SelStart { get => SelectionStart; set => SelectionStart = value; }
    public int SelLength { get => SelectionLength; set => SelectionLength = value; }
    public string SelText { get => SelectedText; set => SelectedText = value; }
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbProgressBar : ProgressBar, IVbControl
{
    public int Index { get; set; } = -1;
    public int Min { get => Minimum; set => Minimum = value; }
    public int Max { get => Maximum; set => Maximum = value; }
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbTrackBar : TrackBar, IVbControl
{
    public int Index { get; set; } = -1;
    public int Min { get => Minimum; set => Minimum = value; }
    public int Max { get => Maximum; set => Maximum = value; }
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbMonthCalendar : MonthCalendar, IVbControl
{
    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

/// <summary>SplitContainer; SplitterDistance is in twips like every
/// other VB7 geometry value.</summary>
public class VbSplitContainer : SplitContainer, IVbControl
{
    public int Index { get; set; } = -1;
    public new int SplitterDistance
    {
        get => VbConvert.PxToTwips(base.SplitterDistance);
        set => base.SplitterDistance = VbConvert.TwipsToPx(value);
    }
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbToolStrip : ToolStrip, IVbControl
{
    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbStatusStrip : StatusStrip, IVbControl
{
    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

/// <summary>ToolStrip item (nested Begin VB7.ToolStripButton inside a
/// ToolStrip block). Caption aliases Text.</summary>
public class VbToolStripButton : ToolStripButton
{
    public int Index { get; set; } = -1;
    public string Caption { get => Text ?? ""; set => Text = value; }
}

/// <summary>StatusStrip item (nested Begin VB7.ToolStripStatusLabel
/// inside a StatusStrip block). Caption aliases Text.</summary>
public class VbToolStripStatusLabel : ToolStripStatusLabel
{
    public int Index { get; set; } = -1;
    public string Caption { get => Text ?? ""; set => Text = value; }
}

/// <summary>Non-visual component: lives in the designer component
/// tray; Left/Top are tray coordinates (twips), stored only.
/// NotifyIcon is sealed, so this wraps by composition and forwards
/// the events codegen wires.</summary>
public class VbNotifyIcon
{
    private readonly NotifyIcon _icon = new();
    public int Index { get; set; } = -1;
    public string Name { get; set; } = "";
    public int Left { get; set; }
    public int Top { get; set; }
    public string Caption { get => _icon.Text ?? ""; set => _icon.Text = value; }
    public string Text { get => _icon.Text ?? ""; set => _icon.Text = value; }
    public bool Visible { get => _icon.Visible; set => _icon.Visible = value; }
    public Icon? Icon { get => _icon.Icon; set => _icon.Icon = value; }
    public string BalloonTipTitle
    {
        get => _icon.BalloonTipTitle;
        set => _icon.BalloonTipTitle = value;
    }
    public string BalloonTipText
    {
        get => _icon.BalloonTipText;
        set => _icon.BalloonTipText = value;
    }
    public void ShowBalloonTip(int timeout) => _icon.ShowBalloonTip(timeout);
    public event EventHandler? Click
    {
        add => _icon.Click += value;
        remove => _icon.Click -= value;
    }
    public event EventHandler? DoubleClick
    {
        add => _icon.DoubleClick += value;
        remove => _icon.DoubleClick -= value;
    }
    public event MouseEventHandler? MouseClick
    {
        add => _icon.MouseClick += value;
        remove => _icon.MouseClick -= value;
    }
    public event MouseEventHandler? MouseDoubleClick
    {
        add => _icon.MouseDoubleClick += value;
        remove => _icon.MouseDoubleClick -= value;
    }
    public event EventHandler? BalloonTipClicked
    {
        add => _icon.BalloonTipClicked += value;
        remove => _icon.BalloonTipClicked -= value;
    }
    public event EventHandler? BalloonTipClosed
    {
        add => _icon.BalloonTipClosed += value;
        remove => _icon.BalloonTipClosed -= value;
    }
}

// Common dialogs: non-visual components. The WinForms dialog
// classes are sealed, so these wrap by composition and expose the
// properties the designer/codegen set. ShowDialog returns a VB6-ish
// Integer (1 = OK, 2 = Cancel, other DialogResult values as-is)
// so `If dlg.ShowDialog() = 1 Then` works in VB6 code.

public class VbOpenFileDialog
{
    private readonly OpenFileDialog _dialog = new();
    public int Index { get; set; } = -1;
    public string Name { get; set; } = "";
    public int Left { get; set; }
    public int Top { get; set; }
    public string Title { get => _dialog.Title; set => _dialog.Title = value; }
    public string Filter { get => _dialog.Filter; set => _dialog.Filter = value; }
    public string FileName { get => _dialog.FileName; set => _dialog.FileName = value; }
    public string[] FileNames => _dialog.FileNames;
    public string SafeFileName => _dialog.SafeFileName;
    public string InitialDirectory { get => _dialog.InitialDirectory; set => _dialog.InitialDirectory = value; }
    public string DefaultExt { get => _dialog.DefaultExt; set => _dialog.DefaultExt = value; }
    public bool CheckFileExists { get => _dialog.CheckFileExists; set => _dialog.CheckFileExists = value; }
    public bool CheckPathExists { get => _dialog.CheckPathExists; set => _dialog.CheckPathExists = value; }
    public bool RestoreDirectory { get => _dialog.RestoreDirectory; set => _dialog.RestoreDirectory = value; }
    public bool MultiSelect { get => _dialog.Multiselect; set => _dialog.Multiselect = value; }
    public int ShowDialog() => (int)_dialog.ShowDialog();
    public event EventHandler? HelpRequest
    {
        add => _dialog.HelpRequest += value;
        remove => _dialog.HelpRequest -= value;
    }
}

public class VbSaveFileDialog
{
    private readonly SaveFileDialog _dialog = new();
    public int Index { get; set; } = -1;
    public string Name { get; set; } = "";
    public int Left { get; set; }
    public int Top { get; set; }
    public string Title { get => _dialog.Title; set => _dialog.Title = value; }
    public string Filter { get => _dialog.Filter; set => _dialog.Filter = value; }
    public string FileName { get => _dialog.FileName; set => _dialog.FileName = value; }
    public string InitialDirectory { get => _dialog.InitialDirectory; set => _dialog.InitialDirectory = value; }
    public string DefaultExt { get => _dialog.DefaultExt; set => _dialog.DefaultExt = value; }
    public bool CheckFileExists { get => _dialog.CheckFileExists; set => _dialog.CheckFileExists = value; }
    public bool CheckPathExists { get => _dialog.CheckPathExists; set => _dialog.CheckPathExists = value; }
    public bool RestoreDirectory { get => _dialog.RestoreDirectory; set => _dialog.RestoreDirectory = value; }
    public bool OverwritePrompt { get => _dialog.OverwritePrompt; set => _dialog.OverwritePrompt = value; }
    public int ShowDialog() => (int)_dialog.ShowDialog();
    public event EventHandler? HelpRequest
    {
        add => _dialog.HelpRequest += value;
        remove => _dialog.HelpRequest -= value;
    }
}

public class VbFolderBrowserDialog
{
    private readonly FolderBrowserDialog _dialog = new();
    public int Index { get; set; } = -1;
    public string Name { get; set; } = "";
    public int Left { get; set; }
    public int Top { get; set; }
    public string Description { get => _dialog.Description; set => _dialog.Description = value; }
    public string SelectedPath { get => _dialog.SelectedPath; set => _dialog.SelectedPath = value; }
    public bool ShowNewFolderButton { get => _dialog.ShowNewFolderButton; set => _dialog.ShowNewFolderButton = value; }
    public int ShowDialog() => (int)_dialog.ShowDialog();
    public event EventHandler? HelpRequest
    {
        add => _dialog.HelpRequest += value;
        remove => _dialog.HelpRequest -= value;
    }
}

public class VbColorDialog
{
    private readonly ColorDialog _dialog = new();
    public int Index { get; set; } = -1;
    public string Name { get; set; } = "";
    public int Left { get; set; }
    public int Top { get; set; }
    /// <summary>Chosen color as an OLE integer (VB6 color format).</summary>
    public int Color
    {
        get => VbConvert.ToOle(_dialog.Color);
        set => _dialog.Color = VbConvert.FromOle(value);
    }
    public bool FullOpen { get => _dialog.FullOpen; set => _dialog.FullOpen = value; }
    public bool AllowFullOpen { get => _dialog.AllowFullOpen; set => _dialog.AllowFullOpen = value; }
    public bool AnyColor { get => _dialog.AnyColor; set => _dialog.AnyColor = value; }
    public bool SolidColorOnly { get => _dialog.SolidColorOnly; set => _dialog.SolidColorOnly = value; }
    public int ShowDialog() => (int)_dialog.ShowDialog();
    public event EventHandler? HelpRequest
    {
        add => _dialog.HelpRequest += value;
        remove => _dialog.HelpRequest -= value;
    }
}

public class VbFontDialog
{
    private readonly FontDialog _dialog = new();
    public int Index { get; set; } = -1;
    public string Name { get; set; } = "";
    public int Left { get; set; }
    public int Top { get; set; }
    public Font Font { get => _dialog.Font; set => _dialog.Font = value; }
    public bool ShowColor { get => _dialog.ShowColor; set => _dialog.ShowColor = value; }
    public bool ShowEffects { get => _dialog.ShowEffects; set => _dialog.ShowEffects = value; }
    public bool ShowApply { get => _dialog.ShowApply; set => _dialog.ShowApply = value; }
    public bool ShowHelp { get => _dialog.ShowHelp; set => _dialog.ShowHelp = value; }
    public int MinSize { get => _dialog.MinSize; set => _dialog.MinSize = value; }
    public int MaxSize { get => _dialog.MaxSize; set => _dialog.MaxSize = value; }
    public int ShowDialog() => (int)_dialog.ShowDialog();
    public event EventHandler? HelpRequest
    {
        add => _dialog.HelpRequest += value;
        remove => _dialog.HelpRequest -= value;
    }
}

/// <summary>
/// Placeholder for an OCX/COM control that cannot be hosted here
/// (real hosting is VbAxHost + the generated wrapper, 2026-12-13).
/// Used when the type library is unavailable (no reference / file
/// missing / not on Windows), the OCX is not registered, or its
/// bitness does not match the designer process: the designer renders
/// this clearly-labeled placeholder with the reason instead of
/// crashing, and a compile without a type-library model falls back
/// to it with OCX-specific properties/events reported as not-mapped
/// comments. Geometry/Caption/common properties work in VB6 units
/// (twips/OLE) and common events (Click etc.) fire.
/// </summary>
public class VbOcxPlaceholder : Panel, IVbControl
{
    public VbOcxPlaceholder()
    {
        BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
        base.BackColor = SystemColors.ControlLight;
    }

    public int Index { get; set; } = -1;

    /// <summary>Original OCX type name, e.g.
    /// "MSFlexGridLib.MSFlexGrid" (set by generated code).</summary>
    public string OcxTypeName { get; set; } = "";

    /// <summary>Why the real control is not hosted (designer:
    /// missing/unregistered/bitness mismatch). Shown under the
    /// type name; empty for the compile-time fallback.</summary>
    public string Reason { get; set; } = "";

    public string Caption { get => Text ?? ""; set => Text = value; }
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var label = (Name.Length > 0 ? Name + "\n" : "") +
                    (OcxTypeName.Length > 0 ? OcxTypeName : "OCX") +
                    "\n(OCX placeholder)" +
                    (Reason.Length > 0 ? "\n" + Reason : "");
        TextRenderer.DrawText(e.Graphics, label, Font, ClientRectangle,
            SystemColors.GrayText,
            TextFormatFlags.HorizontalCenter |
            TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak);
    }

    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}
