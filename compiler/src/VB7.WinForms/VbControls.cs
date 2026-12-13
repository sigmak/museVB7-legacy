using System.Drawing;
using System.Windows.Forms;

namespace VB7.WinForms;

// ---------------------------------------------------------------------
// VB6 control wrappers over WinForms (roadmap phase 3A).
//
// Design decision: VB6 property names live HERE, in a small runtime
// library, not in generated code. Generated forms declare fields of
// these wrapper types, so user code like
//     lblTime.Caption = "..."   chk.Value = 1   lst.AddItem x
//     txt.Left = 120            (twips!)        lbl.BackColor = vbRed
// compiles unchanged: Caption/Value/ListIndex/AddItem/... are wrapper
// members, Left/Top/Width/Height are twips (VB6 units, /15 = pixels
// at 96 DPI), BackColor/ForeColor are OLE color integers.
//
// The twips/OLE members hide the WinForms members of the same name
// (`new`). WinForms internals use the base members and are unaffected;
// generated InitializeComponent code sets the twips/OLE members with
// the exact values from the .frm file, which keeps generated C#
// readable against the .frm source.
// ---------------------------------------------------------------------

/// <summary>Unit/color conversions between VB6 and WinForms.</summary>
public static class VbConvert
{
    public const int TwipsPerPixel = 15; // 96 DPI

    public static int TwipsToPx(int twips) =>
        (int)Math.Round(twips / (double)TwipsPerPixel);

    public static int PxToTwips(int px) => px * TwipsPerPixel;

    /// <summary>OLE color (BGR, or &amp;H800000xx system color) -> Color.</summary>
    public static Color FromOle(int ole)
    {
        if ((ole & unchecked((int)0x80000000)) != 0)
        {
            return (ole & 0xFF) switch
            {
                0 => SystemColors.ScrollBar,        // vbScrollBars
                1 => SystemColors.Desktop,          // vbDesktop
                2 => SystemColors.ActiveCaption,    // vbActiveTitleBar
                3 => SystemColors.InactiveCaption,  // vbInactiveTitleBar
                4 => SystemColors.Menu,             // vbMenuBar
                5 => SystemColors.Window,           // vbWindowBackground
                6 => SystemColors.WindowFrame,      // vbWindowFrame
                7 => SystemColors.MenuText,         // vbMenuText
                8 => SystemColors.WindowText,       // vbWindowText
                9 => SystemColors.ActiveCaptionText,// vbTitleBarText
                10 => SystemColors.ActiveBorder,    // vbActiveBorder
                11 => SystemColors.InactiveBorder,  // vbInactiveBorder
                12 => SystemColors.AppWorkspace,    // vbApplicationWorkspace
                13 => SystemColors.Highlight,       // vbHighlight
                14 => SystemColors.HighlightText,   // vbHighlightText
                15 => SystemColors.Control,         // vbButtonFace
                16 => SystemColors.ControlDark,     // vbButtonShadow
                17 => SystemColors.GrayText,        // vbGrayText
                18 => SystemColors.ControlText,     // vbButtonText
                19 => SystemColors.InactiveCaptionText, // vbInactiveCaptionText
                20 => SystemColors.ControlLightLight,   // vb3DHighlight
                21 => SystemColors.ControlDarkDark,     // vb3DDKShadow
                22 => SystemColors.ControlLight,        // vb3DLight
                23 => SystemColors.InfoText,        // vbInfoText
                24 => SystemColors.Info,            // vbInfoBackground
                _ => SystemColors.Control,
            };
        }
        return Color.FromArgb(ole & 0xFF, (ole >> 8) & 0xFF, (ole >> 16) & 0xFF);
    }

    public static int ToOle(Color color) =>
        color.R | (color.G << 8) | (color.B << 16);

    /// <summary>Late-bound property set by name (design-time value
    /// for a member the reference metadata did not list — e.g. the
    /// assembly was updated after the .frm was saved). Converts the
    /// .frm scalar to the property type; throws with the member
    /// name when it truly does not exist.</summary>
    public static void SetPropertyByName(
        object target, string name, object? value)
    {
        var property = target.GetType().GetProperty(name,
            System.Reflection.BindingFlags.Public |
            System.Reflection.BindingFlags.Instance |
            System.Reflection.BindingFlags.IgnoreCase)
            ?? throw new MissingMemberException(
                $"{target.GetType().FullName} has no public " +
                $"property '{name}'");
        if (!property.CanWrite)
            throw new MissingMemberException(
                $"{target.GetType().FullName}.{name} is read-only");
        object? converted = value;
        if (value is not null &&
            !property.PropertyType.IsInstanceOfType(value))
        {
            var type = Nullable.GetUnderlyingType(
                property.PropertyType) ?? property.PropertyType;
            converted = type.IsEnum
                ? Enum.ToObject(type, value)
                : type == typeof(Color) && value is IConvertible
                    ? FromOle(Convert.ToInt32(value))
                    : Convert.ChangeType(value, type,
                        System.Globalization.CultureInfo
                            .InvariantCulture);
        }
        property.SetValue(target, converted);
    }

    /// <summary>VB6 MousePointer enum -> Cursor (common values).</summary>
    public static Cursor MousePointerToCursor(int value) => value switch
    {
        1 => Cursors.Arrow,       // vbArrow
        2 => Cursors.Cross,       // vbCrosshair
        3 => Cursors.IBeam,       // vbIbeam
        7 => Cursors.SizeNS,      // vbSizeNS
        8 => Cursors.SizeWE,      // vbSizeWE
        9 => Cursors.SizeNWSE,    // vbSizeNWSE
        10 => Cursors.SizeNESW,   // vbSizeNESW
        11 => Cursors.No,         // vbNoDrop
        12 => Cursors.No,         // vbNoDrop (alt)
        13 => Cursors.WaitCursor, // vbHourglass
        14 => Cursors.AppStarting,
        15 => Cursors.SizeAll,    // vbSizeAll
        _ => Cursors.Default,     // 0 vbDefault, 99 vbCustom (icon not loaded)
    };
}

/// <summary>
/// Persistent drawing surface behind PictureBox/Form graphics
/// (Cls/Line/Circle/PSet/Point/Print), in twips coordinates.
/// </summary>
internal sealed class VbDrawingSurface
{
    private Bitmap? _bitmap;
    private readonly Control _owner;

    public VbDrawingSurface(Control owner) => _owner = owner;

    public int CurrentX { get; set; } // twips
    public int CurrentY { get; set; } // twips
    public int DrawWidth { get; set; } = 1;

    private Graphics EnsureGraphics()
    {
        var width = Math.Max(1, _owner.ClientSize.Width);
        var height = Math.Max(1, _owner.ClientSize.Height);
        if (_bitmap is null || _bitmap.Width < width || _bitmap.Height < height)
        {
            var next = new Bitmap(Math.Max(width, _bitmap?.Width ?? 0),
                                  Math.Max(height, _bitmap?.Height ?? 0));
            if (_bitmap is not null)
            {
                using var g = Graphics.FromImage(next);
                g.DrawImageUnscaled(_bitmap, 0, 0);
                _bitmap.Dispose();
            }
            _bitmap = next;
        }
        return Graphics.FromImage(_bitmap);
    }

    public void Paint(Graphics graphics)
    {
        if (_bitmap is not null)
            graphics.DrawImageUnscaled(_bitmap, 0, 0);
    }

    public void Cls()
    {
        using var g = EnsureGraphics();
        g.Clear(_owner.BackColor);
        CurrentX = CurrentY = 0;
        _owner.Invalidate();
    }

    public void Line(int x1, int y1, int x2, int y2, int? oleColor = null)
    {
        using var g = EnsureGraphics();
        using var pen = new Pen(
            oleColor is { } c ? VbConvert.FromOle(c) : _owner.ForeColor,
            Math.Max(1, DrawWidth));
        g.DrawLine(pen, VbConvert.TwipsToPx(x1), VbConvert.TwipsToPx(y1),
                   VbConvert.TwipsToPx(x2), VbConvert.TwipsToPx(y2));
        CurrentX = x2;
        CurrentY = y2;
        _owner.Invalidate();
    }

    public void Circle(int x, int y, int radius, int? oleColor = null)
    {
        using var g = EnsureGraphics();
        using var pen = new Pen(
            oleColor is { } c ? VbConvert.FromOle(c) : _owner.ForeColor,
            Math.Max(1, DrawWidth));
        var r = VbConvert.TwipsToPx(radius);
        g.DrawEllipse(pen, VbConvert.TwipsToPx(x) - r, VbConvert.TwipsToPx(y) - r,
                      r * 2, r * 2);
        _owner.Invalidate();
    }

    public void PSet(int x, int y, int? oleColor = null)
    {
        using var g = EnsureGraphics();
        using var brush = new SolidBrush(
            oleColor is { } c ? VbConvert.FromOle(c) : _owner.ForeColor);
        var size = Math.Max(1, DrawWidth);
        g.FillRectangle(brush, VbConvert.TwipsToPx(x), VbConvert.TwipsToPx(y), size, size);
        CurrentX = x;
        CurrentY = y;
        _owner.Invalidate();
    }

    public int Point(int x, int y)
    {
        if (_bitmap is null) return -1;
        var px = VbConvert.TwipsToPx(x);
        var py = VbConvert.TwipsToPx(y);
        if (px < 0 || py < 0 || px >= _bitmap.Width || py >= _bitmap.Height)
            return -1;
        return VbConvert.ToOle(_bitmap.GetPixel(px, py));
    }

    public void PrintText(string text)
    {
        using var g = EnsureGraphics();
        using var brush = new SolidBrush(_owner.ForeColor);
        var x = VbConvert.TwipsToPx(CurrentX);
        var y = VbConvert.TwipsToPx(CurrentY);
        g.DrawString(text, _owner.Font, brush, x, y);
        CurrentY += VbConvert.PxToTwips(_owner.Font.Height);
        _owner.Invalidate();
    }
}

/// <summary>Shared VB6 members for visual controls. Implemented per
/// wrapper (C# has no mixins); this interface documents the surface
/// generated/user code may rely on.</summary>
public interface IVbControl
{
    int Index { get; set; }
    int Left { get; set; }
    int Top { get; set; }
    int Width { get; set; }
    int Height { get; set; }
    int BackColor { get; set; }
    int ForeColor { get; set; }
    int MousePointer { get; set; }
    void SetFocus();
    void Move(params object?[] args);
    void ZOrder(params object?[] args);
}

// Geometry/color boilerplate is repeated per wrapper on purpose:
// each wrapper must hide the WinForms members with VB6-typed ones.

public class VbLabel : Label, IVbControl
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
    /// <summary>VB6 BackStyle: 0 Transparent, 1 Opaque.</summary>
    public int BackStyle
    {
        get => base.BackColor == Color.Transparent ? 0 : 1;
        set { if (value == 0) base.BackColor = Color.Transparent; }
    }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbTextBox : TextBox, IVbControl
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
    /// <summary>VB6 Locked = WinForms ReadOnly.</summary>
    public bool Locked { get => ReadOnly; set => ReadOnly = value; }
    /// <summary>VB6 MultiLine = WinForms Multiline (casing).</summary>
    public bool MultiLine { get => Multiline; set => Multiline = value; }
    public int SelStart { get => SelectionStart; set => SelectionStart = value; }
    public int SelLength { get => SelectionLength; set => SelectionLength = value; }
    public string SelText { get => SelectedText; set => SelectedText = value; }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbButton : Button, IVbControl
{
    public int Index { get; set; } = -1;
    public string Caption { get => Text; set => Text = value; }
    /// <summary>VB6 CommandButton.Value: setting True clicks it.</summary>
    public bool Value
    {
        get => false;
        set { if (value) PerformClick(); }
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

public class VbCheckBox : CheckBox, IVbControl
{
    public int Index { get; set; } = -1;
    public string Caption { get => Text; set => Text = value; }
    /// <summary>VB6 Value: 0 Unchecked, 1 Checked, 2 Grayed.</summary>
    public int Value
    {
        get => CheckState switch
        {
            CheckState.Checked => 1,
            CheckState.Indeterminate => 2,
            _ => 0,
        };
        set
        {
            if (value == 2) ThreeState = true;
            CheckState = value switch
            {
                1 => CheckState.Checked,
                2 => CheckState.Indeterminate,
                _ => CheckState.Unchecked,
            };
        }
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

public class VbOptionButton : RadioButton, IVbControl
{
    public int Index { get; set; } = -1;
    public string Caption { get => Text; set => Text = value; }
    /// <summary>VB6 OptionButton.Value is Boolean.</summary>
    public bool Value { get => Checked; set => Checked = value; }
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

/// <summary>Shared ListBox/ComboBox VB6 list semantics.</summary>
internal sealed class VbItemData
{
    private readonly List<int> _data = new();
    public int NewIndex { get; set; } = -1;

    public void Inserted(int index, bool appended)
    {
        _data.Insert(Math.Clamp(index, 0, _data.Count), 0);
        NewIndex = index;
        _ = appended;
    }

    public void Removed(int index)
    {
        if (index >= 0 && index < _data.Count) _data.RemoveAt(index);
    }

    public void Cleared()
    {
        _data.Clear();
        NewIndex = -1;
    }

    public int Get(int index) =>
        index >= 0 && index < _data.Count ? _data[index]
            : throw new VBRuntimeException(381, "Invalid property array index");

    public void Set(int index, int value)
    {
        while (_data.Count <= index) _data.Add(0);
        _data[index] = value;
    }
}

public class VbListBox : ListBox, IVbControl
{
    private readonly VbItemData _itemData = new();
    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }

    public int ListIndex { get => SelectedIndex; set => SelectedIndex = value; }
    public int ListCount => Items.Count;
    public int NewIndex => _itemData.NewIndex;
    public int SelCount => SelectedIndices.Count;
    public string get_List(int index) => VB.CStr(Items[index]);
    public void set_List(int index, string value) => Items[index] = value;
    public int get_ItemData(int index) => _itemData.Get(index);
    public void set_ItemData(int index, int value) => _itemData.Set(index, value);
    public bool get_Selected(int index) => GetSelected(index);
    public void set_Selected(int index, bool value) => SetSelected(index, value);

    public void AddItem(object? item, object? index = null)
    {
        if (index is null)
        {
            Items.Add(VB.CStr(item));
            _itemData.Inserted(Items.Count - 1, appended: true);
        }
        else
        {
            var i = VB.CLng(index);
            Items.Insert(i, VB.CStr(item));
            _itemData.Inserted(i, appended: false);
        }
    }

    public void RemoveItem(object? index)
    {
        var i = VB.CLng(index);
        if (i < 0 || i >= Items.Count)
            throw new VBRuntimeException(381, "Invalid property array index");
        Items.RemoveAt(i);
        _itemData.Removed(i);
    }

    public void Clear()
    {
        Items.Clear();
        _itemData.Cleared();
    }

    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbComboBox : ComboBox, IVbControl
{
    private readonly VbItemData _itemData = new();
    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }

    /// <summary>VB6 Style: 0 Dropdown Combo, 1 Simple Combo, 2 Dropdown List.</summary>
    public int Style
    {
        get => DropDownStyle switch
        {
            ComboBoxStyle.Simple => 1,
            ComboBoxStyle.DropDownList => 2,
            _ => 0,
        };
        set => DropDownStyle = value switch
        {
            1 => ComboBoxStyle.Simple,
            2 => ComboBoxStyle.DropDownList,
            _ => ComboBoxStyle.DropDown,
        };
    }

    public int ListIndex { get => SelectedIndex; set => SelectedIndex = value; }
    public int ListCount => Items.Count;
    public int NewIndex => _itemData.NewIndex;
    public int SelStart { get => SelectionStart; set => SelectionStart = value; }
    public int SelLength { get => SelectionLength; set => SelectionLength = value; }
    public string SelText { get => SelectedText; set => SelectedText = value; }
    public string get_List(int index) => VB.CStr(Items[index]);
    public void set_List(int index, string value) => Items[index] = value;
    public int get_ItemData(int index) => _itemData.Get(index);
    public void set_ItemData(int index, int value) => _itemData.Set(index, value);

    public void AddItem(object? item, object? index = null)
    {
        if (index is null)
        {
            Items.Add(VB.CStr(item));
            _itemData.Inserted(Items.Count - 1, appended: true);
        }
        else
        {
            var i = VB.CLng(index);
            Items.Insert(i, VB.CStr(item));
            _itemData.Inserted(i, appended: false);
        }
    }

    public void RemoveItem(object? index)
    {
        var i = VB.CLng(index);
        if (i < 0 || i >= Items.Count)
            throw new VBRuntimeException(381, "Invalid property array index");
        Items.RemoveAt(i);
        _itemData.Removed(i);
    }

    public void Clear()
    {
        Items.Clear();
        _itemData.Cleared();
        Text = "";
    }

    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbFrame : GroupBox, IVbControl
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

public class VbPictureBox : PictureBox, IVbControl
{
    private VbDrawingSurface? _surface;
    private VbDrawingSurface Surface => _surface ??= new VbDrawingSurface(this);

    public int Index { get; set; } = -1;
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }

    /// <summary>VB6 Picture (LoadPicture result).</summary>
    public Image? Picture { get => Image; set => Image = value; }

    /// <summary>VB6 AutoSize: control resizes to the picture.</summary>
    public override bool AutoSize
    {
        get => SizeMode == PictureBoxSizeMode.AutoSize;
        set => SizeMode = value ? PictureBoxSizeMode.AutoSize : PictureBoxSizeMode.Normal;
    }

    public int ScaleWidth => VbConvert.PxToTwips(ClientSize.Width);
    public int ScaleHeight => VbConvert.PxToTwips(ClientSize.Height);
    public int CurrentX { get => Surface.CurrentX; set => Surface.CurrentX = value; }
    public int CurrentY { get => Surface.CurrentY; set => Surface.CurrentY = value; }
    public int DrawWidth { get => Surface.DrawWidth; set => Surface.DrawWidth = value; }

    public void Cls() => Surface.Cls();
    public void Line(int x1, int y1, int x2, int y2, int? color = null) =>
        Surface.Line(x1, y1, x2, y2, color);
    public void Circle(int x, int y, int radius, int? color = null) =>
        Surface.Circle(x, y, radius, color);
    public void PSet(int x, int y, int? color = null) => Surface.PSet(x, y, color);
    public int Point(int x, int y) => Surface.Point(x, y);
    public void Print(params object?[] args) =>
        Surface.PrintText(string.Join(" ", args.Select(VB.CStr)));

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        _surface?.Paint(e.Graphics);
    }

    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

/// <summary>VB.Image: lightweight picture, Stretch property.</summary>
public class VbImage : PictureBox, IVbControl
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
    public Image? Picture { get => Image; set => Image = value; }
    public bool Stretch
    {
        get => SizeMode == PictureBoxSizeMode.StretchImage;
        set => SizeMode = value ? PictureBoxSizeMode.StretchImage : PictureBoxSizeMode.Normal;
    }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

/// <summary>VB.Timer: Interval/Enabled are native WinForms members;
/// Left/Top are design-time only and stored.</summary>
public class VbTimer : System.Windows.Forms.Timer
{
    public int Index { get; set; } = -1;
    public string Name { get; set; } = "";
    public int Left { get; set; }
    public int Top { get; set; }
}

public class VbHScrollBar : HScrollBar, IVbControl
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
    public int Min { get => Minimum; set => Minimum = value; }
    public int Max { get => Maximum; set => Maximum = value; }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

public class VbVScrollBar : VScrollBar, IVbControl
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
    public int Min { get => Minimum; set => Minimum = value; }
    public int Max { get => Maximum; set => Maximum = value; }
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

/// <summary>VB.Menu item. Checked/Enabled/Visible are native
/// ToolStripMenuItem members; Caption maps to Text.</summary>
public class VbMenuItem : ToolStripMenuItem
{
    public int Index { get; set; } = -1;
    public string Caption { get => Text ?? ""; set => Text = value; }
    /// <summary>VB6 Shortcut enum value, stored; codegen maps common
    /// values to ShortcutKeys. Setting it at run time does not remap.</summary>
    public int Shortcut { get; set; }
}

/// <summary>
/// VB.Shape / MSDataGridLib-style decoration: custom-painted control.
/// Shape: 0 Rectangle, 1 Square, 2 Oval, 3 Circle, 4 Rounded
/// Rectangle, 5 Rounded Square. FillStyle 0 Solid, 1 Transparent
/// (other hatch styles draw solid — documented limit).
/// </summary>
public class VbShape : Control, IVbControl
{
    public VbShape()
    {
        SetStyle(ControlStyles.SupportsTransparentBackColor |
                 ControlStyles.OptimizedDoubleBuffer, true);
        base.BackColor = Color.Transparent;
    }

    public int Index { get; set; } = -1;
    public int Shape { get; set; }
    public int FillColor { get; set; }
    public int FillStyle { get; set; } = 1;
    public int BorderColor { get; set; }
    public int BorderStyle { get; set; } = 1;
    public int BorderWidth { get; set; } = 1;
    public int BackStyle { get; set; } = 1;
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
        var rect = new Rectangle(0, 0, Math.Max(1, base.Width - 1),
                                 Math.Max(1, base.Height - 1));
        if (Shape is 1 or 3 or 5) // square/circle: fit the smaller side
        {
            var side = Math.Min(rect.Width, rect.Height);
            rect = new Rectangle(rect.X, rect.Y, side, side);
        }
        var g = e.Graphics;
        if (FillStyle == 0)
        {
            using var brush = new SolidBrush(VbConvert.FromOle(FillColor));
            if (Shape is 2 or 3) g.FillEllipse(brush, rect);
            else g.FillRectangle(brush, rect);
        }
        if (BorderStyle != 0)
        {
            using var pen = new Pen(VbConvert.FromOle(BorderColor),
                                    Math.Max(1, BorderWidth));
            if (BorderStyle == 2) pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dash;
            if (BorderStyle == 3) pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dot;
            if (Shape is 2 or 3) g.DrawEllipse(pen, rect);
            else g.DrawRectangle(pen, rect); // rounded corners approximated
        }
    }

    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

/// <summary>VB.Line: X1/Y1/X2/Y2 in twips relative to the container.
/// The control bounds cover the segment; endpoints are stored as
/// offsets so moving the control moves the line.</summary>
public class VbLine : Control, IVbControl
{
    private int _x1, _y1, _x2, _y2; // twips, container coordinates

    public VbLine()
    {
        SetStyle(ControlStyles.SupportsTransparentBackColor |
                 ControlStyles.OptimizedDoubleBuffer, true);
        base.BackColor = Color.Transparent;
    }

    public int Index { get; set; } = -1;
    public int BorderColor { get; set; }
    public int BorderStyle { get; set; } = 1;
    public int BorderWidth { get; set; } = 1;

    public int X1 { get => _x1; set { _x1 = value; UpdateLineBounds(); } }
    public int Y1 { get => _y1; set { _y1 = value; UpdateLineBounds(); } }
    public int X2 { get => _x2; set { _x2 = value; UpdateLineBounds(); } }
    public int Y2 { get => _y2; set { _y2 = value; UpdateLineBounds(); } }

    private void UpdateLineBounds()
    {
        base.Left = VbConvert.TwipsToPx(Math.Min(_x1, _x2));
        base.Top = VbConvert.TwipsToPx(Math.Min(_y1, _y2));
        base.Width = Math.Max(1, VbConvert.TwipsToPx(Math.Abs(_x2 - _x1)));
        base.Height = Math.Max(1, VbConvert.TwipsToPx(Math.Abs(_y2 - _y1)));
        Invalidate();
    }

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
        if (BorderStyle == 0) return;
        using var pen = new Pen(VbConvert.FromOle(BorderColor),
                                Math.Max(1, BorderWidth));
        if (BorderStyle == 2) pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dash;
        if (BorderStyle == 3) pen.DashStyle = System.Drawing.Drawing2D.DashStyle.Dot;
        e.Graphics.DrawLine(pen,
            VbConvert.TwipsToPx(_x1) - base.Left, VbConvert.TwipsToPx(_y1) - base.Top,
            VbConvert.TwipsToPx(_x2) - base.Left, VbConvert.TwipsToPx(_y2) - base.Top);
    }

    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

/// <summary>
/// DataGrid (VB.DataGrid / MSDataGridLib.DataGrid) over DataGridView,
/// basic: array DataSource (1-D/2-D VB6 arrays, as the interpreter),
/// ADODB Recordset snapshot binding, Row/Col/Text,
/// AddItem/RemoveItem/Clear/Refresh. No Columns collection
/// (documented limit, as phase 3A).
/// </summary>
public class VbDataGrid : DataGridView, IVbControl
{
    public VbDataGrid()
    {
        AllowUserToAddRows = false;
        RowHeadersVisible = false;
    }

    public int Index { get; set; } = -1;
    public string Caption { get; set; } = "";
    public new int Left { get => VbConvert.PxToTwips(base.Left); set => base.Left = VbConvert.TwipsToPx(value); }
    public new int Top { get => VbConvert.PxToTwips(base.Top); set => base.Top = VbConvert.TwipsToPx(value); }
    public new int Width { get => VbConvert.PxToTwips(base.Width); set => base.Width = VbConvert.TwipsToPx(value); }
    public new int Height { get => VbConvert.PxToTwips(base.Height); set => base.Height = VbConvert.TwipsToPx(value); }
    public new int BackColor { get => VbConvert.ToOle(base.BackColor); set => base.BackColor = VbConvert.FromOle(value); }
    public new int ForeColor { get => VbConvert.ToOle(base.ForeColor); set => base.ForeColor = VbConvert.FromOle(value); }
    private int __mousePointer;
    public int MousePointer { get => __mousePointer; set { __mousePointer = value; Cursor = VbConvert.MousePointerToCursor(value); } }

    public int Row
    {
        get => CurrentCell?.RowIndex ?? -1;
        set { if (value >= 0 && value < Rows.Count && Columns.Count > 0)
                  CurrentCell = Rows[value].Cells[Math.Max(0, Col)]; }
    }

    public int Col
    {
        get => CurrentCell?.ColumnIndex ?? -1;
        set { if (value >= 0 && value < Columns.Count && Rows.Count > 0)
                  CurrentCell = Rows[Math.Max(0, Row)].Cells[value]; }
    }

    public new string Text
    {
        get => VB.CStr(CurrentCell?.Value);
        set { if (CurrentCell is not null) CurrentCell.Value = value; }
    }

    /// <summary>VB6 array binding: copies the array into rows/columns
    /// (not a live binding, same as the interpreter).</summary>
    public new object? DataSource
    {
        get => base.DataSource;
        set
        {
            if (value is VB7.Ado.Recordset recordset)
            {
                // Set DataGrid1.DataSource = rs: snapshot binding
                // (copy; grid edits do not write back to the
                // recordset — documented limit).
                base.DataSource = recordset.ToDataTable();
                return;
            }
            if (value is null || value is System.Collections.IList ||
                value is System.ComponentModel.IListSource)
            {
                base.DataSource = value;
                return;
            }
            var rows = VbArrayRows(value);
            base.DataSource = null;
            Rows.Clear();
            Columns.Clear();
            if (rows.Count == 0) return;
            var cols = rows.Max(r => r.Count);
            for (var c = 0; c < cols; c++)
                Columns.Add("Col" + c, "Col" + c);
            foreach (var row in rows)
                Rows.Add(row.Cast<object>().ToArray());
        }
    }

    private static List<List<string>> VbArrayRows(object value)
    {
        // VBArray<T> / VBArray2<T> via their Lower/Upper/indexer shape,
        // so any element type works without generics here.
        var type = value.GetType();
        if (type.Name.StartsWith("VBArray2"))
        {
            var lower1 = (int)type.GetProperty("Lower1")!.GetValue(value)!;
            var upper1 = (int)type.GetProperty("Upper1")!.GetValue(value)!;
            var lower2 = (int)type.GetProperty("Lower2")!.GetValue(value)!;
            var upper2 = (int)type.GetProperty("Upper2")!.GetValue(value)!;
            var indexer = type.GetProperty("Item")!;
            var rows = new List<List<string>>();
            for (var i = lower1; i <= upper1; i++)
            {
                var row = new List<string>();
                for (var j = lower2; j <= upper2; j++)
                    row.Add(VB.CStr(indexer.GetValue(value, new object[] { i, j })));
                rows.Add(row);
            }
            return rows;
        }
        if (type.Name.StartsWith("VBArray"))
        {
            var lower = (int)type.GetProperty("Lower")!.GetValue(value)!;
            var upper = (int)type.GetProperty("Upper")!.GetValue(value)!;
            var indexer = type.GetProperty("Item")!;
            var rows = new List<List<string>>();
            for (var i = lower; i <= upper; i++)
                rows.Add(new List<string>
                    { VB.CStr(indexer.GetValue(value, new object[] { i })) });
            return rows;
        }
        throw new VBRuntimeException(13,
            "DataGrid.DataSource: only VB6 arrays and ADODB Recordset are supported");
    }

    /// <summary>VB6 AddItem: tab-separated row text.</summary>
    public void AddItem(object? item, object? index = null)
    {
        var cells = VB.CStr(item).Split('\t');
        while (Columns.Count < cells.Length)
            Columns.Add("Col" + Columns.Count, "Col" + Columns.Count);
        if (index is null) Rows.Add(cells.Cast<object>().ToArray());
        else Rows.Insert(VB.CLng(index), cells.Cast<object>().ToArray());
    }

    public void RemoveItem(object? index)
    {
        var i = VB.CLng(index);
        if (i < 0 || i >= Rows.Count)
            throw new VBRuntimeException(381, "Invalid property array index");
        Rows.RemoveAt(i);
    }

    public void Clear() => Rows.Clear();
    public new void Refresh() => base.Refresh();
    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);
}

internal static class VbMove
{
    /// <summary>VB6 Move left[, top[, width[, height]]] in twips.</summary>
    public static void Apply(Control control, object?[] args)
    {
        if (args.Length > 0 && args[0] is not null)
            control.Left = VbConvert.TwipsToPx(VB.CLng(args[0]));
        if (args.Length > 1 && args[1] is not null)
            control.Top = VbConvert.TwipsToPx(VB.CLng(args[1]));
        if (args.Length > 2 && args[2] is not null)
            control.Width = VbConvert.TwipsToPx(VB.CLng(args[2]));
        if (args.Length > 3 && args[3] is not null)
            control.Height = VbConvert.TwipsToPx(VB.CLng(args[3]));
    }

    /// <summary>VB6 ZOrder [0=front | 1=back].</summary>
    public static void ZOrder(Control control, object?[] args)
    {
        if (args.Length > 0 && VB.CLng(args[0]) == 1) control.SendToBack();
        else control.BringToFront();
    }
}
