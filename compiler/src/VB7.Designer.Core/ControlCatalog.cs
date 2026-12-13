using VB7.Compiler;
using VB7.Compiler.ActiveX;

namespace VB7.Designer;

// ---------------------------------------------------------------------
// Control catalog (roadmap phase 3B): the palette, per-type property
// descriptors for the Object Inspector, and per-type event lists.
// Pure data + formatting/parsing of VB6 property values; no UI types,
// so the whole designer core is testable headless on Linux.
//
// Only controls/events the phase-3A WinForms codegen maps are offered:
// the designer never creates something vb7c would reject.
// ---------------------------------------------------------------------

/// <summary>How a property value is edited in the Object Inspector.</summary>
public enum PropertyKind
{
    Text,
    Integer,
    Number,
    Boolean,   // VB6 -1/0 with a 'True/'False comment
    Color,     // OLE color: &H00BBGGRR& or &H800000xx& system color
    Enum,      // integer with named choices
    Font,      // BeginProperty Font block; edited via font picker
    Icon,      // .ico file path (form VB7Icon); edited via file picker
    Anchors,   // Top/Bottom/Left/Right flags; expandable +/- row
}

/// <summary>One editable property of a control type.</summary>
public sealed record PropertyDescriptor(
    string Name,
    PropertyKind Kind,
    string[]? Choices = null,
    string? Category = null,
    // .frm storage name when it differs from the inspector name
    // (Dock -> VB7Dock, Anchors -> VB7Anchors, Icon -> VB7Icon).
    string? StorageName = null)
{
    /// <summary>Name as written in the .frm file.</summary>
    public string EffectiveStorageName => StorageName ?? Name;

    /// <summary>Object Inspector category (Delphi/VS-style grouping).
    /// Explicit Category wins; otherwise derived from the name.</summary>
    public string EffectiveCategory =>
        Category ?? ControlCatalog.CategoryFor(Name);

    /// <summary>Display text for an enum choice, e.g. "2 - Dropdown List".</summary>
    public string ChoiceText(int value) =>
        Choices is not null && value >= 0 && value < Choices.Length
            ? $"{value} - {Choices[value]}"
            : value.ToString();
}

/// <summary>One palette entry (Delphi-style grouped component palette).</summary>
public sealed record PaletteItem(
    string TypeName,          // as written in .frm, e.g. "VB.CommandButton"
    string DisplayName,       // palette label, e.g. "CommandButton"
    string Group,             // "Standard" / "Additional" / ".NET" / "Custom"
    string NameBase,          // VB6 default naming base: Command -> Command1
    int DefaultWidth,         // twips
    int DefaultHeight,        // twips
    // Custom .NET control (Custom group): identity for the
    // descriptor lookup; TypeName is VB7Ext.<Assembly>.<FullType>.
    string? AssemblyName = null,
    string? FullTypeName = null,
    string? AssemblyPath = null)
{
    public string ShortType => TypeName[(TypeName.LastIndexOf('.') + 1)..];

    public bool IsCustom => CustomControlType.IsCustom(TypeName);
    public bool IsOcx => CustomControlType.IsOcxPlaceholder(TypeName);

    /// <summary>Palette entry for a custom .NET control type.</summary>
    public static PaletteItem ForCustom(CustomControlInfo info) => new(
        info.FrmTypeName, info.ShortTypeName, ControlCatalog.CustomGroup,
        info.ShortTypeName, 2415, 1215,
        info.AssemblyName, info.FullTypeName, info.AssemblyPath);

    /// <summary>Palette entry for an OCX control. When the type
    /// library is known there is one entry per coclass (real
    /// hosting); the .frm type stays VB7Ocx.<Name> and the model is
    /// matched by coclass name.</summary>
    public static PaletteItem ForOcx(string name) => new(
        CustomControlType.OcxPrefix + name, name,
        ControlCatalog.CustomGroup, name, 2415, 1215);

    public static PaletteItem ForOcx(AxCoClass coclass) =>
        ForOcx(coclass.Name);
}

/// <summary>One event a control can raise, with its VB6 handler signature.</summary>
public sealed record EventDescriptor(
    string Name,
    string Parameters,        // e.g. "KeyAscii As Integer"; "" when none
    bool IsDefault = false);

public static class ControlCatalog
{
    public const string StandardGroup = "Standard";
    public const string AdditionalGroup = "Additional";
    public const string NetGroup = ".NET";
    public const string DialogsGroup = "Dialogs";
    public const string CustomGroup = "Custom";

    /// <summary>Palette contents, grouped. Sizes are VB6-ish defaults
    /// in twips (15 twips = 1px at 96 DPI).</summary>
    public static IReadOnlyList<PaletteItem> Palette { get; } = new[]
    {
        new PaletteItem("VB.Label", "Label", StandardGroup, "Label", 1215, 255),
        new PaletteItem("VB.TextBox", "TextBox", StandardGroup, "Text", 1215, 285),
        new PaletteItem("VB.CommandButton", "CommandButton", StandardGroup, "Command", 1215, 375),
        new PaletteItem("VB.CheckBox", "CheckBox", StandardGroup, "Check", 1215, 255),
        new PaletteItem("VB.OptionButton", "OptionButton", StandardGroup, "Option", 1215, 255),
        new PaletteItem("VB.ComboBox", "ComboBox", StandardGroup, "Combo", 1215, 315),
        new PaletteItem("VB.ListBox", "ListBox", StandardGroup, "List", 1215, 645),
        new PaletteItem("VB.Frame", "Frame", StandardGroup, "Frame", 2415, 1215),
        new PaletteItem("VB.PictureBox", "PictureBox", StandardGroup, "Picture", 1215, 1215),
        new PaletteItem("VB.Timer", "Timer", StandardGroup, "Timer", 480, 480),
        new PaletteItem("VB.HScrollBar", "HScrollBar", StandardGroup, "HScroll", 1215, 255),
        new PaletteItem("VB.VScrollBar", "VScrollBar", StandardGroup, "VScroll", 255, 1215),
        new PaletteItem("VB.Menu", "Menu", AdditionalGroup, "mnu", 0, 0),
        new PaletteItem("MSDataGridLib.DataGrid", "DataGrid", AdditionalGroup, "DataGrid", 3615, 1815),
        new PaletteItem("VB.Shape", "Shape", AdditionalGroup, "Shape", 1215, 1215),
        new PaletteItem("VB.Line", "Line", AdditionalGroup, "Line", 1215, 1215),
        new PaletteItem("VB.Image", "Image", AdditionalGroup, "Image", 1215, 1215),
        // .NET (WinForms) controls, VB7.* designer types: a VB7
        // extension of the .frm format (Begin VB7.TreeView …) that
        // round-trips byte-stable like VB.* blocks. Plain VB6 cannot
        // open these; everything else in the file stays VB6 format.
        new PaletteItem("VB7.TreeView", "TreeView", NetGroup, "TreeView", 2415, 1815),
        new PaletteItem("VB7.ListView", "ListView", NetGroup, "ListView", 3615, 1815),
        new PaletteItem("VB7.TabControl", "TabControl", NetGroup, "TabControl", 3615, 2415),
        new PaletteItem("VB7.TabPage", "TabPage", NetGroup, "TabPage", 0, 0),
        new PaletteItem("VB7.DateTimePicker", "DateTimePicker", NetGroup, "DateTimePicker", 2415, 315),
        new PaletteItem("VB7.NumericUpDown", "NumericUpDown", NetGroup, "NumericUpDown", 1815, 315),
        new PaletteItem("VB7.RichTextBox", "RichTextBox", NetGroup, "RichTextBox", 3615, 1815),
        new PaletteItem("VB7.ProgressBar", "ProgressBar", NetGroup, "ProgressBar", 2415, 315),
        new PaletteItem("VB7.TrackBar", "TrackBar", NetGroup, "TrackBar", 2415, 675),
        new PaletteItem("VB7.MonthCalendar", "MonthCalendar", NetGroup, "MonthCalendar", 3405, 2445),
        new PaletteItem("VB7.SplitContainer", "SplitContainer", NetGroup, "SplitContainer", 3615, 2415),
        new PaletteItem("VB7.ToolStrip", "ToolStrip", NetGroup, "ToolStrip", 3615, 375),
        new PaletteItem("VB7.ToolStripButton", "ToolStripButton", NetGroup, "ToolStripButton", 0, 0),
        new PaletteItem("VB7.StatusStrip", "StatusStrip", NetGroup, "StatusStrip", 3615, 375),
        new PaletteItem("VB7.ToolStripStatusLabel", "StatusLabel", NetGroup, "StatusLabel", 0, 0),
        new PaletteItem("VB7.NotifyIcon", "NotifyIcon", NetGroup, "NotifyIcon", 480, 480),
        // Non-visual common dialogs (component tray).
        new PaletteItem("VB7.OpenFileDialog", "OpenFileDialog", DialogsGroup, "OpenFileDialog", 480, 480),
        new PaletteItem("VB7.SaveFileDialog", "SaveFileDialog", DialogsGroup, "SaveFileDialog", 480, 480),
        new PaletteItem("VB7.FolderBrowserDialog", "FolderBrowserDialog", DialogsGroup, "FolderBrowserDialog", 480, 480),
        new PaletteItem("VB7.ColorDialog", "ColorDialog", DialogsGroup, "ColorDialog", 480, 480),
        new PaletteItem("VB7.FontDialog", "FontDialog", DialogsGroup, "FontDialog", 480, 480),
    };

    /// <summary>Toolbox group display order. Custom comes right
    /// after Standard: controls added through Add Reference must be
    /// visible without scrolling past Additional/.NET/Dialogs
    /// (2026-12-13 user test: added OCX seemed not to appear).</summary>
    public static IReadOnlyList<string> PaletteGroupOrder { get; } =
        new[]
        {
            StandardGroup, CustomGroup, AdditionalGroup, NetGroup,
            DialogsGroup,
        };

    /// <summary>Built-in palette + custom entries, in group display
    /// order (stable within a group).</summary>
    public static IReadOnlyList<PaletteItem> OrderedPaletteItems(
        IReadOnlyList<PaletteItem> customItems) =>
        Palette.Concat(customItems)
            .OrderBy(p =>
            {
                var index = PaletteGroupOrder
                    .Select((g, i) => (g, i))
                    .FirstOrDefault(x => x.g == p.Group).i;
                return PaletteGroupOrder.Contains(p.Group)
                    ? index : PaletteGroupOrder.Count;
            })
            .ToList();

    public static PaletteItem? FindPaletteItem(string typeName) =>
        Palette.FirstOrDefault(p =>
            p.TypeName.Equals(typeName, StringComparison.OrdinalIgnoreCase) ||
            p.ShortType.Equals(typeName, StringComparison.OrdinalIgnoreCase));

    /// <summary>Controls other controls can be dropped into directly.
    /// TabControl/SplitContainer/strips take specific child types
    /// (TabPage / SplitterPanel / strip items), so they are not
    /// generic containers.</summary>
    public static bool IsContainer(FrmControl control) =>
        control.IsForm || control.ShortType is
            "Frame" or "PictureBox" or "TabPage" or "SplitterPanel" ||
        CustomControlType.IsCustom(control.TypeName) ||
        CustomControlType.IsExternalOcxType(control.TypeName);

    /// <summary>Non-visual components: rendered in the component
    /// tray under the form, not on the form surface. Left/Top are
    /// tray coordinates.</summary>
    public static bool IsNonVisual(FrmControl control) =>
        control.ShortType is "NotifyIcon" or "OpenFileDialog" or
            "SaveFileDialog" or "FolderBrowserDialog" or
            "ColorDialog" or "FontDialog";

    /// <summary>ToolStrip/StatusStrip items: nested inside their
    /// strip block, no canvas geometry of their own.</summary>
    public static bool IsStripItem(FrmControl control) =>
        control.ShortType is "ToolStripButton" or "ToolStripStatusLabel";

    /// <summary>Controls with no Left/Top/Width/Height on the canvas.</summary>
    public static bool HasGeometry(FrmControl control) =>
        !control.IsMenu && !IsStripItem(control) &&
        control.ShortType is not ("TabPage" or "SplitterPanel");

    /// <summary>Object Inspector category for a property name
    /// (Delphi/VS grouping: Layout / Appearance / Behavior / Data /
    /// Misc). Unknown names land in Misc.</summary>
    public static string CategoryFor(string name) => name.ToLowerInvariant() switch
    {
        "left" or "top" or "width" or "height" or "x1" or "y1" or
        "x2" or "y2" or "clientwidth" or "clientheight" or
        "tabindex" or "tabstop" or "index" or "dock" or
        "anchors" or "vb7dock" or "vb7anchors" or
        "alignment" or "splitterdistance" or "splitterwidth" or
        "panel1minsize" or "panel2minsize" or "fixedpanel" or
        "orientation" or "updownalign" or "textalign" or "spring"
            => "Layout",
        "caption" or "text" or "backcolor" or "forecolor" or
        "font" or "borderstyle" or "backstyle" or "visible" or
        "fillcolor" or "fillstyle" or "bordercolor" or
        "borderwidth" or "shape" or "appearance" or "view" or
        "gridlines" or "showlines" or "showplusminus" or
        "showrootlines" or "headerstyle" or "tickstyle" or
        "displaystyle" or "gripstyle" or "style" or "format" or
        "customformat" or "showtoday" or "showtodaycircle" or
        "showweeknumbers" or "scrollbars" or "wordwrap" or "icon"
            => "Appearance",
        "enabled" or "locked" or "readonly" or "default" or
        "cancel" or "checked" or "checkonclick" or "checkboxes" or
        "fullrowselect" or "hideselection" or "hottracking" or
        "labeledit" or "scrollable" or "multiselect" or
        "multiline" or "sorted" or "keypreview" or "controlbox" or
        "minbutton" or "maxbutton" or "showintaskbar" or
        "windowstate" or "startupposition" or "issplitterfixed" or
        "sizinggrip" or "showitemtooltips" or "detecturls" or
        "thousandsseparator" or "showcheckbox" or "showupdown" or
        "autosize" or "stretch" or "integralheight" or
        "multiselect_" or "allowaddnew" or "allowdelete" or
        "allowupdate" or "multiselectmode"
            => "Behavior",
        "value" or "min" or "max" or "minimum" or "maximum" or
        "increment" or "decimalplaces" or "smallchange" or
        "largechange" or "tickfrequency" or "step" or
        "marqueeanimationspeed" or "interval" or "selectedindex" or
        "maxselectioncount" or "firstdayofweek" or "indent" or
        "itemheight" or "sorting" or "passwordchar" or
        "maxlength" or "sizemode" or "shortcut" or "title" or
        "filter" or "filename" or "initialdirectory" or
        "selectedpath" or "defaultext" or "description"
            => "Data",
        _ => "Misc",
    };

    // ---- property descriptors ----------------------------------------

    private static PropertyDescriptor T(string n) => new(n, PropertyKind.Text);
    private static PropertyDescriptor I(string n) => new(n, PropertyKind.Integer);
    private static PropertyDescriptor B(string n) => new(n, PropertyKind.Boolean);
    private static PropertyDescriptor C(string n) => new(n, PropertyKind.Color);
    private static PropertyDescriptor E(string n, params string[] choices) =>
        new(n, PropertyKind.Enum, choices);
    private static PropertyDescriptor N(string n) => new(n, PropertyKind.Number);
    private static readonly PropertyDescriptor FontDescriptor =
        new("Font", PropertyKind.Font);

    /// <summary>Dock row (combo: None/Top/Bottom/Left/Right/Fill).
    /// Stored as the VB7 extension line VB7Dock, except strips,
    /// which already stored a plain Dock line before Dock became
    /// a general property — their storage name stays Dock so
    /// existing files keep round-tripping.</summary>
    public static PropertyDescriptor DockDescriptor(string shortType) =>
        new("Dock", PropertyKind.Enum, DockAnchor.DockChoices,
            StorageName: shortType is "ToolStrip" or "StatusStrip"
                ? DockAnchor.LegacyDockStorageName
                : DockAnchor.DockStorageName);

    /// <summary>Anchors row: expandable +/- row in the inspector,
    /// stored as VB7Anchors flags, default Top+Left (no line).</summary>
    public static readonly PropertyDescriptor AnchorsDescriptor =
        new("Anchors", PropertyKind.Anchors,
            StorageName: DockAnchor.AnchorsStorageName);

    /// <summary>True for types that carry Dock/Anchors rows: every
    /// visual control with canvas geometry. Menus, strip items,
    /// TabPage/SplitterPanel (parent layout owns their bounds),
    /// tray components and the form itself do not.</summary>
    public static bool HasDockAnchors(string shortType) =>
        shortType.ToLowerInvariant() is not
            ("form" or "menu" or "timer" or "tabpage" or
             "splitterpanel" or "toolstripbutton" or
             "toolstripstatuslabel" or "notifyicon" or
             "openfiledialog" or "savefiledialog" or
             "folderbrowserdialog" or "colordialog" or "fontdialog");

    private static readonly PropertyDescriptor[] Geometry =
        { I("Left"), I("Top"), I("Width"), I("Height") };

    private static readonly PropertyDescriptor[] Common =
    {
        B("Enabled"), B("Visible"), C("BackColor"), C("ForeColor"),
        I("TabIndex"), B("TabStop"), T("ToolTipText"), T("Tag"),
        I("MousePointer"), I("Index"),
    };

    /// <summary>Inspector rows for a control type (Name is handled
    /// separately by the session; it is not a .frm property).</summary>
    public static IReadOnlyList<PropertyDescriptor> PropertiesFor(string shortType)
    {
        var list = new List<PropertyDescriptor>();
        switch (shortType.ToLowerInvariant())
        {
            case "form":
                list.AddRange(new[]
                {
                    T("Caption"), I("ClientWidth"), I("ClientHeight"),
                    I("Left"), I("Top"), C("BackColor"), C("ForeColor"),
                    E("BorderStyle", "None", "Fixed Single", "Sizable",
                        "Fixed Dialog", "Fixed ToolWindow", "Sizable ToolWindow"),
                    B("ControlBox"), B("MinButton"), B("MaxButton"),
                    B("ShowInTaskbar"), B("KeyPreview"),
                    E("StartUpPosition", "Manual", "CenterOwner",
                        "CenterScreen", "Windows Default"),
                    E("WindowState", "Normal", "Minimized", "Maximized"),
                    new PropertyDescriptor("Icon", PropertyKind.Icon,
                        StorageName: "VB7Icon"),
                    I("ScaleMode"), FontDescriptor, T("Tag"),
                    I("MousePointer"),
                });
                break;
            case "menu":
                list.AddRange(new[]
                {
                    T("Caption"), B("Checked"), B("Enabled"), B("Visible"),
                    I("Shortcut"), I("Index"),
                });
                break;
            case "timer":
                list.AddRange(new[] { I("Left"), I("Top"), I("Interval"), B("Enabled"), I("Index") });
                break;
            case "line":
                list.AddRange(new[]
                {
                    I("X1"), I("Y1"), I("X2"), I("Y2"), C("BorderColor"),
                    I("BorderWidth"), E("BorderStyle", "Transparent", "Solid",
                        "Dash", "Dot", "Dash-Dot", "Dash-Dot-Dot", "Inside Solid"),
                    B("Visible"), I("Index"),
                    DockDescriptor(shortType), AnchorsDescriptor,
                });
                break;
            case "tabpage":
            case "splitterpanel":
                list.AddRange(new[]
                {
                    T("Caption"), C("BackColor"), C("ForeColor"),
                    FontDescriptor, B("Enabled"), B("Visible"),
                    T("ToolTipText"), T("Tag"), I("Index"),
                });
                break;
            case "toolstripbutton":
                list.AddRange(new[]
                {
                    T("Caption"), B("Checked"), B("CheckOnClick"),
                    E("DisplayStyle", "None", "Text", "Image", "ImageAndText"),
                    B("Enabled"), B("Visible"), T("ToolTipText"),
                    T("Tag"), I("Index"),
                });
                break;
            case "toolstripstatuslabel":
                list.AddRange(new[]
                {
                    T("Caption"), B("Spring"),
                    E("DisplayStyle", "None", "Text", "Image", "ImageAndText"),
                    B("Enabled"), B("Visible"), T("ToolTipText"),
                    T("Tag"), I("Index"),
                });
                break;
            case "notifyicon":
                list.AddRange(new[]
                {
                    I("Left"), I("Top"), T("Caption"), B("Visible"),
                    T("Tag"), I("Index"),
                });
                break;
            case "openfiledialog":
            case "savefiledialog":
                list.AddRange(new[]
                {
                    I("Left"), I("Top"), T("Title"), T("Filter"),
                    T("FileName"), T("InitialDirectory"), T("DefaultExt"),
                    B("CheckFileExists"), B("CheckPathExists"),
                    B("RestoreDirectory"), B("Multiselect"),
                    B("OverwritePrompt"), I("Index"),
                });
                break;
            case "folderbrowserdialog":
                list.AddRange(new[]
                {
                    I("Left"), I("Top"), T("Description"),
                    T("SelectedPath"), B("ShowNewFolderButton"), I("Index"),
                });
                break;
            case "colordialog":
                list.AddRange(new[]
                {
                    I("Left"), I("Top"), C("Color"), B("FullOpen"),
                    B("AllowFullOpen"), B("AnyColor"), B("SolidColorOnly"),
                    I("Index"),
                });
                break;
            case "fontdialog":
                list.AddRange(new[]
                {
                    I("Left"), I("Top"), B("ShowColor"), B("ShowEffects"),
                    B("ShowApply"), B("ShowHelp"), I("MinSize"),
                    I("MaxSize"), I("Index"),
                });
                break;
            default:
                list.AddRange(Geometry);
                // Dock/Anchors on every visual control (Layout
                // category, right after the geometry rows).
                list.Add(DockDescriptor(shortType));
                list.Add(AnchorsDescriptor);
                switch (shortType.ToLowerInvariant())
                {
                    case "label":
                        list.AddRange(new[]
                        {
                            T("Caption"),
                            E("Alignment", "Left Justify", "Right Justify", "Center"),
                            E("BackStyle", "Transparent", "Opaque"),
                            B("AutoSize"), B("WordWrap"),
                            E("BorderStyle", "None", "Fixed Single"),
                        });
                        break;
                    case "textbox":
                        list.AddRange(new[]
                        {
                            T("Text"), B("MultiLine"), B("Locked"),
                            T("PasswordChar"), I("MaxLength"),
                            E("Alignment", "Left Justify", "Right Justify", "Center"),
                            E("ScrollBars", "None", "Horizontal", "Vertical", "Both"),
                            E("BorderStyle", "None", "Fixed Single"),
                        });
                        break;
                    case "commandbutton":
                        list.AddRange(new[]
                        {
                            T("Caption"), B("Default"), B("Cancel"),
                            E("Style", "Standard", "Graphical"),
                        });
                        break;
                    case "checkbox":
                        list.AddRange(new[]
                        {
                            T("Caption"),
                            E("Value", "Unchecked", "Checked", "Grayed"),
                            E("Alignment", "Left Justify", "Right Justify"),
                            E("Style", "Standard", "Graphical"),
                        });
                        break;
                    case "optionbutton":
                        list.AddRange(new[]
                        {
                            T("Caption"), B("Value"),
                            E("Alignment", "Left Justify", "Right Justify"),
                            E("Style", "Standard", "Graphical"),
                        });
                        break;
                    case "combobox":
                        list.AddRange(new[]
                        {
                            T("Text"),
                            E("Style", "Dropdown Combo", "Simple Combo", "Dropdown List"),
                            B("Locked"), B("Sorted"),
                        });
                        break;
                    case "listbox":
                        list.AddRange(new[]
                        {
                            E("MultiSelect", "None", "Simple", "Extended"),
                            B("Sorted"), B("IntegralHeight"),
                            E("Style", "Standard", "Checkbox"),
                        });
                        break;
                    case "frame":
                        list.AddRange(new[]
                        {
                            T("Caption"),
                            E("BorderStyle", "None", "Fixed Single"),
                        });
                        break;
                    case "picturebox":
                        list.AddRange(new[]
                        {
                            B("AutoSize"), B("AutoRedraw"),
                            E("BorderStyle", "None", "Fixed Single"),
                            E("ScaleMode", "User", "Twips", "Point", "Pixel",
                                "Character", "Inch", "Millimeter", "Centimeter"),
                            C("FillColor"),
                            E("FillStyle", "Solid", "Transparent", "Horizontal Line",
                                "Vertical Line", "Upward Diagonal", "Downward Diagonal",
                                "Cross", "Diagonal Cross"),
                        });
                        break;
                    case "image":
                        list.AddRange(new[]
                        {
                            B("Stretch"),
                            E("BorderStyle", "None", "Fixed Single"),
                        });
                        break;
                    case "shape":
                        list.AddRange(new[]
                        {
                            E("Shape", "Rectangle", "Square", "Oval", "Circle",
                                "Rounded Rectangle", "Rounded Square"),
                            C("FillColor"), C("BorderColor"),
                            E("FillStyle", "Solid", "Transparent", "Horizontal Line",
                                "Vertical Line", "Upward Diagonal", "Downward Diagonal",
                                "Cross", "Diagonal Cross"),
                            E("BackStyle", "Transparent", "Opaque"),
                            I("BorderWidth"),
                        });
                        break;
                    case "hscrollbar":
                    case "vscrollbar":
                        list.AddRange(new[]
                        {
                            I("Min"), I("Max"), I("Value"),
                            I("SmallChange"), I("LargeChange"),
                        });
                        break;
                    case "datagrid":
                        list.AddRange(new[] { T("Caption") });
                        break;
                    case "treeview":
                        list.AddRange(new[]
                        {
                            B("CheckBoxes"), B("FullRowSelect"),
                            B("HideSelection"), B("HotTracking"),
                            B("LabelEdit"), B("Scrollable"), B("ShowLines"),
                            B("ShowPlusMinus"), B("ShowRootLines"),
                            B("Sorted"), I("Indent"), I("ItemHeight"),
                            E("BorderStyle", "None", "FixedSingle", "Fixed3D"),
                        });
                        break;
                    case "listview":
                        list.AddRange(new[]
                        {
                            E("View", "LargeIcon", "Details", "SmallIcon",
                                "List", "Tile"),
                            B("CheckBoxes"), B("FullRowSelect"),
                            B("GridLines"), B("HideSelection"),
                            B("LabelEdit"), B("MultiSelect"),
                            E("Sorting", "None", "Ascending", "Descending"),
                            E("HeaderStyle", "None", "Nonclickable", "Clickable"),
                            E("BorderStyle", "None", "FixedSingle", "Fixed3D"),
                        });
                        break;
                    case "tabcontrol":
                        list.AddRange(new[]
                        {
                            E("Alignment", "Top", "Bottom", "Left", "Right"),
                            E("Appearance", "Normal", "Buttons", "FlatButtons"),
                            B("Multiline"), I("SelectedIndex"),
                            E("SizeMode", "Normal", "FillToRight", "Fixed"),
                        });
                        break;
                    case "datetimepicker":
                        list.AddRange(new[]
                        {
                            E("Format", "Long", "Short", "Time", "Custom"),
                            T("CustomFormat"), B("ShowCheckBox"),
                            B("ShowUpDown"), B("Checked"),
                        });
                        break;
                    case "numericupdown":
                        list.AddRange(new[]
                        {
                            N("Value"), N("Minimum"), N("Maximum"),
                            N("Increment"), I("DecimalPlaces"),
                            B("ThousandsSeparator"), B("ReadOnly"),
                            E("UpDownAlign", "Right", "Left"),
                            E("TextAlign", "Left", "Right", "Center"),
                        });
                        break;
                    case "richtextbox":
                        list.AddRange(new[]
                        {
                            T("Text"), B("MultiLine"), B("ReadOnly"),
                            B("WordWrap"), B("DetectUrls"), I("MaxLength"),
                            E("ScrollBars", "None", "Horizontal", "Vertical",
                                "Both", "ForcedHorizontal", "ForcedVertical",
                                "ForcedBoth"),
                            E("BorderStyle", "None", "FixedSingle", "Fixed3D"),
                        });
                        break;
                    case "progressbar":
                        list.AddRange(new[]
                        {
                            I("Min"), I("Max"), I("Value"), I("Step"),
                            E("Style", "Blocks", "Continuous", "Marquee"),
                            I("MarqueeAnimationSpeed"),
                        });
                        break;
                    case "trackbar":
                        list.AddRange(new[]
                        {
                            I("Min"), I("Max"), I("Value"),
                            I("SmallChange"), I("LargeChange"),
                            I("TickFrequency"),
                            E("TickStyle", "None", "TopLeft", "BottomRight", "Both"),
                            E("Orientation", "Horizontal", "Vertical"),
                        });
                        break;
                    case "monthcalendar":
                        list.AddRange(new[]
                        {
                            I("MaxSelectionCount"), B("ShowToday"),
                            B("ShowTodayCircle"), B("ShowWeekNumbers"),
                            E("FirstDayOfWeek", "Default", "Monday", "Tuesday",
                                "Wednesday", "Thursday", "Friday", "Saturday",
                                "Sunday"),
                        });
                        break;
                    case "splitcontainer":
                        list.AddRange(new[]
                        {
                            E("Orientation", "Vertical", "Horizontal"),
                            I("SplitterDistance"), I("SplitterWidth"),
                            E("FixedPanel", "None", "Panel1", "Panel2"),
                            B("IsSplitterFixed"),
                            I("Panel1MinSize"), I("Panel2MinSize"),
                            E("BorderStyle", "None", "FixedSingle", "Fixed3D"),
                        });
                        break;
                    case "toolstrip":
                        // Dock row comes from the common Dock/
                        // Anchors pair above (storage stays the
                        // legacy plain Dock line for strips).
                        list.AddRange(new[]
                        {
                            E("GripStyle", "Hidden", "Visible"),
                            B("ShowItemToolTips"),
                        });
                        break;
                    case "statusstrip":
                        list.AddRange(new[]
                        {
                            B("SizingGrip"), B("ShowItemToolTips"),
                        });
                        break;
                }
                if (shortType.ToLowerInvariant() is not
                    ("shape" or "line" or "image" or "progressbar" or
                     "trackbar" or "splitcontainer"))
                    list.Add(FontDescriptor);
                list.AddRange(Common);
                break;
        }
        // De-duplicate while keeping order (e.g. Caption before Common).
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        return list.Where(p => seen.Add(p.Name)).ToList();
    }

    public static PropertyDescriptor? FindProperty(string shortType, string name) =>
        PropertiesFor(shortType).FirstOrDefault(p =>
            p.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    // ---- OCX inspector rows from the type-library model ---------------

    /// <summary>Object Inspector rows for an OCX control whose type
    /// library is known: extender geometry/Dock/Anchors plus every
    /// writable non-indexed property of the default interface, typed
    /// by VARTYPE (OLE_COLOR -> color row, IFontDisp -> font row).
    /// Indexed properties (TextMatrix) are code-only, as in VB6.</summary>
    public static IReadOnlyList<PropertyDescriptor> OcxPropertiesFor(
        AxCoClass coclass)
    {
        var list = new List<PropertyDescriptor>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Add(PropertyDescriptor descriptor)
        {
            if (seen.Add(descriptor.Name)) list.Add(descriptor);
        }
        if (coclass.FindProperty("Caption") is not null)
            Add(T("Caption"));
        foreach (var geometry in Geometry) Add(geometry);
        Add(DockDescriptor(coclass.Name));
        Add(AnchorsDescriptor);
        foreach (var property in coclass.Props)
        {
            if (property.Hidden || property.IsIndexed ||
                !(property.CanPut || property.CanPutRef))
                continue;
            if (OcxPropertyKind(property) is { } kind)
                Add(new PropertyDescriptor(property.Name, kind,
                    Category: "OCX"));
        }
        // Common extender surface, when the OCX does not declare it.
        foreach (var common in new[]
                 {
                     B("Enabled"), B("Visible"), C("BackColor"),
                     C("ForeColor"), I("TabIndex"), B("TabStop"),
                     T("ToolTipText"), T("Tag"), I("Index"),
                 })
            Add(common);
        return list;
    }

    private static PropertyKind? OcxPropertyKind(AxProperty property)
    {
        if (property.Type.IsColor) return PropertyKind.Color;
        if (property.Type.IsFont) return PropertyKind.Font;
        if (property.Type.IsPicture) return null; // opaque .frx
        return property.Type.Kind switch
        {
            AxVarType.String => PropertyKind.Text,
            AxVarType.Boolean => PropertyKind.Boolean,
            AxVarType.Short or AxVarType.Long or AxVarType.Byte or
            AxVarType.UInt16 or AxVarType.UInt32 or AxVarType.Int or
            AxVarType.UInt or AxVarType.Error => PropertyKind.Integer,
            AxVarType.Single or AxVarType.Double or
            AxVarType.Currency or AxVarType.Decimal =>
                PropertyKind.Number,
            AxVarType.Date => PropertyKind.Text,
            _ => null, // dispatch/variant/array: not inspector-editable
        };
    }

    /// <summary>Events-tab rows for an OCX control: the type
    /// library's events with their VB6 handler signatures (stub
    /// generation uses these), plus the common host events the OCX
    /// does not declare.</summary>
    public static IReadOnlyList<EventDescriptor> OcxEventsFor(
        AxCoClass coclass)
    {
        var list = coclass.Evts
            .Select(e => new EventDescriptor(e.Name, e.VbSignature,
                e.IsDefault ||
                (coclass.DefaultEvent?.Name == e.Name &&
                 !coclass.Evts.Any(x => x.IsDefault))))
            .ToList();
        foreach (var common in new[]
                 {
                     Ev("GotFocus"), Ev("LostFocus"), Ev("Resize"),
                 })
            if (!list.Any(e => e.Name.Equals(common.Name,
                    StringComparison.OrdinalIgnoreCase)))
                list.Add(common);
        return list;
    }

    // ---- events --------------------------------------------------------

    private const string MouseParams =
        "Button As Integer, Shift As Integer, X As Single, Y As Single";
    private const string KeyParams = "KeyCode As Integer, Shift As Integer";

    private static EventDescriptor Ev(string name, string parameters = "",
        bool isDefault = false) => new(name, parameters, isDefault);

    private static readonly EventDescriptor[] MouseKeyEvents =
    {
        Ev("Click"), Ev("DblClick"),
        Ev("MouseDown", MouseParams), Ev("MouseUp", MouseParams),
        Ev("MouseMove", MouseParams),
        Ev("KeyDown", KeyParams), Ev("KeyUp", KeyParams),
        Ev("KeyPress", "KeyAscii As Integer"),
        Ev("GotFocus"), Ev("LostFocus"),
    };

    /// <summary>Events offered in the inspector's Events tab. Only
    /// events the WinForms codegen wires are listed.</summary>
    public static IReadOnlyList<EventDescriptor> EventsFor(string shortType)
    {
        EventDescriptor[] WithDefault(string defaultEvent,
            IEnumerable<EventDescriptor> rest) =>
            rest.Select(e => e.Name == defaultEvent
                ? e with { IsDefault = true } : e).ToArray();

        return shortType.ToLowerInvariant() switch
        {
            "form" => new[]
            {
                Ev("Load", "", true), Ev("Initialize"), Ev("Activate"),
                Ev("Deactivate"), Ev("Resize"), Ev("Paint"),
                Ev("QueryUnload", "Cancel As Integer, UnloadMode As Integer"),
                Ev("Unload", "Cancel As Integer"), Ev("Terminate"),
                Ev("Click"), Ev("DblClick"),
                Ev("KeyDown", KeyParams), Ev("KeyUp", KeyParams),
                Ev("KeyPress", "KeyAscii As Integer"),
                Ev("MouseDown", MouseParams), Ev("MouseUp", MouseParams),
                Ev("MouseMove", MouseParams),
            },
            "menu" => new[] { Ev("Click", "", true) },
            "timer" => new[] { Ev("Timer", "", true) },
            "textbox" => WithDefault("Change",
                new[] { Ev("Change") }.Concat(MouseKeyEvents)),
            "combobox" => WithDefault("Change",
                new[] { Ev("Change"), Ev("DropDown") }.Concat(MouseKeyEvents)),
            "label" => WithDefault("Click",
                new[] { Ev("Change") }.Concat(MouseKeyEvents)),
            "checkbox" or "optionbutton" => WithDefault("Click",
                new[] { Ev("Change") }.Concat(MouseKeyEvents)),
            "hscrollbar" or "vscrollbar" => new[]
            {
                Ev("Change", "", true), Ev("Scroll"),
                Ev("GotFocus"), Ev("LostFocus"),
                Ev("KeyDown", KeyParams), Ev("KeyUp", KeyParams),
            },
            "picturebox" => WithDefault("Click",
                MouseKeyEvents.Concat(new[] { Ev("Resize"), Ev("Paint") })),
            "shape" or "line" or "image" => new[] { Ev("Click", "", true), Ev("DblClick") },
            // .NET controls: handler names are the WinForms event
            // names (TreeView1_AfterSelect), wired pass-through.
            "treeview" => new[]
            {
                Ev("AfterSelect", "", true), Ev("AfterCheck"),
                Ev("BeforeSelect"), Ev("BeforeCheck"),
                Ev("NodeMouseClick"), Ev("NodeMouseDoubleClick"),
                Ev("Click"), Ev("DblClick"),
                Ev("KeyDown", KeyParams), Ev("KeyUp", KeyParams),
                Ev("GotFocus"), Ev("LostFocus"),
            },
            "listview" => new[]
            {
                Ev("SelectedIndexChanged", "", true), Ev("ItemCheck"),
                Ev("ItemChecked"), Ev("ColumnClick"), Ev("ItemActivate"),
                Ev("Click"), Ev("DblClick"),
                Ev("KeyDown", KeyParams), Ev("KeyUp", KeyParams),
                Ev("GotFocus"), Ev("LostFocus"),
            },
            "tabcontrol" => new[]
            {
                Ev("SelectedIndexChanged", "", true), Ev("Selected"),
                Ev("Deselecting"), Ev("Click"), Ev("DblClick"),
                Ev("KeyDown", KeyParams), Ev("GotFocus"), Ev("LostFocus"),
            },
            "tabpage" or "splitterpanel" => WithDefault("Click", MouseKeyEvents),
            "datetimepicker" => new[]
            {
                Ev("ValueChanged", "", true), Ev("CloseUp"), Ev("DropDown"),
                Ev("GotFocus"), Ev("LostFocus"),
                Ev("KeyDown", KeyParams), Ev("KeyUp", KeyParams),
            },
            "numericupdown" => new[]
            {
                Ev("ValueChanged", "", true), Ev("Click"),
                Ev("GotFocus"), Ev("LostFocus"),
                Ev("KeyDown", KeyParams), Ev("KeyUp", KeyParams),
                Ev("KeyPress", "KeyAscii As Integer"),
            },
            "richtextbox" => WithDefault("Change",
                new[] { Ev("Change"), Ev("SelectionChanged"),
                        Ev("LinkClicked") }.Concat(MouseKeyEvents)),
            "progressbar" => new[] { Ev("Click", "", true), Ev("DblClick") },
            "trackbar" => new[]
            {
                Ev("Scroll", "", true), Ev("ValueChanged"),
                Ev("GotFocus"), Ev("LostFocus"),
                Ev("KeyDown", KeyParams), Ev("KeyUp", KeyParams),
            },
            "monthcalendar" => new[]
            {
                Ev("DateSelected", "", true), Ev("DateChanged"),
                Ev("GotFocus"), Ev("LostFocus"),
            },
            "splitcontainer" => new[]
            {
                Ev("SplitterMoved", "", true), Ev("SplitterMoving"),
                Ev("Click"), Ev("Resize"),
            },
            "toolstrip" or "statusstrip" => new[]
            {
                Ev("ItemClicked", "", true), Ev("Click"), Ev("DblClick"),
            },
            "toolstripbutton" or "toolstripstatuslabel" => new[]
            {
                Ev("Click", "", true), Ev("CheckedChanged"),
                Ev("MouseDown"), Ev("MouseUp"),
            },
            "notifyicon" => new[]
            {
                Ev("Click", "", true), Ev("DblClick"),
                Ev("BalloonTipClicked"), Ev("BalloonTipClosed"),
                Ev("MouseClick"), Ev("MouseDoubleClick"),
            },
            "openfiledialog" or "savefiledialog" or
            "folderbrowserdialog" or "colordialog" or "fontdialog" =>
                new[] { Ev("HelpRequest", "", true) },
            _ => WithDefault("Click", MouseKeyEvents),
        };
    }

    // ---- VB6 value formatting / parsing -------------------------------

    /// <summary>VB6 named colors accepted in the inspector.</summary>
    public static readonly IReadOnlyDictionary<string, int> NamedColors =
        new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            ["vbBlack"] = 0x000000, ["vbRed"] = 0x0000FF,
            ["vbGreen"] = 0x00FF00, ["vbYellow"] = 0x00FFFF,
            ["vbBlue"] = 0xFF0000, ["vbMagenta"] = 0xFF00FF,
            ["vbCyan"] = 0xFFFF00, ["vbWhite"] = 0xFFFFFF,
            ["vbScrollBars"] = unchecked((int)0x80000000),
            ["vbDesktop"] = unchecked((int)0x80000001),
            ["vbActiveTitleBar"] = unchecked((int)0x80000002),
            ["vbInactiveTitleBar"] = unchecked((int)0x80000003),
            ["vbMenuBar"] = unchecked((int)0x80000004),
            ["vbWindowBackground"] = unchecked((int)0x80000005),
            ["vbWindowFrame"] = unchecked((int)0x80000006),
            ["vbMenuText"] = unchecked((int)0x80000007),
            ["vbWindowText"] = unchecked((int)0x80000008),
            ["vbButtonFace"] = unchecked((int)0x8000000F),
            ["vbButtonShadow"] = unchecked((int)0x80000010),
            ["vbGrayText"] = unchecked((int)0x80000011),
            ["vbButtonText"] = unchecked((int)0x80000012),
            ["vbHighlight"] = unchecked((int)0x8000000D),
            ["vbHighlightText"] = unchecked((int)0x8000000E),
        };

    /// <summary>OLE color integer -> .frm source text (&amp;H00BBGGRR&amp;).</summary>
    public static string FormatColor(int ole) =>
        "&H" + unchecked((uint)ole).ToString("X8") + "&";

    /// <summary>Inspector display text for a stored property value.</summary>
    public static string FormatValue(PropertyDescriptor descriptor, FrmValue? value)
    {
        if (value is null) return "";
        return descriptor.Kind switch
        {
            PropertyKind.Boolean when value is FrmValue.Number n =>
                n.Value != 0 ? "True" : "False",
            PropertyKind.Color when value is FrmValue.Number n =>
                FormatColor((int)n.Value),
            PropertyKind.Enum when value is FrmValue.Number n =>
                descriptor.ChoiceText((int)n.Value),
            PropertyKind.Anchors when value is FrmValue.Number n =>
                DockAnchor.AnchorsSummary((VbAnchors)((int)n.Value & 0xF)),
            _ => value switch
            {
                FrmValue.String s => s.Value,
                FrmValue.Number n => n.SourceText,
                FrmValue.FrxReference f => $"\"{f.File}\":{f.Offset}",
                FrmValue.Raw r => r.Text,
                _ => "",
            },
        };
    }

    /// <summary>
    /// Parse inspector text into a .frm value, in VB6 formats:
    /// booleans True/False/-1/0, colors &amp;H…&amp; / #RRGGBB / vbRed /
    /// decimal OLE, enums by number or choice text, numbers, strings.
    /// Throws FormatException with a user-readable message.
    /// </summary>
    public static FrmValue ParseValue(PropertyDescriptor descriptor, string text)
    {
        text = text.Trim();
        switch (descriptor.Kind)
        {
            case PropertyKind.Text:
            case PropertyKind.Icon:
                // Accept an optionally quoted string.
                if (text.Length >= 2 && text[0] == '"' && text[^1] == '"')
                    text = text[1..^1].Replace("\"\"", "\"");
                return new FrmValue.String(text);
            case PropertyKind.Boolean:
                if (text.Equals("True", StringComparison.OrdinalIgnoreCase) ||
                    text == "-1" || text == "1")
                    return FrmValue.Number.OfBool(true);
                if (text.Equals("False", StringComparison.OrdinalIgnoreCase) ||
                    text == "0")
                    return FrmValue.Number.OfBool(false);
                throw new FormatException(
                    $"{descriptor.Name}: expected True or False, got '{text}'");
            case PropertyKind.Color:
                return new FrmValue.Number(ParseColor(text, descriptor.Name),
                    FormatColor(ParseColor(text, descriptor.Name)));
            case PropertyKind.Enum:
            {
                // "2", "2 - Dropdown List", or "Dropdown List".
                var head = text.Split('-')[0].Trim();
                if (int.TryParse(head, out var byNumber))
                    return FrmValue.Number.Of(byNumber);
                if (descriptor.Choices is not null)
                    for (var i = 0; i < descriptor.Choices.Length; i++)
                        if (descriptor.Choices[i].Equals(text,
                                StringComparison.OrdinalIgnoreCase))
                            return FrmValue.Number.Of(i);
                throw new FormatException(
                    $"{descriptor.Name}: '{text}' is not a valid choice");
            }
            case PropertyKind.Anchors:
                return FrmValue.Number.Of(
                    (int)DockAnchor.ParseAnchors(text));
            case PropertyKind.Integer:
                if (TryParseVbNumber(text, out var integer) &&
                    integer == Math.Truncate(integer))
                    return FrmValue.Number.Of(integer);
                throw new FormatException(
                    $"{descriptor.Name}: expected an integer, got '{text}'");
            default: // Number
                if (TryParseVbNumber(text, out var number))
                    return FrmValue.Number.Of(number);
                throw new FormatException(
                    $"{descriptor.Name}: expected a number, got '{text}'");
        }
    }

    /// <summary>Parse an OLE color in any inspector-accepted form.</summary>
    public static int ParseColor(string text, string propertyName = "Color")
    {
        text = text.Trim();
        if (NamedColors.TryGetValue(text, out var named)) return named;
        if (text.StartsWith('#') && text.Length == 7 &&
            int.TryParse(text[1..], System.Globalization.NumberStyles.HexNumber,
                null, out var rgb))
        {
            // #RRGGBB (web order) -> OLE &H00BBGGRR.
            var r = (rgb >> 16) & 0xFF;
            var g = (rgb >> 8) & 0xFF;
            var b = rgb & 0xFF;
            return r | (g << 8) | (b << 16);
        }
        if (TryParseVbNumber(text, out var value))
            return unchecked((int)value);
        throw new FormatException(
            $"{propertyName}: expected a color (&H00BBGGRR&, #RRGGBB, vbRed…), got '{text}'");
    }

    /// <summary>VB6 numeric literal: decimal, &amp;H hex, &amp;O octal,
    /// optional trailing &amp; (Long marker).</summary>
    public static bool TryParseVbNumber(string text, out double value)
    {
        value = 0;
        var body = text.Trim();
        if (body.EndsWith('&') && body.Length > 2) body = body[..^1];
        var negative = body.StartsWith('-');
        var unsigned = negative ? body[1..] : body;
        if (unsigned.StartsWith("&H", StringComparison.OrdinalIgnoreCase))
        {
            if (!uint.TryParse(unsigned[2..],
                    System.Globalization.NumberStyles.HexNumber, null, out var u))
                return false;
            value = negative ? -unchecked((int)u) : unchecked((int)u);
            return true;
        }
        if (unsigned.StartsWith("&O", StringComparison.OrdinalIgnoreCase))
        {
            var result = 0;
            foreach (var digit in unsigned[2..])
            {
                if (digit is < '0' or > '7') return false;
                result = result * 8 + (digit - '0');
            }
            value = negative ? -result : result;
            return true;
        }
        return double.TryParse(body,
            System.Globalization.NumberStyles.Float,
            System.Globalization.CultureInfo.InvariantCulture, out value);
    }
}
