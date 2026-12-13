using System.Globalization;
using System.Text;
using VB7.Compiler.ActiveX;

namespace VB7.Compiler;

// ---------------------------------------------------------------------
// .frm -> WinForms code generation (roadmap phase 3A, design doc §5).
//
// Mapping summary (VB6 -> generated field type in VB7.WinForms):
//   Form -> VbForm base class      Label -> VbLabel
//   TextBox -> VbTextBox           CommandButton -> VbButton
//   CheckBox -> VbCheckBox         OptionButton -> VbOptionButton
//   ComboBox -> VbComboBox         ListBox -> VbListBox
//   Frame -> VbFrame (GroupBox)    PictureBox -> VbPictureBox
//   Image -> VbImage               Timer -> VbTimer
//   HScrollBar/VScrollBar          Menu -> VbMenuItem + MenuStrip
//   DataGrid -> VbDataGrid         Shape -> VbShape, Line -> VbLine
//
// VB6 property names (Caption, Value, ListIndex, AddItem, twips
// Left/Top/Width/Height, OLE BackColor/ForeColor) are wrapper members
// in VB7.WinForms, so InitializeComponent assigns the exact .frm
// values and user code compiles unchanged. Properties with no
// WinForms equivalent become a comment in the generated code (never
// silently dropped, never a hard error for real-world .frm files);
// unknown control TYPES are a compile error.
//
// OCX controls (real ActiveX hosting, 2026-12-13): when the project
// supplies the control's type-library model (CompileOptions.
// ActiveXTypeLibraries, read on Windows by AxTypeLibReader), the
// field type is the generated Ax<Name> wrapper (AxWrapperGenerator,
// appended to the generated C#) over VB7.WinForms.VbAxHost, .frm
// properties assign through the typed facade, .frx OleObjectBlob
// loads into the control, and OCX events wire to the typed wrapper
// events. Without a model (missing reference/file, non-Windows
// build) the control falls back to VbOcxPlaceholder with a compile
// warning — never silently.
// ---------------------------------------------------------------------

public sealed partial class CodeGen
{
    // ActiveX models + .frx blobs, set by the compiler before
    // Generate() (kept out of CodeGenOptions so the headless
    // phase-2 path is untouched).
    private IReadOnlyList<AxTypeLibrary> _activeXLibraries =
        Array.Empty<AxTypeLibrary>();
    private IReadOnlyDictionary<string, byte[]> _frxBlobs =
        new Dictionary<string, byte[]>();
    private readonly List<string> _activeXWarnings = new();

    /// <summary>Made-exe architecture decision from the hosted OCX
    /// libraries; computed by GenActiveXWrappers during Generate().
    /// Default win-x64 when no OCX is hosted.</summary>
    internal AxBitnessDecision ActiveXDecision { get; private set; } =
        AxBitnessDecision.Default64;

    internal IReadOnlyList<string> ActiveXWarnings => _activeXWarnings;

    internal void SetActiveX(
        IReadOnlyList<AxTypeLibrary>? libraries,
        IReadOnlyDictionary<string, byte[]>? frxBlobs)
    {
        _activeXLibraries = libraries ?? Array.Empty<AxTypeLibrary>();
        _frxBlobs = frxBlobs ?? new Dictionary<string, byte[]>();
    }

    /// <summary>Type-library model for an OCX control, or null when
    /// the project did not supply one (placeholder fallback).</summary>
    private (AxTypeLibrary Library, AxCoClass CoClass)? OcxModelFor(
        FrmControl control) =>
        IsOcx(control)
            ? AxModelLookup.Find(_activeXLibraries, control.TypeName)
            : null;

    private (AxTypeLibrary Library, AxCoClass CoClass)? OcxModelForType(
        string controlType) =>
        AxModelLookup.Find(_activeXLibraries, controlType);

    /// <summary>True when any module declares/creates this coclass
    /// by qualified or bare name (Dim x As Lib.Class / New Lib.Class).</summary>
    private bool CodeReferencesCoClass(
        AxTypeLibrary library, AxCoClass coclass)
    {
        bool Matches(string? typeName) => typeName is not null &&
            (typeName.Equals(library.Name + "." + coclass.Name,
                 StringComparison.OrdinalIgnoreCase) ||
             typeName.Equals(coclass.Name,
                 StringComparison.OrdinalIgnoreCase));
        bool BodyHas(IEnumerable<Stmt> body)
        {
            foreach (var stmt in body)
            {
                var hit = stmt switch
                {
                    DimStmt dim => dim.Decls.Any(
                        d => Matches(d.Type.Name)),
                    IfStmt i => i.Branches.Any(
                        b => BodyHas(b.Body)) ||
                        (i.Else is not null && BodyHas(i.Else)),
                    ForStmt f => BodyHas(f.Body),
                    DoStmt d => BodyHas(d.Body),
                    WhileStmt w => BodyHas(w.Body),
                    WithStmt w => BodyHas(w.Body),
                    SelectStmt sel => sel.Cases.Any(
                        c => BodyHas(c.Body)),
                    _ => false,
                };
                if (hit) return true;
            }
            return false;
        }
        foreach (var module in _modules)
        {
            if (module.Fields.Any(v => Matches(v.Type.Name)) ||
                module.Consts.Any(c => Matches(c.Type?.Name)))
                return true;
            foreach (var proc in module.Procs)
                if (Matches(proc.ReturnType.Name) ||
                    proc.Params.Any(pa => Matches(pa.Type.Name)) ||
                    BodyHas(proc.Body))
                    return true;
        }
        return false;
    }

    /// <summary>Custom-control descriptor by .frm type name, for
    /// CodeGen member-type inference.</summary>
    internal CustomControlInfo? CustomInfoForType(string controlType)
    {
        if (!CustomControlType.TryParse(controlType,
                out var assembly, out var fullType))
            return null;
        var infos = _options.CustomControls ??
                    Array.Empty<CustomControlInfo>();
        return infos.FirstOrDefault(i =>
                   i.AssemblyName.Equals(assembly,
                       StringComparison.OrdinalIgnoreCase) &&
                   i.FullTypeName.Equals(fullType,
                       StringComparison.OrdinalIgnoreCase))
               ?? infos.FirstOrDefault(i =>
                   i.FullTypeName.Equals(fullType,
                       StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>OCX constant (module/interface/enum member) by bare
    /// name: generated C# reference, or null. VB6 exposes typelib
    /// constants unqualified.</summary>
    internal string? OcxConstantCode(string name)
    {
        foreach (var library in _activeXLibraries)
            if (library.AllConstants.Any(c => c.Name.Equals(name,
                    StringComparison.OrdinalIgnoreCase)))
                return AxWrapperGenerator.ConstantClassNameFor(library) +
                       "." + AxWrapperGenerator.SanitizeIdentifier(
                           library.AllConstants.First(c =>
                               c.Name.Equals(name,
                                   StringComparison.OrdinalIgnoreCase))
                               .Name);
        return null;
    }

    /// <summary>Qualified OCX name Lib.Constant / Lib.Enum.Member /
    /// Enum.Member as generated C#, or null.</summary>
    internal string? OcxQualifiedCode(string qualifier, string member)
    {
        foreach (var library in _activeXLibraries)
        {
            if (library.Name.Equals(qualifier,
                    StringComparison.OrdinalIgnoreCase) &&
                library.AllConstants.Any(c => c.Name.Equals(member,
                    StringComparison.OrdinalIgnoreCase)))
                return OcxConstantCode(member);
            if (library.FindEnum(qualifier) is { } enumDef &&
                enumDef.MemberList.Any(m => m.Name.Equals(member,
                    StringComparison.OrdinalIgnoreCase)))
                return AxWrapperGenerator.EnumTypeNameFor(
                           library, enumDef.Name) + "." +
                       AxWrapperGenerator.SanitizeIdentifier(
                           enumDef.MemberList.First(m =>
                               m.Name.Equals(member,
                                   StringComparison.OrdinalIgnoreCase))
                               .Name);
        }
        return null;
    }

    /// <summary>Generated wrapper type for a VB type name denoting
    /// an OCX coclass (Lib.Class or bare Class), or null.</summary>
    internal string? OcxWrapperTypeFor(string? typeName)
    {
        if (typeName is null || _activeXLibraries.Count == 0)
            return null;
        foreach (var library in _activeXLibraries)
            foreach (var coclass in library.Classes)
                if (typeName.Equals(
                        library.Name + "." + coclass.Name,
                        StringComparison.OrdinalIgnoreCase) ||
                    typeName.Equals(coclass.Name,
                        StringComparison.OrdinalIgnoreCase))
                    return AxWrapperGenerator.FullTypeNameFor(coclass);
        return null;
    }

    /// <summary>VB type of an OCX member from the model, for
    /// CodeGen inference (assignments/conversions). Null when the
    /// control/member is not in a supplied type library.</summary>
    internal VbType? OcxMemberVbType(string controlType, string member)
    {
        if (!WinForms || OcxModelForType(controlType) is not { } model)
            return null;
        var coclass = model.CoClass;
        var type = coclass.FindProperty(member)?.Type ??
                   coclass.FindMethod(member)?.ReturnType;
        return type is null ? null : AxToVbType(type);
    }

    private static VbType AxToVbType(AxType type) => type.Kind switch
    {
        AxVarType.String => VbType.String,
        AxVarType.Boolean => VbType.Boolean,
        AxVarType.Single or AxVarType.Double => VbType.Double,
        AxVarType.Date => VbType.Date,
        AxVarType.Currency or AxVarType.Decimal => new VbType(VbTypeKind.Currency),
        AxVarType.Dispatch or AxVarType.Unknown => VbType.Object,
        AxVarType.Variant => VbType.Variant,
        AxVarType.Empty => VbType.Void,
        _ => VbType.Long,
    };

    /// <summary>True when the member is an indexed OCX property
    /// (grid.TextMatrix(r, c)), lowered to get_/set_ like List(i).</summary>
    internal bool IsOcxIndexedProperty(string controlType, string member) =>
        WinForms &&
        OcxModelForType(controlType) is { } model &&
        model.CoClass.FindProperty(member) is { IsIndexed: true };

    /// <summary>Append the generated Ax<Name> wrappers for every OCX
    /// coclass used on the project's forms, and decide the made-exe
    /// RID from their bitness (mixed 32+64 is a compile error).
    /// Called once at the end of Generate().</summary>
    internal void GenActiveXWrappers(StringBuilder sb)
    {
        if (!WinForms) return;
        var used = new Dictionary<string,
            (AxTypeLibrary Library, AxCoClass CoClass)>(
            StringComparer.OrdinalIgnoreCase);
        foreach (var module in _modules)
        {
            if (module.Designer is null) continue;
            foreach (var control in module.Designer.AllControls())
            {
                if (!IsOcx(control)) continue;
                if (OcxModelFor(control) is { } model)
                {
                    used[model.Library.Name + "." +
                         model.CoClass.Name] = model;
                }
                else
                {
                    var warning =
                        $"OCX control {control.Name} " +
                        $"({control.TypeName}) has no type-library " +
                        "model (reference/file missing, or building " +
                        "off Windows): compiled to the labeled " +
                        "placeholder, not the real control. Add the " +
                        "OCX reference and build on Windows for real " +
                        "ActiveX hosting.";
                    if (!_activeXWarnings.Contains(warning))
                        _activeXWarnings.Add(warning);
                }
            }
        }
        ActiveXDecision = AxProjectBitness.Decide(
            used.Values
                .GroupBy(m => m.Library.Name + "|" + m.Library.Path)
                .Select(g => (g.First().Library.Name,
                              g.First().Library.Bitness)));
        // Coclasses referenced from code (Dim x As New Lib.Class)
        // get wrappers too, control or not.
        foreach (var library in _activeXLibraries)
            foreach (var coclass in library.Classes)
                if (CodeReferencesCoClass(library, coclass))
                    used[library.Name + "." + coclass.Name] =
                        (library, coclass);
        // Enum/constant/record types once per supplied library:
        // code may use constants even with no control on a form.
        foreach (var library in _activeXLibraries)
        {
            sb.AppendLine();
            sb.Append(AxWrapperGenerator.GenerateTypes(library));
        }
        foreach (var (library, coclass) in used.Values
                     .OrderBy(m => m.Library.Name)
                     .ThenBy(m => m.CoClass.Name))
        {
            sb.AppendLine();
            sb.Append(AxWrapperGenerator.Generate(library, coclass));
        }
    }

    private static string? WrapperType(FrmControl control) =>
        control.ShortType.ToLowerInvariant() switch
        {
            "label" => "VB7.WinForms.VbLabel",
            "textbox" => "VB7.WinForms.VbTextBox",
            "commandbutton" => "VB7.WinForms.VbButton",
            "checkbox" => "VB7.WinForms.VbCheckBox",
            "optionbutton" => "VB7.WinForms.VbOptionButton",
            "combobox" => "VB7.WinForms.VbComboBox",
            "listbox" => "VB7.WinForms.VbListBox",
            "frame" => "VB7.WinForms.VbFrame",
            "picturebox" => "VB7.WinForms.VbPictureBox",
            "image" => "VB7.WinForms.VbImage",
            "timer" => "VB7.WinForms.VbTimer",
            "hscrollbar" => "VB7.WinForms.VbHScrollBar",
            "vscrollbar" => "VB7.WinForms.VbVScrollBar",
            "menu" => "VB7.WinForms.VbMenuItem",
            "shape" => "VB7.WinForms.VbShape",
            "line" => "VB7.WinForms.VbLine",
            "datagrid" => "VB7.WinForms.VbDataGrid",
            // .NET controls (VB7.* designer types)
            "treeview" => "VB7.WinForms.VbTreeView",
            "listview" => "VB7.WinForms.VbListView",
            "tabcontrol" => "VB7.WinForms.VbTabControl",
            "tabpage" => "VB7.WinForms.VbTabPage",
            "datetimepicker" => "VB7.WinForms.VbDateTimePicker",
            "numericupdown" => "VB7.WinForms.VbNumericUpDown",
            "richtextbox" => "VB7.WinForms.VbRichTextBox",
            "progressbar" => "VB7.WinForms.VbProgressBar",
            "trackbar" => "VB7.WinForms.VbTrackBar",
            "monthcalendar" => "VB7.WinForms.VbMonthCalendar",
            "splitcontainer" => "VB7.WinForms.VbSplitContainer",
            "toolstrip" => "VB7.WinForms.VbToolStrip",
            "statusstrip" => "VB7.WinForms.VbStatusStrip",
            "toolstripbutton" => "VB7.WinForms.VbToolStripButton",
            "toolstripstatuslabel" => "VB7.WinForms.VbToolStripStatusLabel",
            "notifyicon" => "VB7.WinForms.VbNotifyIcon",
            "openfiledialog" => "VB7.WinForms.VbOpenFileDialog",
            "savefiledialog" => "VB7.WinForms.VbSaveFileDialog",
            "folderbrowserdialog" => "VB7.WinForms.VbFolderBrowserDialog",
            "colordialog" => "VB7.WinForms.VbColorDialog",
            "fontdialog" => "VB7.WinForms.VbFontDialog",
            _ => null,
        };

    /// <summary>Descriptor for a VB7Ext custom control, matched by
    /// assembly + full type name (full name alone as fallback).</summary>
    private CustomControlInfo? CustomInfoFor(FrmControl control)
    {
        if (!CustomControlType.TryParse(control.TypeName,
                out var assembly, out var fullType))
            return null;
        var infos = _options.CustomControls ??
                    Array.Empty<CustomControlInfo>();
        return infos.FirstOrDefault(i =>
                   i.AssemblyName.Equals(assembly,
                       StringComparison.OrdinalIgnoreCase) &&
                   i.FullTypeName.Equals(fullType,
                       StringComparison.OrdinalIgnoreCase))
               ?? infos.FirstOrDefault(i =>
                   i.FullTypeName.Equals(fullType,
                       StringComparison.OrdinalIgnoreCase));
    }

    private static bool IsOcx(FrmControl control) =>
        WrapperType(control) is null &&
        CustomControlType.IsExternalOcxType(control.TypeName) &&
        !CustomControlType.IsCustom(control.TypeName);

    /// <summary>Generated field type: VB6/.NET wrapper, the real
    /// custom-control type from its referenced assembly, the
    /// generated ActiveX wrapper when the OCX type-library model is
    /// known, or the OCX placeholder fallback. Null = unsupported
    /// VB./VB7. type.</summary>
    private string? FieldType(FrmControl control)
    {
        if (WrapperType(control) is { } wrapper) return wrapper;
        if (CustomControlType.TryParse(control.TypeName,
                out _, out var fullType))
            return CustomValueCodec.CSharpTypeName(fullType);
        if (IsOcx(control))
            return OcxModelFor(control) is { } model
                ? AxWrapperGenerator.FullTypeNameFor(model.CoClass)
                : "VB7.WinForms.VbOcxPlaceholder";
        return null;
    }

    private bool IsContainer(FrmControl control) =>
        control.IsForm || control.ShortType is
            "Frame" or "PictureBox" or "TabPage" or "SplitterPanel" ||
        IsOcx(control) ||
        (CustomInfoFor(control) is { IsVisual: true });

    /// <summary>Non-visual components (component tray): instantiated
    /// as fields, never added to a Controls collection.</summary>
    private bool IsNonVisual(FrmControl control) =>
        control.ShortType is "NotifyIcon" or "OpenFileDialog" or
            "SaveFileDialog" or "FolderBrowserDialog" or
            "ColorDialog" or "FontDialog" ||
        (CustomInfoFor(control) is { IsVisual: false });

    private static bool IsStripItem(FrmControl control) =>
        control.ShortType is "ToolStripButton" or "ToolStripStatusLabel";

    /// <summary>Distinct controls by name, in designer order. Control
    /// arrays collapse to one entry (the first element).</summary>
    private static List<FrmControl> DistinctControls(FrmDocument designer)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var result = new List<FrmControl>();
        foreach (var control in designer.AllControls())
            if (control.ShortType != "SplitterPanel" &&
                seen.Add(control.Name))
                result.Add(control);
        return result;
    }

    private void GenWinFormsFormMembers(StringBuilder sb, ModuleAst module)
    {
        var designer = module.Designer
            ?? throw new CompileException(
                $"Form {module.Name} has no designer section; " +
                "WinForms codegen needs the .frm Begin/End block");
        var distinct = DistinctControls(designer);
        foreach (var control in designer.AllControls())
        {
            if (control.ShortType == "SplitterPanel") continue;
            if (CustomControlType.TryParse(control.TypeName,
                    out var assembly, out var fullType) &&
                CustomInfoFor(control) is null)
                throw new CompileException(
                    $"Custom control {control.Name} ({fullType}) needs a " +
                    $"project reference to assembly '{assembly}' " +
                    "(Project > Add Reference). The reference is " +
                    "missing or the type was not found in it.");
            if (FieldType(control) is null)
                throw new CompileException(
                    $"Control type '{control.TypeName}' ({control.Name}) is not " +
                    "supported by WinForms codegen yet (VB6 mapping: " +
                    "Label/TextBox/CommandButton/CheckBox/OptionButton/ComboBox/" +
                    "ListBox/Frame/PictureBox/Image/Timer/HScrollBar/VScrollBar/" +
                    "Menu/DataGrid/Shape/Line; .NET mapping: VB7.TreeView/" +
                    "ListView/TabControl/TabPage/DateTimePicker/NumericUpDown/" +
                    "RichTextBox/ProgressBar/TrackBar/MonthCalendar/" +
                    "SplitContainer/ToolStrip/StatusStrip/NotifyIcon/dialogs; " +
                    "custom .NET controls via VB7Ext.<Assembly>.<Type>; " +
                    "OCX controls compile to a generated ActiveX wrapper " +
                    "when their type library is referenced, else a placeholder)");
        }

        // VB6 default instance: Form2.Show / Form2.Caption use it;
        // after Unload the next reference creates a fresh instance.
        sb.AppendLine($"    private static {module.Name}? __default;");
        sb.AppendLine($"    public static {module.Name} Default => __default ??= new {module.Name}();");
        sb.AppendLine($"    private static void __ResetDefault({module.Name} form)");
        sb.AppendLine("    {");
        sb.AppendLine("        if (object.ReferenceEquals(__default, form)) __default = null;");
        sb.AppendLine("    }");
        sb.AppendLine();

        var hasMenus = designer.Root.Children.Any(c => c.IsMenu);
        var hasToolTips = designer.AllControls().Any(c =>
            c.HasProperty("ToolTipText") && !IsNonVisual(c) &&
            !IsStripItem(c) && c.ShortType != "SplitterPanel");
        if (hasMenus)
            sb.AppendLine("    private System.Windows.Forms.MenuStrip __menuStrip = null!;");
        if (hasToolTips)
            sb.AppendLine("    private System.Windows.Forms.ToolTip __toolTip = null!;");
        foreach (var control in distinct)
        {
            var type = FieldType(control)!;
            var arraySize = ControlArraySize(module, control.Name);
            sb.AppendLine(arraySize > 0
                ? $"    public {type}[] {control.Name} = null!;"
                : $"    public {type} {control.Name} = null!;");
        }
        sb.AppendLine();

        sb.AppendLine($"    public {module.Name}()");
        sb.AppendLine("    {");
        sb.AppendLine("        InitializeComponent();");
        sb.AppendLine("        FormClosed += (s, e) => __ResetDefault(this);");
        GenEventWiring(sb, module, designer, indent: 2);
        var initialize = module.Procs.FirstOrDefault(p =>
            string.Equals(p.Name, "Form_Initialize", StringComparison.OrdinalIgnoreCase));
        if (initialize is not null)
            sb.AppendLine("        Form_Initialize();");
        sb.AppendLine("    }");
        sb.AppendLine();

        GenInitializeComponent(sb, module, designer, distinct, hasMenus, hasToolTips);
    }

    private void GenInitializeComponent(StringBuilder sb, ModuleAst module,
        FrmDocument designer, List<FrmControl> distinct, bool hasMenus, bool hasToolTips)
    {
        var pad = "        ";
        sb.AppendLine("    private void InitializeComponent()");
        sb.AppendLine("    {");
        sb.AppendLine(pad + "SuspendLayout();");

        // Create controls (arrays: every slot, holes included but not
        // added to a parent — VB6 indices may be sparse).
        if (hasMenus)
            sb.AppendLine(pad + "__menuStrip = new System.Windows.Forms.MenuStrip();");
        if (hasToolTips)
            sb.AppendLine(pad + "__toolTip = new System.Windows.Forms.ToolTip();");
        foreach (var control in distinct)
        {
            var type = FieldType(control)!;
            var arraySize = ControlArraySize(module, control.Name);
            // Custom .NET controls have no VB6 Index member, and a
            // non-visual component may have no Name either.
            var isCustom = CustomControlType.IsCustom(control.TypeName);
            var nameInit = isCustom && IsNonVisual(control)
                ? ""
                : $" {{ Name = \"{control.Name}\" }}";
            if (arraySize > 0)
            {
                sb.AppendLine(pad + $"{control.Name} = new {type}[{arraySize}];");
                sb.AppendLine(pad + $"for (int __i = 0; __i < {arraySize}; __i++)");
                sb.AppendLine(pad + (isCustom
                    ? $"    {control.Name}[__i] = new {type}{nameInit};"
                    : $"    {control.Name}[__i] = new {type} " +
                      $"{{ Name = \"{control.Name}\", Index = __i }};"));
            }
            else
            {
                sb.AppendLine(pad + $"{control.Name} = new {type}{nameInit};");
                if (IsOcx(control) && OcxModelFor(control) is null)
                    sb.AppendLine(pad + $"{control.Name}.OcxTypeName = " +
                                  $"{StrLit(control.TypeName)}; " +
                                  "// OCX placeholder (no type-library model)");
            }
        }
        sb.AppendLine();

        // Properties, depth-first in designer order.
        ApplyFormProperties(sb, designer.Root, pad);
        foreach (var control in designer.AllControls())
            ApplyControlProperties(sb, module, control, pad);

        // Parenting. WinForms z-order: first added is front-most;
        // VB6 file order is back-to-front, so add in reverse.
        sb.AppendLine();
        AddChildren(sb, module, designer.Root, pad);
        if (hasMenus)
        {
            sb.AppendLine(pad + "MainMenuStrip = __menuStrip;");
            sb.AppendLine(pad + "Controls.Add(__menuStrip);");
        }

        // CommandButton Default/Cancel -> AcceptButton/CancelButton.
        foreach (var control in designer.AllControls()
                     .Where(c => c.ShortType == "CommandButton"))
        {
            var target = TargetExpr(module, control);
            if (control.GetBool("Default") == true)
                sb.AppendLine(pad + $"AcceptButton = {target};");
            if (control.GetBool("Cancel") == true)
                sb.AppendLine(pad + $"CancelButton = {target};");
        }

        sb.AppendLine(pad + "ResumeLayout(false);");
        sb.AppendLine("    }");
        sb.AppendLine();
    }

    private string TargetExpr(ModuleAst module, FrmControl control)
    {
        if (control.ShortType == "SplitterPanel" &&
            control.Parent is { } split)
        {
            var panels = split.Children
                .Where(c => c.ShortType == "SplitterPanel").ToList();
            var which = panels.IndexOf(control) == 1 ||
                        control.Name.EndsWith("Panel2",
                            StringComparison.OrdinalIgnoreCase)
                ? "Panel2" : "Panel1";
            return $"{TargetExpr(module, split)}.{which}";
        }
        return control.Index is { } index &&
               ControlArraySize(module, control.Name) > 0
            ? $"{control.Name}[{index}]"
            : control.Name;
    }

    private void AddChildren(StringBuilder sb, ModuleAst module,
        FrmControl parent, string pad)
    {
        foreach (var child in parent.Children)
            AddChildren(sb, module, child, pad);

        if (parent.IsMenu)
        {
            foreach (var child in parent.Children)
            {
                if (!child.IsMenu)
                    throw new CompileException(
                        $"Menu {parent.Name} contains non-menu control {child.Name}");
                sb.AppendLine(pad + $"{TargetExpr(module, parent)}.DropDownItems" +
                              $".Add({TargetExpr(module, child)});");
            }
            return;
        }

        // .NET composite parents: children go to a specific
        // collection, in file order (tab order / item order matter).
        switch (parent.ShortType)
        {
            case "TabControl":
                foreach (var child in parent.Children)
                {
                    if (child.ShortType == "TabPage")
                        sb.AppendLine(pad + $"{TargetExpr(module, parent)}" +
                            $".TabPages.Add({TargetExpr(module, child)});");
                    else
                        sb.AppendLine(pad + $"// {child.Name} ({child.TypeName}) " +
                            "inside TabControl but not a TabPage: not added");
                }
                return;
            case "SplitContainer":
                foreach (var child in parent.Children)
                    if (child.ShortType != "SplitterPanel")
                        sb.AppendLine(pad + $"// {child.Name} ({child.TypeName}) " +
                            "directly inside SplitContainer: put it in a " +
                            "SplitterPanel; not added");
                return; // panels are Panel1/Panel2; their children
                        // were added by the recursion above
            case "ToolStrip":
            case "StatusStrip":
                foreach (var child in parent.Children)
                {
                    if (IsStripItem(child))
                        sb.AppendLine(pad + $"{TargetExpr(module, parent)}" +
                            $".Items.Add({TargetExpr(module, child)});");
                    else
                        sb.AppendLine(pad + $"// {child.Name} ({child.TypeName}) " +
                            $"inside {parent.ShortType} but not a strip item: not added");
                }
                return;
        }

        if (!IsContainer(parent))
        {
            if (parent.Children.Count > 0)
                throw new CompileException(
                    $"Control {parent.Name} ({parent.TypeName}) cannot contain " +
                    "other controls in VB6");
            return;
        }

        var parentExpr = parent.IsForm
            ? "Controls"
            : $"{TargetExpr(module, parent)}.Controls";
        foreach (var child in parent.Children.AsEnumerable().Reverse())
        {
            if (child.IsMenu)
            {
                if (!parent.IsForm)
                    throw new CompileException(
                        $"Menu {child.Name} must be at form level in VB6");
                continue; // added to the MenuStrip below, in file order
            }
            if (child.ShortType == "Timer" || IsNonVisual(child))
                continue; // component, not a visual child
            if (IsStripItem(child) || child.ShortType == "SplitterPanel")
            {
                sb.AppendLine(pad + $"// {child.Name} ({child.TypeName}) is not " +
                    $"inside its {child.ShortType} parent: not added");
                continue;
            }
            sb.AppendLine(pad + $"{parentExpr}.Add({TargetExpr(module, child)});");
        }
        if (parent.IsForm)
            foreach (var child in parent.Children.Where(c => c.IsMenu))
                sb.AppendLine(pad + $"__menuStrip.Items.Add({TargetExpr(module, child)});");
    }

    // ---- property application -------------------------------------------

    private static string StrLit(string value) =>
        LiteralCode(new LiteralExpr(value, VbType.String, value));

    private static int TwipsToPx(int twips) => (int)Math.Round(twips / 15.0);

    private static readonly HashSet<string> IgnoredProperties =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "LinkTopic", "LinkMode", "LinkTimeout", "HelpContextID",
            "WhatsThisHelpID", "PaletteMode", "ClipControls",
            "NegotiateMenus", "NegotiatePosition", "MDIChild",
            "Appearance", "DrawMode", "DrawStyle", "AutoRedraw",
            "DragMode", "OLEDropMode", "RightToLeft", "IMEMode",
            "DataField", "DataMember", "Container", "WindowList",
            "MaxButton", "MinButton", // form: handled explicitly
            "ClientLeft", "ClientTop", "StartUpPosition", // form: explicit
            "BorderStyle", // handled per type below where it maps
        };

    private void Unmapped(StringBuilder sb, string pad, FrmControl control,
        FrmProperty property)
    {
        if (IgnoredProperties.Contains(property.Name)) return;
        sb.AppendLine(pad + $"// VB6 property {control.Name}.{property.Name} = " +
                      $"{FrmSerializer.FormatValue(property.Value)} (not mapped)");
    }

    private void ApplyFont(StringBuilder sb, string pad, string target,
        FrmProperty font)
    {
        var name = font.GetSubString("Name") ?? "MS Sans Serif";
        var size = font.GetSubNumber("Size") ?? 8.25;
        var styles = new List<string>();
        if ((font.GetSubNumber("Bold") ?? 0) != 0) styles.Add("Bold");
        if ((font.GetSubNumber("Italic") ?? 0) != 0) styles.Add("Italic");
        if ((font.GetSubNumber("Underline") ?? 0) != 0) styles.Add("Underline");
        if ((font.GetSubNumber("Strikethrough") ?? 0) != 0) styles.Add("Strikeout");
        var style = styles.Count == 0
            ? "System.Drawing.FontStyle.Regular"
            : string.Join(" | ", styles.Select(s => "System.Drawing.FontStyle." + s));
        var fontTarget = target.Contains('.') &&
                         !target.Contains('[')
            ? target : target + ".Font";
        sb.AppendLine(pad + $"{fontTarget} = new System.Drawing.Font(" +
                      $"{StrLit(name)}, {size.ToString("R", CultureInfo.InvariantCulture)}F, {style});");
    }

    private void ApplyFormProperties(StringBuilder sb, FrmControl form, string pad)
    {
        sb.AppendLine(pad + $"Name = {StrLit(form.Name)};");
        var clientWidth = form.GetInt("ClientWidth");
        var clientHeight = form.GetInt("ClientHeight");
        foreach (var property in form.Properties)
        {
            var name = property.Name;
            if (property.IsBlock)
            {
                if (name.Equals("Font", StringComparison.OrdinalIgnoreCase))
                    ApplyFont(sb, pad, "this", property);
                else
                    Unmapped(sb, pad, form, property);
                continue;
            }
            switch (name.ToLowerInvariant())
            {
                case "caption":
                    sb.AppendLine(pad + $"Caption = {StrLit(form.GetString(name) ?? "")};");
                    break;
                case "clientwidth":
                case "clientheight":
                    break; // emitted once below
                case "left": case "top":
                    sb.AppendLine(pad + $"{Canonical(name)} = {form.GetInt(name)}; // twips");
                    break;
                case "width": case "height":
                    if (clientWidth is null && clientHeight is null)
                        sb.AppendLine(pad + $"{Canonical(name)} = {form.GetInt(name)}; // twips");
                    break;
                case "backcolor": case "forecolor":
                    sb.AppendLine(pad + $"{Canonical(name)} = {form.GetInt(name)}; // OLE color");
                    break;
                case "borderstyle":
                    sb.AppendLine(pad + "FormBorderStyle = " + (form.GetInt(name) switch
                    {
                        0 => "System.Windows.Forms.FormBorderStyle.None",
                        1 => "System.Windows.Forms.FormBorderStyle.FixedSingle",
                        3 => "System.Windows.Forms.FormBorderStyle.FixedDialog",
                        4 => "System.Windows.Forms.FormBorderStyle.FixedToolWindow",
                        5 => "System.Windows.Forms.FormBorderStyle.SizableToolWindow",
                        _ => "System.Windows.Forms.FormBorderStyle.Sizable",
                    }) + ";");
                    break;
                case "controlbox":
                    sb.AppendLine(pad + $"ControlBox = {BoolLit(form.GetBool(name))};");
                    break;
                case "minbutton":
                    sb.AppendLine(pad + $"MinimizeBox = {BoolLit(form.GetBool(name))};");
                    break;
                case "maxbutton":
                    sb.AppendLine(pad + $"MaximizeBox = {BoolLit(form.GetBool(name))};");
                    break;
                case "showintaskbar":
                    sb.AppendLine(pad + $"ShowInTaskbar = {BoolLit(form.GetBool(name))};");
                    break;
                case "keypreview":
                    sb.AppendLine(pad + $"KeyPreview = {BoolLit(form.GetBool(name))};");
                    break;
                case "enabled":
                    sb.AppendLine(pad + $"Enabled = {BoolLit(form.GetBool(name))};");
                    break;
                case "windowstate":
                    sb.AppendLine(pad + $"WindowState = {form.GetInt(name)}; // 0 normal, 1 minimized, 2 maximized");
                    break;
                case "mousepointer":
                    sb.AppendLine(pad + $"MousePointer = {form.GetInt(name)};");
                    break;
                case "drawwidth":
                    sb.AppendLine(pad + $"DrawWidth = {form.GetInt(name)};");
                    break;
                case "tag":
                    sb.AppendLine(pad + $"Tag = {StrLit(form.GetString(name) ?? "")};");
                    break;
                case "scalemode":
                    if (form.GetInt(name) is { } mode && mode != 1)
                        sb.AppendLine(pad + $"// VB6 ScaleMode = {mode} (not twips): " +
                                      "coordinates still generated as twips (documented limit)");
                    break;
                case "vb7icon":
                    break; // form icon assignment emitted below
                case "icon": case "picture": case "mouseicon":
                    sb.AppendLine(pad + $"// VB6 {name} from .frx binary " +
                                  $"({FrmSerializer.FormatValue(property.Value)}) not loaded (documented limit)");
                    break;
                default:
                    Unmapped(sb, pad, form, property);
                    break;
            }
        }
        if (clientWidth is not null || clientHeight is not null)
        {
            var w = clientWidth ?? 6000;
            var h = clientHeight ?? 4000;
            sb.AppendLine(pad + $"ClientSize = new System.Drawing.Size(" +
                          $"{TwipsToPx(w)}, {TwipsToPx(h)}); // {w}x{h} twips / 15");
        }
        // Form icon: own VB7Icon resource, else the project icon
        // resource, else the exe icon shows through (WinForms
        // default). The .ico bytes are embedded manifest
        // resources; see IcoFile.cs for the format choices.
        if (_options.FormIconForms is { } formIcons &&
            formIcons.Contains(form.Name, StringComparer.OrdinalIgnoreCase))
            sb.AppendLine(pad + "Icon = VB7.WinForms.VbIcon.FromResource(" +
                          $"typeof({form.Name}).Assembly, " +
                          $"{StrLit(IconResources.FormIcon(form.Name))});" +
                          $" // VB7Icon = \"{form.GetString("VB7Icon")}\"");
        else if (_options.HasProjectIcon)
            sb.AppendLine(pad + "Icon = VB7.WinForms.VbIcon.FromResource(" +
                          $"typeof({form.Name}).Assembly, " +
                          $"{StrLit(IconResources.ProjectIcon)});" +
                          " // project icon (VB7Icon in .vbp)");
        // StartUpPosition: 0 Manual, 1 CenterOwner, 2 CenterScreen,
        // 3 WindowsDefault. Absent = Manual when Left/Top given.
        sb.AppendLine(pad + "StartPosition = " + (form.GetInt("StartUpPosition") switch
        {
            1 => "System.Windows.Forms.FormStartPosition.CenterParent",
            2 => "System.Windows.Forms.FormStartPosition.CenterScreen",
            3 => "System.Windows.Forms.FormStartPosition.WindowsDefaultLocation",
            _ => "System.Windows.Forms.FormStartPosition.Manual",
        }) + ";");
    }

    private static string Canonical(string name) =>
        char.ToUpperInvariant(name[0]) + name[1..];

    private static string BoolLit(bool? value) => value == true ? "true" : "false";

    private void ApplyControlProperties(StringBuilder sb, ModuleAst module,
        FrmControl control, string pad)
    {
        if (CustomControlType.IsCustom(control.TypeName))
        {
            ApplyCustomProperties(sb, module, control, pad);
            return;
        }
        if (IsOcx(control))
        {
            ApplyOcxProperties(sb, module, control, pad);
            return;
        }
        var target = TargetExpr(module, control);
        var shortType = control.ShortType;
        foreach (var property in control.Properties)
        {
            var name = property.Name;
            if (property.IsBlock)
            {
                if (name.Equals("Font", StringComparison.OrdinalIgnoreCase) &&
                    shortType != "Timer" && !IsNonVisual(control) &&
                    !IsStripItem(control))
                    ApplyFont(sb, pad, target, property);
                else
                    Unmapped(sb, pad, control, property);
                continue;
            }
            switch (name.ToLowerInvariant())
            {
                case "left": case "top": case "width": case "height":
                    // Non-visual: Left/Top are tray coordinates only.
                    // Strip items / TabPage / SplitterPanel: parent
                    // layout owns geometry, nothing to emit.
                    if (shortType != "Menu" && !IsStripItem(control) &&
                        shortType is not ("TabPage" or "SplitterPanel") &&
                        (!IsNonVisual(control) ||
                         name is "Left" or "Top"))
                        sb.AppendLine(pad + $"{target}.{Canonical(name)} = {control.GetInt(name)}; // twips");
                    break;
                case "x1": case "y1": case "x2": case "y2":
                    sb.AppendLine(pad + $"{target}.{name.ToUpperInvariant()} = {control.GetInt(name)}; // twips");
                    break;
                case "caption":
                    if (shortType is "Label" or "CommandButton" or "CheckBox" or
                        "OptionButton" or "Frame" or "Menu" or "DataGrid" or
                        "TabPage" or "ToolStripButton" or
                        "ToolStripStatusLabel" or "NotifyIcon")
                        sb.AppendLine(pad + $"{target}.Caption = {StrLit(control.GetString(name) ?? "")};");
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                case "text":
                    if (shortType is "TextBox" or "ComboBox" or "RichTextBox")
                        sb.AppendLine(pad + $"{target}.Text = {StrLit(control.GetString(name) ?? "")};");
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                case "enabled": case "visible":
                    // Dialogs have neither; NotifyIcon only Visible.
                    if (!IsNonVisual(control) ||
                        (shortType == "NotifyIcon" && name == "Visible"))
                        sb.AppendLine(pad + $"{target}.{Canonical(name)} = {BoolLit(control.GetBool(name))};");
                    break;
                case "tabindex":
                    if (shortType is not ("Menu" or "Timer") &&
                        !IsNonVisual(control) && !IsStripItem(control))
                        sb.AppendLine(pad + $"{target}.TabIndex = {control.GetInt(name)};");
                    break;
                case "tabstop":
                    if (shortType is not ("Menu" or "Timer") &&
                        !IsNonVisual(control) && !IsStripItem(control))
                        sb.AppendLine(pad + $"{target}.TabStop = {BoolLit(control.GetBool(name))};");
                    break;
                case "backcolor": case "forecolor":
                    if (shortType == "SplitterPanel")
                        sb.AppendLine(pad + $"{target}.{Canonical(name)} = " +
                            $"VB7.WinForms.VbConvert.FromOle({control.GetInt(name)}); // OLE color");
                    else if (shortType is not ("Menu" or "Timer") &&
                             !IsNonVisual(control) && !IsStripItem(control))
                        sb.AppendLine(pad + $"{target}.{Canonical(name)} = {control.GetInt(name)}; // OLE color");
                    break;
                case "mousepointer":
                    if (shortType is not ("Menu" or "Timer") &&
                        !IsNonVisual(control) && !IsStripItem(control) &&
                        shortType != "SplitterPanel")
                        sb.AppendLine(pad + $"{target}.MousePointer = {control.GetInt(name)};");
                    break;
                case "tag":
                    if (shortType != "Timer" && !IsNonVisual(control))
                        sb.AppendLine(pad + $"{target}.Tag = {StrLit(control.GetString(name) ?? "")};");
                    break;
                case "tooltiptext":
                    if (shortType is not ("Menu" or "Timer") &&
                        !IsNonVisual(control) && !IsStripItem(control))
                        sb.AppendLine(pad + $"__toolTip.SetToolTip({target}, {StrLit(control.GetString(name) ?? "")});");
                    break;
                case "index":
                    break; // array slot, set at creation
                case "vb7dock": case "vb7anchors": case "dock":
                    break; // emitted after the loop (below)
                case "value":
                    if (shortType == "OptionButton")
                        sb.AppendLine(pad + $"{target}.Value = {BoolLit(control.GetBool(name))};");
                    else if (shortType is "CheckBox" or "HScrollBar" or
                             "VScrollBar" or "ProgressBar" or "TrackBar")
                        sb.AppendLine(pad + $"{target}.Value = {control.GetInt(name)};");
                    else if (shortType == "NumericUpDown")
                        sb.AppendLine(pad + $"{target}.Value = " +
                            $"{(control.GetNumber(name) ?? 0).ToString("R", CultureInfo.InvariantCulture)};");
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                case "checked":
                    if (shortType is "Menu" or "ToolStripButton" or
                        "DateTimePicker")
                        sb.AppendLine(pad + $"{target}.Checked = {BoolLit(control.GetBool(name))};");
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                case "interval":
                    if (shortType == "Timer")
                        sb.AppendLine(pad + $"{target}.Interval = {control.GetInt(name)};");
                    break;
                case "min": case "max": case "smallchange": case "largechange":
                    if (shortType is "HScrollBar" or "VScrollBar" or
                        "ProgressBar" or "TrackBar")
                        sb.AppendLine(pad + $"{target}.{Canonical(name)} = {control.GetInt(name)};");
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                case "multiline":
                    if (shortType is "TextBox" or "RichTextBox" or "TabControl")
                        sb.AppendLine(pad + $"{target}.MultiLine = {BoolLit(control.GetBool(name))};");
                    break;
                case "maxlength":
                    if (shortType is "TextBox" or "ComboBox" or "RichTextBox" &&
                        control.GetInt(name) is > 0)
                        sb.AppendLine(pad + $"{target}.MaxLength = {control.GetInt(name)};");
                    break;
                case "passwordchar":
                {
                    var pw = control.GetString(name) ?? "";
                    if (shortType == "TextBox" && pw.Length > 0)
                        sb.AppendLine(pad + $"{target}.PasswordChar = {StrLit(pw)}[0];");
                    break;
                }
                case "locked":
                    if (shortType is "TextBox" or "RichTextBox")
                        sb.AppendLine(pad + $"{target}.Locked = {BoolLit(control.GetBool(name))};");
                    break;
                case "scrollbars":
                    if (shortType == "TextBox")
                        sb.AppendLine(pad + $"{target}.ScrollBars = " + (control.GetInt(name) switch
                        {
                            1 => "System.Windows.Forms.ScrollBars.Horizontal",
                            2 => "System.Windows.Forms.ScrollBars.Vertical",
                            3 => "System.Windows.Forms.ScrollBars.Both",
                            _ => "System.Windows.Forms.ScrollBars.None",
                        }) + ";");
                    else if (shortType == "RichTextBox")
                        sb.AppendLine(pad + $"{target}.ScrollBars = " +
                            "System.Windows.Forms.RichTextBoxScrollBars." +
                            EnumName(control.GetInt(name) ?? 0,
                                "None", "Horizontal", "Vertical", "Both",
                                "ForcedHorizontal", "ForcedVertical",
                                "ForcedBoth") + ";");
                    break;
                case "alignment":
                    ApplyAlignment(sb, pad, target, control);
                    break;
                case "autosize":
                    if (shortType is "Label" or "PictureBox")
                        sb.AppendLine(pad + $"{target}.AutoSize = {BoolLit(control.GetBool(name))};");
                    break;
                case "wordwrap":
                    if (shortType == "Label" && control.GetBool(name) == true)
                        sb.AppendLine(pad + $"// {control.Name}.WordWrap: WinForms Label wraps when AutoSize is false");
                    break;
                case "backstyle":
                    if (shortType is "Label" or "Shape")
                        sb.AppendLine(pad + $"{target}.BackStyle = {control.GetInt(name)};");
                    break;
                case "borderstyle":
                    ApplyBorderStyle(sb, pad, target, control);
                    break;
                case "style":
                    if (shortType == "ComboBox")
                        sb.AppendLine(pad + $"{target}.Style = {control.GetInt(name)}; // 0 combo, 1 simple, 2 dropdown list");
                    else if (shortType == "ProgressBar")
                        sb.AppendLine(pad + $"{target}.Style = " +
                            "System.Windows.Forms.ProgressBarStyle." +
                            EnumName(control.GetInt(name) ?? 0,
                                "Blocks", "Continuous", "Marquee") + ";");
                    else if (shortType == "ListBox" && control.GetInt(name) == 1)
                        sb.AppendLine(pad + $"// {control.Name}.Style = 1 (checkbox list) not mapped; plain ListBox generated");
                    else if (control.GetInt(name) is not (null or 0))
                        Unmapped(sb, pad, control, property);
                    break;
                case "sorted":
                    if (shortType is "ListBox" or "ComboBox" or "TreeView")
                        sb.AppendLine(pad + $"{target}.Sorted = {BoolLit(control.GetBool(name))};");
                    break;
                case "multiselect":
                    if (shortType == "ListBox")
                        sb.AppendLine(pad + $"{target}.SelectionMode = " + (control.GetInt(name) switch
                        {
                            1 => "System.Windows.Forms.SelectionMode.MultiSimple",
                            2 => "System.Windows.Forms.SelectionMode.MultiExtended",
                            _ => "System.Windows.Forms.SelectionMode.One",
                        }) + ";");
                    else if (shortType is "ListView" or "OpenFileDialog" or
                             "SaveFileDialog")
                        sb.AppendLine(pad + $"{target}.MultiSelect = {BoolLit(control.GetBool(name))};");
                    break;
                case "integralheight":
                    if (shortType == "ListBox")
                        sb.AppendLine(pad + $"{target}.IntegralHeight = {BoolLit(control.GetBool(name))};");
                    break;
                case "stretch":
                    if (shortType == "Image")
                        sb.AppendLine(pad + $"{target}.Stretch = {BoolLit(control.GetBool(name))};");
                    break;
                case "default": case "cancel":
                    break; // AcceptButton/CancelButton, emitted after parenting
                case "shortcut":
                    if (shortType == "Menu")
                        ApplyMenuShortcut(sb, pad, target, control.GetInt(name) ?? 0);
                    break;
                case "shape": case "fillcolor": case "fillstyle":
                case "bordercolor": case "borderwidth":
                    if (shortType is "Shape" or "Line")
                        sb.AppendLine(pad + $"{target}.{Canonical(name)} = {control.GetInt(name)};");
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                case "allowaddnew":
                    if (shortType == "DataGrid")
                        sb.AppendLine(pad + $"{target}.AllowUserToAddRows = {BoolLit(control.GetBool(name))};");
                    break;
                case "allowdelete":
                    if (shortType == "DataGrid")
                        sb.AppendLine(pad + $"{target}.AllowUserToDeleteRows = {BoolLit(control.GetBool(name))};");
                    break;
                case "allowupdate":
                    if (shortType == "DataGrid")
                        sb.AppendLine(pad + $"{target}.ReadOnly = {BoolLit(control.GetBool(name) != true)};");
                    break;
                case "picture": case "icon": case "mouseicon":
                case "disabledpicture": case "downpicture": case "list":
                    sb.AppendLine(pad + $"// VB6 {control.Name}.{name} from .frx binary " +
                                  $"({FrmSerializer.FormatValue(property.Value)}) not loaded (documented limit)");
                    break;
                default:
                    if (!ApplyNetProperty(sb, pad, target, control, property))
                        Unmapped(sb, pad, control, property);
                    break;
            }
        }
        EmitDockAnchors(sb, pad, target, control);
    }

    /// <summary>Dock/Anchor assignments, emitted after every other
    /// property: setting Width/Height after Dock would fight the
    /// WinForms layout engine (it owns the docked dimension).
    /// Anchor first, then Dock — Dock overrides Anchors while set
    /// (WinForms rule), and undocking at runtime restores them.
    /// Menus, timers, tray components, strip items and
    /// layout-owned TabPage/SplitterPanel have no Dock/Anchor.</summary>
    private void EmitDockAnchors(StringBuilder sb, string pad,
        string target, FrmControl control)
    {
        if (control.IsMenu || IsStripItem(control) ||
            IsNonVisual(control) ||
            control.ShortType is "Timer" or "TabPage" or "SplitterPanel")
            return;
        var dock = DockAnchor.DockOf(control);
        if (control.HasProperty(DockAnchor.AnchorsStorageName))
        {
            var anchors = DockAnchor.AnchorsOf(control);
            sb.AppendLine(pad + $"{target}.Anchor = " +
                DockAnchor.AnchorStylesExpr(anchors) + ";" +
                (dock != VbDock.None
                    ? " // ignored while Dock is set"
                    : ""));
        }
        if (dock != VbDock.None)
            sb.AppendLine(pad + $"{target}.Dock = " +
                $"System.Windows.Forms.DockStyle.{DockAnchor.DockName(dock)};");
    }

    private static string EnumName(int value, params string[] names) =>
        value >= 0 && value < names.Length ? names[value] : names[0];

    /// <summary>Direct .NET property mappings for VB7.* controls:
    /// same-name WinForms properties assigned from the .frm value.
    /// Returns false when the property has no mapping (caller emits
    /// the not-mapped comment — never a silent drop).</summary>
    private bool ApplyNetProperty(StringBuilder sb, string pad,
        string target, FrmControl control, FrmProperty property)
    {
        var name = property.Name;
        var lower = name.ToLowerInvariant();
        var shortType = control.ShortType;

        // Enum-typed: (control, property) -> C# enum + value names in
        // catalog order.
        (string EnumType, string[] Names)? enumMap = (shortType, lower) switch
        {
            ("ListView", "view") => ("System.Windows.Forms.View",
                new[] { "LargeIcon", "Details", "SmallIcon", "List", "Tile" }),
            ("ListView", "sorting") => ("System.Windows.Forms.SortOrder",
                new[] { "None", "Ascending", "Descending" }),
            ("ListView", "headerstyle") =>
                ("System.Windows.Forms.ColumnHeaderStyle",
                 new[] { "None", "Nonclickable", "Clickable" }),
            ("TabControl", "appearance") =>
                ("System.Windows.Forms.TabAppearance",
                 new[] { "Normal", "Buttons", "FlatButtons" }),
            ("TabControl", "sizemode") =>
                ("System.Windows.Forms.TabSizeMode",
                 new[] { "Normal", "FillToRight", "Fixed" }),
            ("DateTimePicker", "format") =>
                ("System.Windows.Forms.DateTimePickerFormat",
                 new[] { "Long", "Short", "Time", "Custom" }),
            ("NumericUpDown", "updownalign") =>
                ("System.Windows.Forms.LeftRightAlignment",
                 new[] { "Right", "Left" }),
            ("NumericUpDown", "textalign") =>
                ("System.Windows.Forms.HorizontalAlignment",
                 new[] { "Left", "Right", "Center" }),
            ("TrackBar", "tickstyle") =>
                ("System.Windows.Forms.TickStyle",
                 new[] { "None", "TopLeft", "BottomRight", "Both" }),
            ("TrackBar", "orientation") =>
                ("System.Windows.Forms.Orientation",
                 new[] { "Horizontal", "Vertical" }),
            ("SplitContainer", "orientation") =>
                ("System.Windows.Forms.Orientation",
                 new[] { "Vertical", "Horizontal" }),
            ("SplitContainer", "fixedpanel") =>
                ("System.Windows.Forms.FixedPanel",
                 new[] { "None", "Panel1", "Panel2" }),
            // Dock is emitted by EmitDockAnchors for every visual
            // control (strips included), after all other properties.
            ("ToolStrip", "gripstyle") =>
                ("System.Windows.Forms.ToolStripGripStyle",
                 new[] { "Hidden", "Visible" }),
            ("ToolStripButton", "displaystyle") or
            ("ToolStripStatusLabel", "displaystyle") =>
                ("System.Windows.Forms.ToolStripItemDisplayStyle",
                 new[] { "None", "Text", "Image", "ImageAndText" }),
            ("MonthCalendar", "firstdayofweek") =>
                ("System.Windows.Forms.Day",
                 new[] { "Default", "Monday", "Tuesday", "Wednesday",
                         "Thursday", "Friday", "Saturday", "Sunday" }),
            _ => null,
        };
        if (enumMap is { } map)
        {
            sb.AppendLine(pad + $"{target}.{Canonical(name)} = {map.EnumType}." +
                EnumName(control.GetInt(name) ?? 0, map.Names) + ";");
            return true;
        }

        var boolProps = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "CheckBoxes", "FullRowSelect", "HideSelection", "HotTracking",
            "LabelEdit", "Scrollable", "ShowLines", "ShowPlusMinus",
            "ShowRootLines", "GridLines", "ShowCheckBox", "ShowUpDown",
            "ThousandsSeparator", "ReadOnly", "WordWrap", "DetectUrls",
            "ShowToday", "ShowTodayCircle", "ShowWeekNumbers",
            "IsSplitterFixed", "ShowItemToolTips", "SizingGrip",
            "CheckOnClick", "Spring", "FullOpen", "AllowFullOpen",
            "AnyColor", "SolidColorOnly", "ShowColor", "ShowEffects",
            "ShowApply", "ShowHelp", "CheckFileExists", "CheckPathExists",
            "RestoreDirectory", "OverwritePrompt", "ShowNewFolderButton",
        };
        if (boolProps.Contains(name))
        {
            sb.AppendLine(pad + $"{target}.{Canonical(name)} = " +
                          $"{BoolLit(control.GetBool(name))};");
            return true;
        }

        var intProps = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Indent", "ItemHeight", "SelectedIndex", "DecimalPlaces",
            "Step", "MarqueeAnimationSpeed", "TickFrequency",
            "MaxSelectionCount", "SplitterDistance", "SplitterWidth",
            "Panel1MinSize", "Panel2MinSize", "MinSize", "MaxSize",
        };
        if (intProps.Contains(name))
        {
            sb.AppendLine(pad + $"{target}.{Canonical(name)} = " +
                          $"{control.GetInt(name)};");
            return true;
        }

        if (lower is "minimum" or "maximum" or "increment" &&
            shortType == "NumericUpDown")
        {
            sb.AppendLine(pad + $"{target}.{Canonical(name)} = " +
                $"{(control.GetNumber(name) ?? 0).ToString("R", CultureInfo.InvariantCulture)};");
            return true;
        }

        var stringProps = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "CustomFormat", "Title", "Filter", "FileName",
            "InitialDirectory", "DefaultExt", "Description",
            "SelectedPath",
        };
        if (stringProps.Contains(name))
        {
            sb.AppendLine(pad + $"{target}.{Canonical(name)} = " +
                          $"{StrLit(control.GetString(name) ?? "")};");
            return true;
        }

        if (lower == "color" && shortType == "ColorDialog")
        {
            sb.AppendLine(pad + $"{target}.Color = {control.GetInt(name)}; // OLE color");
            return true;
        }
        return false;
    }


    /// <summary>C# literal for a raw .frm value (late-bound set).</summary>
    private static string FrmValueLiteral(FrmProperty property) =>
        property.Value switch
        {
            FrmValue.String text => StrLit(text.Value),
            FrmValue.Number number => number.Value ==
                Math.Truncate(number.Value)
                ? ((long)number.Value).ToString(
                    CultureInfo.InvariantCulture)
                : number.Value.ToString("R",
                    CultureInfo.InvariantCulture),
            _ => "null",
        };

    /// <summary>Custom .NET control properties: geometry is stored
    /// in twips like every .frm control but the real control takes
    /// pixels; Caption maps to Text; other properties are assigned
    /// by metadata type. Unknown/read-only properties become
    /// not-mapped comments, never silent drops.</summary>
    private void ApplyCustomProperties(StringBuilder sb, ModuleAst module,
        FrmControl control, string pad)
    {
        var target = TargetExpr(module, control);
        var info = CustomInfoFor(control);
        foreach (var property in control.Properties)
        {
            var name = property.Name;
            if (property.IsBlock)
            {
                // Font-typed property under any name (Font,
                // HeaderFont, ...): BeginProperty block.
                var fontDescriptor = info?.FindProperty(name);
                if (fontDescriptor is { CanWrite: true } &&
                    fontDescriptor.TypeName ==
                        "System.Drawing.Font")
                    ApplyFont(sb, pad,
                        target + "." + fontDescriptor.Name, property);
                else if (name.Equals("Font",
                             StringComparison.OrdinalIgnoreCase) &&
                         info is { IsVisual: true })
                    ApplyFont(sb, pad, target, property);
                else
                    Unmapped(sb, pad, control, property);
                continue;
            }
            switch (name.ToLowerInvariant())
            {
                case "left": case "top": case "width": case "height":
                    if (info is { IsVisual: true })
                        sb.AppendLine(pad + $"{target}.{Canonical(name)} = " +
                            $"{TwipsToPx(control.GetInt(name) ?? 0)}; // {control.GetInt(name)} twips");
                    break;
                case "index":
                    break; // array slot; custom controls have no Index
                case "vb7index":
                    // The control's own Index property, stored
                    // under VB7Index to avoid the array slot.
                    if (info?.FindProperty("Index") is
                        { CanWrite: true } indexDescriptor &&
                        CustomValueCodec.CSharpLiteral(
                            indexDescriptor, property) is { } indexLit)
                        sb.AppendLine(pad +
                            $"{target}.Index = {indexLit};");
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                case "vb7dock": case "vb7anchors": case "dock":
                    break; // emitted after the loop (below)
                case "caption":
                    if (info?.FindProperty("Text") is { CanWrite: true })
                        sb.AppendLine(pad + $"{target}.Text = " +
                            $"{StrLit(control.GetString(name) ?? "")}; // Caption");
                    else if (info?.FindProperty("Caption") is { CanWrite: true })
                        sb.AppendLine(pad + $"{target}.Caption = " +
                            $"{StrLit(control.GetString(name) ?? "")};");
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                case "tooltiptext":
                    if (info is { IsVisual: true })
                        sb.AppendLine(pad + $"__toolTip.SetToolTip({target}, " +
                            $"{StrLit(control.GetString(name) ?? "")});");
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                default:
                {
                    var descriptor = info?.FindProperty(name);
                    if (descriptor is null)
                    {
                        // Not in metadata (newer assembly?): set by
                        // name at run time instead of dropping it.
                        sb.AppendLine(pad +
                            $"VB7.WinForms.VbConvert.SetPropertyByName(" +
                            $"{target}, {StrLit(name)}, " +
                            $"{FrmValueLiteral(property)}); " +
                            "// not in reference metadata");
                        break;
                    }
                    if (!descriptor.CanWrite &&
                        descriptor.SerializationVisibility == "Content" &&
                        CustomValueCodec.DecodeCollectionItems(
                            property.Value) is { } items)
                    {
                        // Read-only collection (Items/Nodes/...):
                        // Clear + Add, like the VS designer.
                        sb.AppendLine(pad +
                            $"{target}.{descriptor.Name}.Clear();");
                        foreach (var item in items)
                            sb.AppendLine(pad +
                                $"{target}.{descriptor.Name}.Add(" +
                                $"{StrLit(item)});");
                        break;
                    }
                    if (!descriptor.CanWrite ||
                        CustomValueCodec.CSharpLiteral(
                            descriptor, property) is not { } literal)
                    {
                        Unmapped(sb, pad, control, property);
                        break;
                    }
                    sb.AppendLine(pad + $"{target}.{descriptor.Name} = {literal};");
                    break;
                }
            }
        }
        if (info is { IsVisual: true })
            EmitDockAnchors(sb, pad, target, control);
    }

    /// <summary>C# literal for a custom-control property value, by
    /// metadata type; null when the value kind cannot be assigned
    /// (caller emits the not-mapped comment).</summary>
    private string? CustomLiteral(CustomPropertyInfo descriptor,
        FrmProperty property)
    {
        switch (property.Value)
        {
            case FrmValue.String text:
                return descriptor.TypeName is "System.String" or
                       "System.Object"
                    ? StrLit(text.Value)
                    : descriptor.TypeName == "System.Char" &&
                      text.Value.Length > 0 &&
                      text.Value[0] is not ('\'' or '\\')
                        ? $"'{text.Value[0]}'"
                        : null;
            case FrmValue.Number number:
            {
                var value = number.Value;
                if (descriptor.IsEnum)
                    return $"({descriptor.TypeName}){(int)value}";
                return descriptor.TypeName switch
                {
                    "System.Boolean" => value != 0 ? "true" : "false",
                    "System.Drawing.Color" =>
                        $"VB7.WinForms.VbConvert.FromOle({(int)value})",
                    "System.Byte" or "System.SByte" or "System.Int16" or
                    "System.UInt16" or "System.Int32" or "System.UInt32" =>
                        ((long)value).ToString(CultureInfo.InvariantCulture),
                    "System.Int64" or "System.UInt64" =>
                        ((long)value).ToString(CultureInfo.InvariantCulture) + "L",
                    "System.Single" =>
                        value.ToString("R", CultureInfo.InvariantCulture) + "F",
                    "System.Double" =>
                        value.ToString("R", CultureInfo.InvariantCulture),
                    "System.Decimal" =>
                        value.ToString("R", CultureInfo.InvariantCulture) + "M",
                    "System.String" => StrLit(
                        value.ToString(CultureInfo.InvariantCulture)),
                    "System.Object" =>
                        value.ToString(CultureInfo.InvariantCulture),
                    _ => null,
                };
            }
            default:
                return null;
        }
    }

    /// <summary>OCX properties. With a type-library model the real
    /// wrapper is generated: extender properties (geometry twips,
    /// OLE colors, TabIndex, Enabled/Visible, Tag) go to the host,
    /// OCX properties assign through the typed facade, the .frx
    /// OleObjectBlob loads into the control first, and a Font block
    /// becomes a StdFont. Without a model the placeholder keeps the
    /// common surface and OCX-specific properties are not-mapped
    /// comments (never silent drops).</summary>
    private void ApplyOcxProperties(StringBuilder sb, ModuleAst module,
        FrmControl control, string pad)
    {
        var target = TargetExpr(module, control);
        var model = OcxModelFor(control);
        // Design-time persisted state first; text properties below
        // then override it, as in VB6.
        if (model is not null)
            EmitOcxFrxBlobs(sb, module, control, target, pad, model.Value.CoClass);
        foreach (var property in control.Properties)
        {
            var name = property.Name;
            if (property.IsBlock)
            {
                if (name.Equals("Font", StringComparison.OrdinalIgnoreCase))
                {
                    if (model is not null)
                        EmitOcxFont(sb, target, property, pad);
                    else
                        ApplyFont(sb, pad, target, property);
                }
                else
                    Unmapped(sb, pad, control, property);
                continue;
            }
            if (property.Value is FrmValue.FrxReference)
            {
                if (model is null)
                    sb.AppendLine(pad + $"// VB6 {control.Name}.{name} from .frx binary " +
                        $"({FrmSerializer.FormatValue(property.Value)}) not loaded " +
                        "(no type-library model; placeholder)");
                // With a model, EmitOcxFrxBlobs handled it above.
                continue;
            }
            // VB6 extender persistence (_ExtentX/_ExtentY/_Version/
            // _StockProps): geometry already comes from
            // Left/Top/Width/Height.
            if (name.StartsWith('_'))
            {
                sb.AppendLine(pad + $"// VB6 extender persistence {control.Name}.{name} = " +
                    $"{FrmSerializer.FormatValue(property.Value)} (not mapped)");
                continue;
            }
            switch (name.ToLowerInvariant())
            {
                case "left": case "top": case "width": case "height":
                case "backcolor": case "forecolor":
                case "tabindex": case "mousepointer":
                    sb.AppendLine(pad + $"{target}.{Canonical(name)} = {control.GetInt(name)};");
                    break;
                case "caption":
                    // Typed facade Caption when the OCX has one,
                    // else the host Caption (forwards if present).
                    sb.AppendLine(pad + $"{target}.Caption = " +
                        $"{StrLit(control.GetString(name) ?? "")};");
                    break;
                case "text":
                    if (model?.CoClass.FindProperty("Text") is
                        { CanPut: true } textProperty &&
                        !textProperty.IsIndexed)
                        sb.AppendLine(pad + $"{target}.Text = " +
                            $"{StrLit(control.GetString(name) ?? "")};");
                    else if (model is null)
                        sb.AppendLine(pad + $"{target}.Caption = " +
                            $"{StrLit(control.GetString(name) ?? "")};");
                    else
                        sb.AppendLine(pad +
                            $"{target}.TrySetMember(\"Text\", " +
                            $"{StrLit(control.GetString(name) ?? "")}); " +
                            "// late-bound (not in type library)");
                    break;
                case "enabled": case "visible": case "tabstop":
                    sb.AppendLine(pad + $"{target}.{Canonical(name)} = {BoolLit(control.GetBool(name))};");
                    break;
                case "tag":
                    sb.AppendLine(pad + $"{target}.Tag = {StrLit(control.GetString(name) ?? "")};");
                    break;
                case "tooltiptext":
                    sb.AppendLine(pad + $"__toolTip.SetToolTip({target}, {StrLit(control.GetString(name) ?? "")});");
                    break;
                case "index":
                case "vb7dock": case "vb7anchors": case "dock":
                    break; // Dock/Anchor emitted after the loop
                case "name":
                    sb.AppendLine(pad + $"{target}.Name = " +
                        $"{StrLit(control.GetString(name) ?? control.Name)};");
                    break;
                case "helpcontextid":
                    sb.AppendLine(pad +
                        $"{target}.HelpContextID = {control.GetInt(name)};");
                    break;
                case "dragmode":
                    sb.AppendLine(pad +
                        $"{target}.DragMode = {control.GetInt(name)};");
                    break;
                case "whatsthishelpid":
                    sb.AppendLine(pad + $"{target}.WhatsThisHelpID = " +
                        $"{BoolLit(control.GetBool(name))};");
                    break;
                case "container": case "parent":
                    // Container extender: parenting comes from the
                    // .frm nesting, never dispatched to the OCX.
                    break;
                default:
                {
                    var descriptor = model?.CoClass.FindProperty(name);
                    if (OcxPropertySync.IsVolatile(name))
                    {
                        // Volatile runtime state stored in the
                        // .frm (pre-snapshot sync pollution, e.g.
                        // fpSpread ActiveCol): never re-apply —
                        // setting it fails activation.
                        sb.AppendLine(pad +
                            $"// {control.Name}.{name}: volatile " +
                            "runtime state, stored value not applied");
                    }
                    else if (AxExtender.IsHostOnly(name))
                    {
                        sb.AppendLine(pad +
                            $"{target}.TrySetMember({StrLit(name)}, " +
                            $"{FrmValueLiteral(property)}); " +
                            "// extender: host, never dispatched");
                    }
                    else if (descriptor is { CanPut: true } or
                        { CanPutRef: true } &&
                        !descriptor.IsIndexed &&
                        OcxLiteral(model!.Value.Library, descriptor,
                            property) is { } literal)
                    {
                        sb.AppendLine(pad +
                            $"{target}.{AxWrapperGenerator.SanitizeIdentifier(descriptor.Name)} = {literal};");
                    }
                    else if (model is not null)
                    {
                        // Member exists on the control but not in
                        // the model (or value kind untyped): set it
                        // late-bound by name — never dropped.
                        sb.AppendLine(pad +
                            $"{target}.TrySetMember({StrLit(name)}, " +
                            $"{FrmValueLiteral(property)}); " +
                            "// late-bound; missing member logged+skipped");
                    }
                    else
                        Unmapped(sb, pad, control, property);
                    break;
                }
            }
        }
        EmitDockAnchors(sb, pad, target, control);
    }

    /// <summary>.frx blobs for one OCX control: a VB7 property bag
    /// becomes typed property assignments; an opaque VB6
    /// OleObjectBlob is embedded and loaded through
    /// IPersistStreamInit at run time. Other .frx properties
    /// (Picture etc.) stay documented-limit comments.</summary>
    private void EmitOcxFrxBlobs(StringBuilder sb, ModuleAst module,
        FrmControl control, string target, string pad, AxCoClass coclass)
    {
        foreach (var property in control.Properties)
        {
            if (property.Value is not FrmValue.FrxReference reference)
                continue;
            var key = module.Name + ":" + control.Name + ":" +
                      property.Name;
            if (!_frxBlobs.TryGetValue(key, out var blob))
            {
                sb.AppendLine(pad + $"// VB6 {control.Name}.{property.Name} = " +
                    $"{FrmSerializer.FormatValue(property.Value)}: .frx blob " +
                    "not found next to the .frm (not loaded)");
                continue;
            }
            if (FrxPropertyBag.TryParse(blob) is { } bag)
            {
                foreach (var (entryName, entryValue) in bag.Entries)
                {
                    if (OcxPropertySync.IsVolatile(entryName))
                        continue; // volatile runtime state: never re-apply
                    var descriptor = coclass.FindProperty(entryName);
                    if (AxExtender.Route(entryName,
                            descriptor is not null) !=
                        AxPropertyRoute.Ocx)
                    {
                        if (BagRawLiteral(entryValue) is { } raw0)
                            sb.AppendLine(pad +
                                $"{target}.TrySetMember({StrLit(entryName)}, {raw0}); // .frx property bag, extender/unknown");
                        continue;
                    }
                    if (descriptor is null || descriptor.IsIndexed ||
                        !(descriptor.CanPut || descriptor.CanPutRef))
                    {
                        if (BagRawLiteral(entryValue) is { } raw)
                            sb.AppendLine(pad +
                                $"{target}.TrySetMember({StrLit(entryName)}, {raw}); // .frx property bag, late-bound");
                        continue;
                    }
                    if (BagLiteral(descriptor, entryValue) is { } literal)
                        sb.AppendLine(pad +
                            $"{target}.{AxWrapperGenerator.SanitizeIdentifier(descriptor.Name)} = {literal}; // .frx property bag");
                    else if (BagRawLiteral(entryValue) is { } raw2)
                        sb.AppendLine(pad +
                            $"{target}.TrySetMember({StrLit(entryName)}, {raw2}); // .frx property bag, late-bound");
                }
            }
            else if (property.Name.Equals("OleObjectBlob",
                         StringComparison.OrdinalIgnoreCase))
            {
                sb.AppendLine(pad + $"{target}.LoadOcxBlob(" +
                    "System.Convert.FromBase64String(" +
                    $"{StrLit(Convert.ToBase64String(blob))})); " +
                    $"// .frx OleObjectBlob ({blob.Length} bytes)");
            }
            else
            {
                sb.AppendLine(pad + $"// VB6 {control.Name}.{property.Name} from .frx binary " +
                    $"({blob.Length} bytes) not loaded (opaque; documented limit)");
            }
            _ = reference;
        }
    }

    private void EmitOcxFont(StringBuilder sb, string target,
        FrmProperty font, string pad)
    {
        var name = font.GetSubString("Name") ?? "MS Sans Serif";
        var size = font.GetSubNumber("Size") ?? 8.25;
        var bold = (font.GetSubNumber("Bold") ??
                    ((font.GetSubNumber("Weight") ?? 400) >= 700 ? -1 : 0)) != 0;
        var italic = (font.GetSubNumber("Italic") ?? 0) != 0;
        var underline = (font.GetSubNumber("Underline") ?? 0) != 0;
        var strikethrough = (font.GetSubNumber("Strikethrough") ?? 0) != 0;
        sb.AppendLine(pad + $"{target}.SetOcxFont({StrLit(name)}, " +
            $"{size.ToString("R", CultureInfo.InvariantCulture)}, " +
            $"{BoolLit(bold)}, {BoolLit(italic)}, {BoolLit(underline)}, " +
            $"{BoolLit(strikethrough)});");
    }

    /// <summary>C# literal for a .frm value assigned to a typed OCX
    /// facade property; null when the value kind cannot be assigned
    /// (caller emits the not-mapped comment).</summary>
    private string? OcxLiteral(AxTypeLibrary library,
        AxProperty descriptor, FrmProperty property)
    {
        switch (property.Value)
        {
            case FrmValue.String text:
                return AxWrapperGenerator.CSharpTypeFor(
                           library, descriptor.Type) is
                       "string" or "object"
                    ? StrLit(text.Value)
                    : null;
            case FrmValue.Number number:
                // Enum-typed: named member literal when it matches.
                if (descriptor.Type.EnumName is not null &&
                    library.FindEnum(descriptor.Type.EnumName)
                        is not null)
                    return AxWrapperGenerator.Literal(library,
                        descriptor.Type, (int)number.Value);
                return NumberLiteral(descriptor.Type, number.Value);
            default:
                return null;
        }
    }

    private static string? BagRawLiteral(FrxValue value) =>
        value.Value switch
        {
            string text => StrLit(text),
            bool flag => flag ? "true" : "false",
            DateTime date =>
                $"new System.DateTime({date.Year}, {date.Month}, {date.Day}, {date.Hour}, {date.Minute}, {date.Second})",
            byte[] => null,
            IConvertible convertible => Convert.ToDouble(convertible,
                    CultureInfo.InvariantCulture)
                .ToString("R", CultureInfo.InvariantCulture),
            _ => null,
        };

    private string? BagLiteral(AxProperty descriptor, FrxValue value) =>
        value.Value switch
        {
            string text => descriptor.Type.CSharpType is "string" or
                           "object" ? StrLit(text) : null,
            bool flag => descriptor.Type.CSharpType == "bool"
                ? BoolLit(flag)
                : NumberLiteral(descriptor.Type, flag ? -1 : 0),
            DateTime date => descriptor.Type.CSharpType ==
                             "System.DateTime"
                ? $"new System.DateTime({date.Year}, {date.Month}, {date.Day}, {date.Hour}, {date.Minute}, {date.Second})"
                : null,
            byte[] => null, // opaque font/picture: documented limit
            IConvertible convertible => NumberLiteral(descriptor.Type,
                Convert.ToDouble(convertible,
                    CultureInfo.InvariantCulture)),
            _ => null,
        };

    private static string? NumberLiteral(AxType type, double value) =>
        type.CSharpType switch
        {
            "int" => ((int)value).ToString(CultureInfo.InvariantCulture),
            "long" => ((long)value).ToString(
                CultureInfo.InvariantCulture) + "L",
            "double" => value.ToString("R", CultureInfo.InvariantCulture),
            "bool" => value != 0 ? "true" : "false",
            "string" => "\"" + value.ToString(
                CultureInfo.InvariantCulture) + "\"",
            "decimal" => value.ToString("R",
                CultureInfo.InvariantCulture) + "m",
            "object" => value == Math.Truncate(value)
                ? ((int)value).ToString(CultureInfo.InvariantCulture)
                : value.ToString("R", CultureInfo.InvariantCulture),
            _ => null,
        };

    private void ApplyAlignment(StringBuilder sb, string pad, string target,
        FrmControl control)
    {
        var value = control.GetInt("Alignment") ?? 0;
        switch (control.ShortType)
        {
            case "Label":
                sb.AppendLine(pad + $"{target}.TextAlign = " + (value switch
                {
                    1 => "System.Drawing.ContentAlignment.MiddleRight",
                    2 => "System.Drawing.ContentAlignment.MiddleCenter",
                    _ => "System.Drawing.ContentAlignment.MiddleLeft",
                }) + ";");
                break;
            case "TextBox":
                sb.AppendLine(pad + $"{target}.TextAlign = " + (value switch
                {
                    1 => "System.Windows.Forms.HorizontalAlignment.Right",
                    2 => "System.Windows.Forms.HorizontalAlignment.Center",
                    _ => "System.Windows.Forms.HorizontalAlignment.Left",
                }) + ";");
                break;
            case "TabControl":
                sb.AppendLine(pad + $"{target}.Alignment = " +
                    "System.Windows.Forms.TabAlignment." +
                    EnumName(value, "Top", "Bottom", "Left", "Right") + ";");
                break;
            case "CheckBox":
            case "OptionButton":
                if (value == 1)
                    sb.AppendLine(pad + $"{target}.CheckAlign = System.Drawing.ContentAlignment.MiddleRight;");
                break;
        }
    }

    private void ApplyBorderStyle(StringBuilder sb, string pad, string target,
        FrmControl control)
    {
        var value = control.GetInt("BorderStyle") ?? 0;
        switch (control.ShortType)
        {
            case "Label":
            case "TextBox":
            case "PictureBox":
            case "Image":
                sb.AppendLine(pad + $"{target}.BorderStyle = " + (value == 1
                    ? "System.Windows.Forms.BorderStyle.FixedSingle"
                    : "System.Windows.Forms.BorderStyle.None") + ";");
                break;
            case "Shape":
            case "Line":
                sb.AppendLine(pad + $"{target}.BorderStyle = {value};");
                break;
            case "TreeView":
            case "ListView":
            case "RichTextBox":
            case "SplitContainer":
                sb.AppendLine(pad + $"{target}.BorderStyle = " +
                    "System.Windows.Forms.BorderStyle." +
                    EnumName(value, "None", "FixedSingle", "Fixed3D") + ";");
                break;
            case "Frame":
                if (value == 0)
                    sb.AppendLine(pad + $"// {control.Name}.BorderStyle = 0 (none): GroupBox always draws a border");
                break;
        }
    }

    private void ApplyMenuShortcut(StringBuilder sb, string pad, string target, int value)
    {
        // VB6 Shortcut enum (subset): 1-26 Ctrl+A..Z, 27-38 F1..F12,
        // 39-50 Ctrl+F1..F12, 51-62 Shift+F1..F12, 63-74 Ctrl+Shift+F1..F12.
        string? keys = value switch
        {
            >= 1 and <= 26 =>
                $"System.Windows.Forms.Keys.Control | System.Windows.Forms.Keys.{(char)('A' + value - 1)}",
            >= 27 and <= 38 => $"System.Windows.Forms.Keys.F{value - 26}",
            >= 39 and <= 50 =>
                $"System.Windows.Forms.Keys.Control | System.Windows.Forms.Keys.F{value - 38}",
            >= 51 and <= 62 =>
                $"System.Windows.Forms.Keys.Shift | System.Windows.Forms.Keys.F{value - 50}",
            >= 63 and <= 74 =>
                $"System.Windows.Forms.Keys.Control | System.Windows.Forms.Keys.Shift | System.Windows.Forms.Keys.F{value - 62}",
            _ => null,
        };
        if (keys is not null)
            sb.AppendLine(pad + $"{target}.ShortcutKeys = {keys};");
        else if (value != 0)
            sb.AppendLine(pad + $"// VB6 menu Shortcut = {value} not mapped");
    }

    // ---- event wiring ----------------------------------------------------

    private static readonly HashSet<string> KnownVbEvents =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "Click", "DblClick", "Change", "KeyDown", "KeyUp", "KeyPress",
            "MouseDown", "MouseUp", "MouseMove", "GotFocus", "LostFocus",
            "DragDrop", "DragOver", "Validate", "Load", "Unload",
            "QueryUnload", "Initialize", "Terminate", "Resize",
            "Activate", "Deactivate", "Paint", "Timer", "Scroll",
            "DropDown", "LinkOpen", "LinkClose", "LinkError",
            "LinkNotify", "LinkExecute", "OLEStartDrag", "OLEDragOver",
            "OLEDragDrop", "OLECompleteDrag", "OLEGiveFeedback",
            "OLESetData", "AfterColEdit", "BeforeColEdit", "RowColChange",
            "SelChange", "HeadClick", "Error", "AfterDelete",
            "BeforeDelete", "AfterInsert", "BeforeInsert", "AfterUpdate",
            "BeforeUpdate", "ChangeComplete", "WillChangeData",
            "CurrentCellChanged", "KeyPressEvent",
            // .NET control events (WinForms names as handler suffixes)
            "AfterSelect", "AfterCheck", "BeforeSelect", "BeforeCheck",
            "NodeMouseClick", "NodeMouseDoubleClick",
            "SelectedIndexChanged", "ItemCheck", "ItemChecked",
            "ColumnClick", "ItemActivate", "Selected", "Deselecting",
            "ValueChanged", "CloseUp", "SelectionChanged", "LinkClicked",
            "DateSelected", "DateChanged", "SplitterMoved",
            "SplitterMoving", "ItemClicked", "CheckedChanged",
            "BalloonTipClicked", "BalloonTipClosed", "MouseClick",
            "MouseDoubleClick", "HelpRequest",
        };

    /// <summary>VB6 event -> WinForms event name for a control type,
    /// or null when unmapped.</summary>
    private static string? WinFormsEvent(string shortType, string vbEvent) =>
        vbEvent.ToLowerInvariant() switch
        {
            "click" => "Click",
            "dblclick" => "DoubleClick",
            "keydown" => "KeyDown",
            "keyup" => "KeyUp",
            "keypress" => "KeyPress",
            "mousedown" => "MouseDown",
            "mouseup" => "MouseUp",
            "mousemove" => "MouseMove",
            "gotfocus" => "GotFocus",
            "lostfocus" => "LostFocus",
            "resize" => "Resize",
            "change" => shortType switch
            {
                "TextBox" or "ComboBox" or "Label" or "RichTextBox" =>
                    "TextChanged",
                "CheckBox" or "OptionButton" => "CheckedChanged",
                "HScrollBar" or "VScrollBar" or "NumericUpDown" or
                "DateTimePicker" or "TrackBar" => "ValueChanged",
                _ => null,
            },
            "scroll" => shortType is "HScrollBar" or "VScrollBar" or
                "TrackBar" ? "Scroll" : null,
            // .NET events pass through under their WinForms name.
            "afterselect" => "AfterSelect",
            "aftercheck" => "AfterCheck",
            "beforeselect" => "BeforeSelect",
            "beforecheck" => "BeforeCheck",
            "nodemouseclick" => "NodeMouseClick",
            "nodemousedoubleclick" => "NodeMouseDoubleClick",
            "selectedindexchanged" => "SelectedIndexChanged",
            "itemcheck" => "ItemCheck",
            "itemchecked" => "ItemChecked",
            "columnclick" => "ColumnClick",
            "itemactivate" => "ItemActivate",
            "selected" => "Selected",
            "deselecting" => "Deselecting",
            "valuechanged" => "ValueChanged",
            "closeup" => "CloseUp",
            "selectionchanged" => "SelectionChanged",
            "linkclicked" => "LinkClicked",
            "dateselected" => "DateSelected",
            "datechanged" => "DateChanged",
            "splittermoved" => "SplitterMoved",
            "splittermoving" => "SplitterMoving",
            "itemclicked" => "ItemClicked",
            "checkedchanged" => "CheckedChanged",
            "balloontipclicked" => "BalloonTipClicked",
            "balloontipclosed" => "BalloonTipClosed",
            "mouseclick" => "MouseClick",
            "mousedoubleclick" => "MouseDoubleClick",
            "helprequest" => shortType.EndsWith("Dialog")
                ? "HelpRequest" : "HelpRequested",
            "dropdown" => shortType == "ComboBox" ? "DropDown" : null,
            "timer" => shortType == "Timer" ? "Tick" : null,
            "paint" => shortType is "PictureBox" or "Form" ? "Paint" : null,
            "load" => shortType == "Form" ? "Load" : null,
            "unload" or "queryunload" => shortType == "Form" ? "FormClosing" : null,
            "terminate" => shortType == "Form" ? "FormClosed" : null,
            "activate" => shortType == "Form" ? "Activated" : null,
            "deactivate" => shortType == "Form" ? "Deactivate" : null,
            _ => null,
        };

    private void GenEventWiring(StringBuilder sb, ModuleAst module,
        FrmDocument designer, int indent)
    {
        var pad = Pad(indent);
        // Longest control name first so cmdAdd_Click matches cmdAdd,
        // not a shorter cmd control; "Form" is the form itself.
        var names = DistinctControls(designer)
            .Select(c => (Name: c.Name, ShortType: c.ShortType,
                Control: (FrmControl?)c))
            .Append((Name: "Form", ShortType: "Form",
                Control: (FrmControl?)null))
            .OrderByDescending(n => n.Name.Length)
            .ToList();

        var handlers = new List<(ProcDecl Proc, string ControlName,
            string ShortType, string VbEvent, FrmControl? Control)>();
        foreach (var proc in module.Procs.Where(p => p.Kind == ProcKind.Sub))
        {
            foreach (var (controlName, shortType, control) in names)
            {
                if (!proc.Name.StartsWith(controlName + "_",
                        StringComparison.OrdinalIgnoreCase))
                    continue;
                var vbEvent = proc.Name[(controlName.Length + 1)..];
                // Custom .NET controls: any event the type declares
                // (metadata) is a handler. OCX controls: any suffix
                // is accepted as a handler; with a type-library
                // model the OCX events wire to the typed wrapper
                // events, without one only common WinForms events
                // wire on the placeholder (see below).
                var isCustomEvent = control is not null &&
                    CustomInfoFor(control) is { } info &&
                    info.Events.Any(e => e.Equals(vbEvent,
                        StringComparison.OrdinalIgnoreCase));
                var isOcxHandler = control is not null && IsOcx(control);
                if (!KnownVbEvents.Contains(vbEvent) &&
                    !isCustomEvent && !isOcxHandler)
                    break;
                if (vbEvent.Equals("Initialize", StringComparison.OrdinalIgnoreCase) &&
                    shortType == "Form")
                    break; // called directly from the constructor
                handlers.Add((proc, controlName, shortType, vbEvent, control));
                break;
            }
        }

        // VB6 order: QueryUnload before Unload.
        handlers = handlers
            .OrderBy(h => h.VbEvent.Equals("QueryUnload",
                StringComparison.OrdinalIgnoreCase) ? 0 : 1)
            .ToList();

        foreach (var (proc, controlName, shortType, vbEvent, control) in handlers)
        {
            string? winEvent;
            if (control is not null &&
                CustomControlType.IsCustom(control.TypeName) &&
                CustomInfoFor(control)?.FindEvent(vbEvent) is
                    { } customEvent &&
                customEvent.Parameters.Count > 0)
            {
                // Full delegate signature: pass the real sender /
                // EventArgs (and any other parameters) through.
                var customArraySize = ControlArraySize(module,
                    controlName);
                if (customArraySize > 0)
                {
                    var elements = designer.AllControls()
                        .Where(c => string.Equals(c.Name,
                                    controlName,
                                    StringComparison
                                        .OrdinalIgnoreCase) &&
                                    c.Index is not null)
                        .OrderBy(c => c.Index);
                    foreach (var element in elements)
                        WireCustomEvent(sb, pad, module, proc,
                            $"{controlName}[{element.Index}]",
                            customEvent, element.Index);
                }
                else
                {
                    WireCustomEvent(sb, pad, module, proc,
                        controlName, customEvent, null);
                }
                continue;
            }
            if (control is not null &&
                CustomControlType.IsCustom(control.TypeName))
            {
                // Real .NET event names pass through; VB6 spellings
                // map (DblClick -> DoubleClick, Change -> the
                // type's own Change/ValueChanged/TextChanged).
                var info = CustomInfoFor(control);
                winEvent = vbEvent.ToLowerInvariant() switch
                {
                    "dblclick" => "DoubleClick",
                    "change" when info is not null &&
                        info.Events.Any(e => e.Equals("Change",
                            StringComparison.OrdinalIgnoreCase)) => "Change",
                    "change" => "TextChanged",
                    _ => info?.Events.FirstOrDefault(e => e.Equals(vbEvent,
                        StringComparison.OrdinalIgnoreCase)) ?? vbEvent,
                };
            }
            else if (control is not null && IsOcx(control))
            {
                // Real hosting: an event in the type library wires
                // to the generated wrapper's typed event. Events
                // the OCX does not declare fall back to the common
                // WinForms events of the host/placeholder; anything
                // else stays unwired with a comment (never a
                // silent drop).
                if (OcxModelFor(control) is { } model &&
                    model.CoClass.FindEvent(vbEvent) is { } axEvent)
                {
                    var ocxArraySize = ControlArraySize(module,
                        controlName);
                    if (ocxArraySize > 0)
                    {
                        var elements = designer.AllControls()
                            .Where(c => string.Equals(c.Name,
                                        controlName,
                                        StringComparison
                                            .OrdinalIgnoreCase) &&
                                        c.Index is not null)
                            .OrderBy(c => c.Index);
                        foreach (var element in elements)
                            WireOcxEvent(sb, pad, module, proc,
                                $"{controlName}[{element.Index}]",
                                model.Library, model.CoClass,
                                axEvent, element.Index);
                    }
                    else
                    {
                        WireOcxEvent(sb, pad, module, proc, controlName,
                            model.Library, model.CoClass,
                            axEvent, null);
                    }
                    continue;
                }
                winEvent = WinFormsEvent(shortType, vbEvent);
                if (winEvent is null)
                {
                    sb.AppendLine(pad + $"// {proc.Name}: OCX event " +
                        $"{vbEvent} on {controlName} not wired " +
                        (OcxModelFor(control) is null
                            ? "(no type-library model; placeholder)"
                            : "(not in the type library)"));
                    continue;
                }
            }
            else
            {
                winEvent = WinFormsEvent(shortType, vbEvent)
                    ?? throw new CompileException(
                        $"Event handler {proc.Name}: VB6 {vbEvent} event on " +
                        $"{controlName} ({shortType}) is not mapped to WinForms yet");
            }
            var arraySize = shortType == "Form"
                ? 0 : ControlArraySize(module, controlName);
            if (arraySize > 0)
            {
                var elements = designer.AllControls()
                    .Where(c => string.Equals(c.Name, controlName,
                                StringComparison.OrdinalIgnoreCase) && c.Index is not null)
                    .OrderBy(c => c.Index);
                foreach (var element in elements)
                    WireOne(sb, pad, module, proc, $"{controlName}[{element.Index}]",
                        winEvent, vbEvent, element.Index);
            }
            else
            {
                var target = shortType == "Form" ? "this" : controlName;
                WireOne(sb, pad, module, proc, target, winEvent, vbEvent, null);
            }
        }
    }

    /// <summary>Wire a VB6 handler to a typed OCX wrapper event,
    /// converting argument types and writing ByRef parameters back
    /// (e.g. Cancel As Integer in a BeforeUpdate-style event).</summary>
    private void WireOcxEvent(StringBuilder sb, string pad,
        ModuleAst module, ProcDecl proc, string target,
        AxTypeLibrary library, AxCoClass coclass, AxEvent axEvent,
        int? arrayIndex)
    {
        var member = AxWrapperGenerator.SanitizeIdentifier(
            AxWrapperGenerator.EventMemberName(coclass, axEvent));
        var lambdaParams = string.Join(", ",
            axEvent.Params.Select((param, i) =>
                (param.Type.ByRef ? "ref " : "") +
                AxWrapperGenerator.CSharpTypeFor(library, param.Type) +
                $" __e{i}"));
        var parms = proc.Params.ToList();
        var args = new List<string>();
        if (arrayIndex is { } index)
        {
            if (parms.Count == 0 ||
                parms[0].Type.Kind is not (VbTypeKind.Integer or
                                           VbTypeKind.Long))
                throw new CompileException(
                    $"Control-array handler {proc.Name} must take " +
                    "Index As Integer first");
            args.Add(index.ToString(CultureInfo.InvariantCulture));
            parms = parms.Skip(1).ToList();
        }
        sb.AppendLine(pad + $"{target}.{member} += ({lambdaParams}) => {{");
        var writeBacks = new List<string>();
        for (var i = 0; i < parms.Count; i++)
        {
            var param = parms[i];
            if (i >= axEvent.Params.Count)
            {
                args.Add(DefaultValue(param.Type));
                continue;
            }
            var converted = ConvertEventArg($"__e{i}", param.Type);
            if (ParamNeedsRef(proc, module, param) &&
                axEvent.Params[i].Type.ByRef)
            {
                sb.AppendLine(pad + $"    {CsType(param.Type)} __h{i} = {converted};");
                args.Add($"ref __h{i}");
                writeBacks.Add(pad + $"    __e{i} = " +
                    ConvertEventArgBack($"__h{i}",
                        axEvent.Params[i].Type) + ";");
            }
            else
            {
                args.Add(converted);
            }
        }
        sb.AppendLine(pad + $"    {proc.Name}({string.Join(", ", args)});");
        foreach (var writeBack in writeBacks)
            sb.AppendLine(writeBack);
        sb.AppendLine(pad + "};");
    }

    private static string ConvertEventArg(string code, VbType target) =>
        target.Kind switch
        {
            VbTypeKind.Integer => $"(short)({code})",
            VbTypeKind.Single => $"(float)({code})",
            VbTypeKind.Byte => $"(byte)({code})",
            _ => code,
        };

    private static string ConvertEventArgBack(string code, AxType target) =>
        target.ScalarCSharpType switch
        {
            "double" => $"(double)({code})",
            _ => code,
        };

    /// <summary>Wire a handler to a custom .NET control event with
    /// its real delegate parameters (sender, custom EventArgs, …).
    /// Handler parameters beyond the delegate's get defaults;
    /// ByRef handler parameters write back.</summary>
    private void WireCustomEvent(StringBuilder sb, string pad,
        ModuleAst module, ProcDecl proc, string target,
        CustomEventInfo customEvent, int? arrayIndex)
    {
        var parms = proc.Params.ToList();
        var args = new List<string>();
        if (arrayIndex is { } index)
        {
            if (parms.Count == 0 ||
                parms[0].Type.Kind is not (VbTypeKind.Integer or
                                           VbTypeKind.Long))
                throw new CompileException(
                    $"Control-array handler {proc.Name} must take " +
                    "Index As Integer first");
            args.Add(index.ToString(CultureInfo.InvariantCulture));
            parms = parms.Skip(1).ToList();
        }
        var lambdaParams = string.Join(", ",
            customEvent.Parameters.Select((param, i) =>
                (param.IsByRef || param.IsOut ? "ref " : "") +
                CustomValueCodec.CSharpTypeName(param.TypeName) +
                $" __e{i}"));
        sb.AppendLine(pad +
            $"{target}.{customEvent.Name} += ({lambdaParams}) => {{");
        var writeBacks = new List<string>();
        for (var i = 0; i < parms.Count; i++)
        {
            var param = parms[i];
            if (i >= customEvent.Parameters.Count)
            {
                args.Add(DefaultValue(param.Type));
                continue;
            }
            var converted = ConvertEventArg($"__e{i}", param.Type);
            if (ParamNeedsRef(proc, module, param) &&
                (customEvent.Parameters[i].IsByRef ||
                 customEvent.Parameters[i].IsOut))
            {
                sb.AppendLine(pad +
                    $"    {CsType(param.Type)} __h{i} = {converted};");
                args.Add($"ref __h{i}");
                writeBacks.Add(pad +
                    $"    __e{i} = ({CustomValueCodec.CSharpTypeName(customEvent.Parameters[i].TypeName)})__h{i};");
            }
            else
            {
                args.Add(converted);
            }
        }
        sb.AppendLine(pad +
            $"    {proc.Name}({string.Join(", ", args)});");
        foreach (var writeBack in writeBacks)
            sb.AppendLine(writeBack);
        sb.AppendLine(pad + "};");
    }

    private void WireOne(StringBuilder sb, string pad, ModuleAst module,
        ProcDecl proc, string target, string winEvent, string vbEvent,
        int? arrayIndex)
    {
        var parms = proc.Params.ToList();
        var args = new List<string>();
        if (arrayIndex is { } index)
        {
            // Control-array handler: first parameter is Index.
            if (parms.Count == 0 || parms[0].Type.Kind != VbTypeKind.Integer &&
                parms[0].Type.Kind != VbTypeKind.Long)
                throw new CompileException(
                    $"Control-array handler {proc.Name} must take Index As Integer first");
            args.Add(index.ToString(CultureInfo.InvariantCulture));
            parms = parms.Skip(1).ToList();
        }

        string Call() => $"{proc.Name}({string.Join(", ", args)})";
        // VB6 Integer is C# short: adapt event argument types.
        string IntArg(ParamDecl param, string code) =>
            param.Type.Kind == VbTypeKind.Integer ? $"(short)({code})" : code;
        switch (vbEvent.ToLowerInvariant())
        {
            case "keypress":
            {
                if (parms.Count == 0) break;
                if (ParamNeedsRef(proc, module, parms[0]))
                {
                    sb.AppendLine(pad + $"{target}.{winEvent} += (s, e) => {{");
                    sb.AppendLine(pad + $"    {CsType(parms[0].Type)} __keyAscii = {IntArg(parms[0], "e.KeyChar")};");
                    args.Add("ref __keyAscii");
                    sb.AppendLine(pad + $"    {Call()};");
                    sb.AppendLine(pad + "    e.KeyChar = (char)__keyAscii;");
                    sb.AppendLine(pad + "    if (__keyAscii == 0) e.Handled = true;");
                    sb.AppendLine(pad + "};");
                    return;
                }
                args.Add(IntArg(parms[0], "e.KeyChar"));
                break;
            }
            case "keydown":
            case "keyup":
            {
                // VB6 KeyCode/Shift; Shift bits: 1 Shift, 2 Ctrl, 4 Alt.
                const string shift = "((e.Shift ? 1 : 0) | (e.Control ? 2 : 0) | (e.Alt ? 4 : 0))";
                if (parms.Count > 0) args.Add(IntArg(parms[0], "(int)e.KeyCode"));
                if (parms.Count > 1) args.Add(IntArg(parms[1], shift));
                break;
            }
            case "mousedown":
            case "mouseup":
            case "mousemove":
            {
                // VB6 Button: 1 left, 2 right, 4 middle; X/Y in twips.
                const string button =
                    "(e.Button == System.Windows.Forms.MouseButtons.Left ? 1 : " +
                    "e.Button == System.Windows.Forms.MouseButtons.Right ? 2 : " +
                    "e.Button == System.Windows.Forms.MouseButtons.Middle ? 4 : 0)";
                const string shift =
                    "((System.Windows.Forms.Control.ModifierKeys & System.Windows.Forms.Keys.Shift) != 0 ? 1 : 0) | " +
                    "((System.Windows.Forms.Control.ModifierKeys & System.Windows.Forms.Keys.Control) != 0 ? 2 : 0) | " +
                    "((System.Windows.Forms.Control.ModifierKeys & System.Windows.Forms.Keys.Alt) != 0 ? 4 : 0)";
                if (parms.Count > 0) args.Add(IntArg(parms[0], button));
                if (parms.Count > 1) args.Add(IntArg(parms[1], $"({shift})"));
                if (parms.Count > 2) args.Add(IntArg(parms[2], "(e.X * 15)"));
                if (parms.Count > 3) args.Add(IntArg(parms[3], "(e.Y * 15)"));
                break;
            }
            case "unload":
            case "queryunload":
            {
                if (parms.Count == 0) break;
                sb.AppendLine(pad + $"{target}.{winEvent} += (s, e) => {{");
                sb.AppendLine(pad + $"    {CsType(parms[0].Type)} __cancel = 0;");
                args.Add(ParamNeedsRef(proc, module, parms[0])
                    ? "ref __cancel" : "__cancel");
                if (vbEvent.Equals("QueryUnload", StringComparison.OrdinalIgnoreCase) &&
                    parms.Count > 1)
                    args.Add("0"); // UnloadMode: 0 = vbFormControlMenu (approx.)
                sb.AppendLine(pad + $"    {Call()};");
                sb.AppendLine(pad + "    if (__cancel != 0) e.Cancel = true;");
                sb.AppendLine(pad + "};");
                return;
            }
            default:
            {
                // Parameterless VB6 events (Click, Load, Timer, ...).
                // Extra declared parameters get VB6-ish defaults.
                foreach (var param in parms)
                    args.Add(DefaultValue(param.Type));
                break;
            }
        }
        sb.AppendLine(pad + $"{target}.{winEvent} += (s, e) => {Call()};");
    }
}
