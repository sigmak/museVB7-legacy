using System.Diagnostics;
using System.Text.RegularExpressions;
using VB7.Compiler;
using VB7.Compiler.ActiveX;

namespace VB7.Designer;

// ---------------------------------------------------------------------
// Designer document session (roadmap phase 3B) — the headless core.
//
// One session edits one .frm: an FrmDocument tree (designer section)
// plus the verbatim code section. All geometry is twips internally,
// exactly as stored in the file; the WinForms shell converts to
// pixels for display only. Saving goes through FrmSerializer, so the
// file stays VB6-format compatible and the code section round-trips
// byte-for-byte unless a handler stub / rename deliberately edits it.
//
// No WinForms (or any UI) dependency: selection, palette add, move /
// resize with grid snap, typed property editing, z-order, snapshot
// undo/redo, event-handler stubs, and the vb7c compile command are
// all plain logic, unit-tested headless (tests/VB7.DesignerCheck).
// ---------------------------------------------------------------------

/// <summary>Control bounds in twips, as stored in the .frm file.</summary>
public readonly record struct TwipRect(int Left, int Top, int Width, int Height)
{
    public int Right => Left + Width;
    public int Bottom => Top + Height;
}

/// <summary>One Object Inspector row: descriptor + current display
/// text. Enabled=false greys the row (Anchors while Dock is set:
/// Dock overrides Anchors, WinForms rule).</summary>
public sealed record PropertyRow(
    PropertyDescriptor Descriptor, string Text, bool IsSet,
    bool Enabled = true);

/// <summary>One Events-tab row.</summary>
public sealed record EventRow(
    EventDescriptor Descriptor, string HandlerName, bool Exists);

/// <summary>A constructed vb7c invocation (compile / compile+run).</summary>
public sealed record CompileCommand(
    string FileName, IReadOnlyList<string> Arguments, string InputPath,
    string OutputDirectory, string? ExpectedExePath)
{
    public string DisplayText =>
        FileName + " " + string.Join(" ",
            Arguments.Select(a => a.Contains(' ') ? $"\"{a}\"" : a));
}

public sealed class DesignerSession
{
    private string _savedText;
    private readonly List<FrmControl> _selection = new();
    // Undo snapshots carry the .frx bytes too: an OCX property-page
    // sync edits .frm lines and .frx blobs as one step, and undo
    // must restore both (2026-12-14).
    private readonly List<(string Text, byte[]? Frx)> _undoStack =
        new();
    private readonly List<(string Text, byte[]? Frx)> _redoStack =
        new();
    // Sibling .frx contents (OleObjectBlob / Picture / property-bag
    // blobs referenced from the .frm). Loaded on open, appended to
    // by OCX read-back sync, written beside the .frm on save.
    private byte[]? _frxBytes;
    private byte[]? _savedFrxBytes;
    private int _transactionDepth;
    private const int UndoLimit = 50;
    // Design-time lock (VB6 "Lock Controls"): locked controls can
    // be selected/inspected/deleted but not drag-moved or resized.
    // IDE state only, never written to the .frm (VB6 does not
    // persist it either), keyed by control name.
    private readonly HashSet<string> _lockedNames =
        new(StringComparer.OrdinalIgnoreCase);
    // OCX properties whose stored value failed to apply at
    // design time (fpSpread TypeOwnerDrawStyle, HRESULT
    // 0x8000FFFF: a cell-type-dependent setter the control
    // refuses for the current cell). Remembered per control so
    // read-back sync never re-persists/re-dirties them on every
    // property-page/verb close. IDE state only, never saved;
    // an explicit inspector edit of the property clears it.
    private readonly HashSet<string> _ocxUnappliable =
        new(StringComparer.OrdinalIgnoreCase);
    // Live OCX state changed outside a property-page/verb dialog
    // (IPropertyNotifySink OnChanged with an unknown/hidden
    // dispid, IAdviseSink data change) in a way that cannot be
    // read back into one .frm line: the document is dirty until
    // saved (save persists the model + .frx; the next dialog
    // sync captures the blob). Keyed by control name, IDE state
    // only. Known eligible dispids sync into the model instead
    // (SyncOcxPropertyByDispId) and dirty via serialization.
    private readonly HashSet<string> _ocxLiveDirty =
        new(StringComparer.OrdinalIgnoreCase);

    private static string UnappliableKey(FrmControl control,
        string name) => control.Name + "\n" + name;

    /// <summary>Record that applying the stored value of an OCX
    /// property failed at design time. Sync then excludes it
    /// (not read, not persisted) instead of re-syncing and
    /// re-dirtying the document on every menu action.</summary>
    public void NoteOcxApplyFailure(FrmControl control,
        string name) =>
        _ocxUnappliable.Add(UnappliableKey(control, name));

    public bool IsOcxUnappliable(FrmControl control,
        string name) =>
        _ocxUnappliable.Contains(UnappliableKey(control, name));

    private IReadOnlySet<string> OcxSyncExcluded(
        FrmControl control)
    {
        var excluded = new HashSet<string>(
            StringComparer.OrdinalIgnoreCase);
        var prefix = control.Name + "\n";
        foreach (var key in _ocxUnappliable)
            if (key.StartsWith(prefix,
                    StringComparison.OrdinalIgnoreCase))
                excluded.Add(key[prefix.Length..]);
        return excluded;
    }

    private DesignerSession(FrmDocument document, string? filePath,
        SourceFormat? format = null, byte[]? frxBytes = null)
    {
        Document = document;
        FilePath = filePath;
        _frxBytes = frxBytes;
        _savedFrxBytes = frxBytes;
        _savedText = FrmSerializer.Serialize(document);
        Format = format ?? SourceFormat.Default;
        _savedFormat = Format;
        _selection.Add(document.Root);
    }

    /// <summary>On-disk encoding + line endings of this .frm,
    /// detected on open and preserved on save (a CP949/CRLF legacy
    /// form stays CP949/CRLF). Changing it (status-bar conversion
    /// menus) marks the document dirty until saved.</summary>
    public SourceFormat Format { get; private set; }

    private SourceFormat _savedFormat;

    public void SetFormat(SourceFormat format)
    {
        if (format == Format) return;
        Format = format;
        RaiseChanged();
    }

    public FrmDocument Document { get; private set; }
    public string? FilePath { get; private set; }

    /// <summary>Grid size for snapping, in twips (120 = 8px at 96 DPI,
    /// the VB6 default grid).</summary>
    public int GridTwips { get; set; } = 120;
    public bool SnapEnabled { get; set; } = true;

    /// <summary>Raised after any model or selection change.</summary>
    public event Action? Changed;

    /// <summary>Custom .NET control descriptors available to this
    /// form (from the project's references; set by the IDE shell /
    /// ProjectSession). Drives inspector rows, events, tray vs
    /// canvas placement, and canvas rendering. Empty when the form
    /// is opened standalone — custom controls then render as
    /// placeholders with generic rows.</summary>
    public IReadOnlyList<CustomControlInfo> CustomControls { get; set; } =
        Array.Empty<CustomControlInfo>();

    public CustomControlInfo? CustomInfoFor(FrmControl control)
    {
        if (!CustomControlType.TryParse(control.TypeName,
                out var assembly, out var fullType))
            return null;
        return CustomControls.FirstOrDefault(i =>
                   i.AssemblyName.Equals(assembly,
                       StringComparison.OrdinalIgnoreCase) &&
                   i.FullTypeName.Equals(fullType,
                       StringComparison.OrdinalIgnoreCase))
               ?? CustomControls.FirstOrDefault(i =>
                   i.FullTypeName.Equals(fullType,
                       StringComparison.OrdinalIgnoreCase));
    }

    public bool IsCustomNonVisual(FrmControl control) =>
        CustomInfoFor(control) is { IsVisual: false };

    /// <summary>OCX type-library models available to this form
    /// (from the project's OCX references, read on Windows by
    /// AxTypeLibReader; set by the IDE shell / ProjectSession).
    /// Drives real-control hosting on the canvas, inspector rows and
    /// event stubs. Empty when the form is opened standalone or off
    /// Windows — OCX controls then render as placeholders with the
    /// reason, and keep the common property/event rows.</summary>
    public IReadOnlyList<AxTypeLibrary> ActiveXTypeLibraries { get; set; } =
        Array.Empty<AxTypeLibrary>();

    /// <summary>Why OCX references produced no model (from
    /// ProjectSession). The canvas puts the matching entry on the
    /// placeholder instead of a generic rectangle.</summary>
    public IReadOnlyList<string> ActiveXDiagnostics { get; set; } =
        Array.Empty<string>();

    public (AxTypeLibrary Library, AxCoClass CoClass)? ActiveXInfoFor(
        FrmControl control) =>
        CustomControlType.IsExternalOcxType(control.TypeName) &&
        !CustomControlType.IsCustom(control.TypeName)
            ? AxModelLookup.Find(ActiveXTypeLibraries, control.TypeName)
            : null;

    // ---- opening / creating -------------------------------------------

    public static DesignerSession Open(string path)
    {
        var (text, format) = SourceText.ReadFile(path);
        var fullPath = Path.GetFullPath(path);
        var frxPath = FrxPathFor(fullPath);
        var frxBytes = File.Exists(frxPath)
            ? File.ReadAllBytes(frxPath)
            : null;
        return new DesignerSession(
            FrmParser.Parse(text), fullPath, format, frxBytes);
    }

    /// <summary>Sibling .frx path for a .frm path (VB6 layout).</summary>
    public static string FrxPathFor(string frmPath) =>
        Path.ChangeExtension(frmPath, ".frx");

    /// <summary>The .frx file name .frm references use
    /// ("Form1.frx"): the name already referenced in the document
    /// when present, else the form file's base name.</summary>
    public string FrxFileName
    {
        get
        {
            foreach (var control in Document.AllControls()
                         .Prepend(Document.Root))
                foreach (var property in control.Properties)
                    if (property.Value is FrmValue.FrxReference r)
                        return r.File;
            var baseName = FilePath is not null
                ? Path.GetFileNameWithoutExtension(FilePath)
                : Document.Name;
            return baseName + ".frx";
        }
    }

    /// <summary>Current .frx bytes (null when the form has no
    /// .frx yet). Exposed for tests/diagnostics; edits go through
    /// SyncOcxProperties.</summary>
    public byte[]? FrxBytes => _frxBytes;

    /// <summary>Resolve a stored .frx reference to its blob bytes
    /// (sliced to the next referenced offset / EOF, the VB6 rule).
    /// Null when there is no .frx or the offset is out of range.</summary>
    public byte[]? ReadFrxBlob(FrmProperty property)
    {
        if (_frxBytes is null ||
            property.Value is not FrmValue.FrxReference reference ||
            FrxFile.ParseOffset(reference.Offset) is not { } offset)
            return null;
        return FrxFile.ReadBlob(_frxBytes, offset,
            FrxFile.ReferencedOffsets(Document));
    }

    public static DesignerSession FromSource(string source, string? filePath = null) =>
        new(FrmParser.Parse(source), filePath);

    /// <summary>A new empty form, VB6-default shaped.</summary>
    public static DesignerSession NewForm(string name = "Form1")
    {
        var root = new FrmControl("VB.Form", name);
        root.SetProperty("Caption", new FrmValue.String(name));
        root.SetProperty("ClientHeight", FrmValue.Number.Of(3600));
        root.SetProperty("ClientLeft", FrmValue.Number.Of(0));
        root.SetProperty("ClientTop", FrmValue.Number.Of(0));
        root.SetProperty("ClientWidth", FrmValue.Number.Of(4800));
        var doc = new FrmDocument
        {
            Root = root,
            Code = $"Attribute VB_Name = \"{name}\"\nOption Explicit\n",
        };
        return new DesignerSession(doc, null);
    }

    // ---- dirty / save ---------------------------------------------------

    /// <summary>Dirty = current serialization differs from last
    /// save, or live OCX state changed in a way not yet read
    /// back into the model (NoteOcxLiveChange). Undoing back to
    /// the saved state clears the serialization part for free.</summary>
    public bool IsDirty =>
        _ocxLiveDirty.Count > 0 ||
        FrmSerializer.Serialize(Document) != _savedText ||
        Format != _savedFormat ||
        !FrxEqual(_frxBytes, _savedFrxBytes);

    private static bool FrxEqual(byte[]? a, byte[]? b) =>
        a is null ? b is null
        : b is not null && a.AsSpan().SequenceEqual(b);

    public string SaveToString() => FrmSerializer.Serialize(Document);

    public void Save(string? path = null)
    {
        var target = path ?? FilePath
            ?? throw new InvalidOperationException(
                "No file path yet; pass one to Save(path).");
        SourceText.WriteFile(target, SaveToString(), Format);
        FilePath = Path.GetFullPath(target);
        // .frx blobs (OleObjectBlob/Picture/bag) live beside the
        // .frm; write them whenever they changed (or the file is
        // missing, e.g. Save As to a new folder).
        if (_frxBytes is not null &&
            (!FrxEqual(_frxBytes, _savedFrxBytes) ||
             !File.Exists(FrxPathFor(FilePath))))
            File.WriteAllBytes(FrxPathFor(FilePath), _frxBytes);
        _savedFrxBytes = _frxBytes;
        _savedText = SaveToString();
        _savedFormat = Format;
        _ocxLiveDirty.Clear();
        RaiseChanged();
    }

    // ---- selection -------------------------------------------------------

    public IReadOnlyList<FrmControl> Selection => _selection;
    public FrmControl? PrimarySelection =>
        _selection.Count > 0 ? _selection[^1] : null;

    public bool IsSelected(FrmControl control) => _selection.Contains(control);

    public void Select(FrmControl control, bool additive = false)
    {
        if (!additive) _selection.Clear();
        if (!_selection.Contains(control)) _selection.Add(control);
        RaiseChanged();
    }

    public void ToggleSelect(FrmControl control)
    {
        if (!_selection.Remove(control)) _selection.Add(control);
        RaiseChanged();
    }

    public void ClearSelection()
    {
        _selection.Clear();
        RaiseChanged();
    }

    public void SelectAll()
    {
        _selection.Clear();
        _selection.AddRange(Document.AllControls()
            .Where(c => !c.IsMenu));
        RaiseChanged();
    }

    // ---- undo / redo (snapshot based; .frm files are small) -------------

    public bool CanUndo => _undoStack.Count > 0;
    public bool CanRedo => _redoStack.Count > 0;

    /// <summary>Group a burst of edits (a drag) into one undo step.</summary>
    public void BeginTransaction()
    {
        if (_transactionDepth == 0) PushUndo();
        _transactionDepth++;
    }

    public void EndTransaction()
    {
        if (_transactionDepth > 0) _transactionDepth--;
        RaiseChanged();
    }

    /// <summary>Abandon the current transaction (Esc during a
    /// drag/resize): the caller has already restored the original
    /// bounds inside the transaction, so this just drops the undo
    /// snapshot BeginTransaction pushed — cancelling must not
    /// leave a no-op undo step, and the selection (unlike a
    /// Restore-based undo) is preserved. Note PushUndo cleared the
    /// redo stack at drag start; that is not restored.</summary>
    public void CancelTransaction()
    {
        if (_transactionDepth == 0) return;
        _transactionDepth--;
        if (_transactionDepth == 0 && _undoStack.Count > 0)
            _undoStack.RemoveAt(_undoStack.Count - 1);
        RaiseChanged();
    }

    private (string Text, byte[]? Frx) Snapshot() =>
        (FrmSerializer.Serialize(Document), _frxBytes);

    private void PushUndo()
    {
        _undoStack.Add(Snapshot());
        if (_undoStack.Count > UndoLimit) _undoStack.RemoveAt(0);
        _redoStack.Clear();
    }

    /// <summary>Call before every mutation outside a transaction.</summary>
    private void BeforeEdit()
    {
        if (_transactionDepth == 0) PushUndo();
    }

    public bool Undo()
    {
        if (_undoStack.Count == 0) return false;
        _redoStack.Add(Snapshot());
        Restore(_undoStack[^1]);
        _undoStack.RemoveAt(_undoStack.Count - 1);
        return true;
    }

    public bool Redo()
    {
        if (_redoStack.Count == 0) return false;
        _undoStack.Add(Snapshot());
        Restore(_redoStack[^1]);
        _redoStack.RemoveAt(_redoStack.Count - 1);
        return true;
    }

    private void Restore((string Text, byte[]? Frx) snapshot)
    {
        Document = FrmParser.Parse(snapshot.Text);
        _frxBytes = snapshot.Frx;
        _selection.Clear();
        _selection.Add(Document.Root);
        RaiseChanged();
    }

    // ---- palette add / delete / duplicate --------------------------------

    /// <summary>VB6-style unique name: Command1, Command2, … skipping
    /// names already in use (case-insensitive, root included).</summary>
    public string UniqueName(string nameBase)
    {
        var used = new HashSet<string>(
            Document.AllControls().Select(c => c.Name),
            StringComparer.OrdinalIgnoreCase) { Document.Root.Name };
        for (var i = 1; ; i++)
        {
            var candidate = nameBase + i;
            if (!used.Contains(candidate)) return candidate;
        }
    }

    /// <summary>
    /// Add a control from the palette. Parent defaults to the selected
    /// container (Frame/PictureBox) or the form; menus nest under the
    /// selected menu or the form. Position defaults to a cascading
    /// offset from the parent's top-left, snapped to the grid.
    /// </summary>
    public FrmControl AddControl(PaletteItem item, FrmControl? parent = null,
        int? left = null, int? top = null)
    {
        BeforeEdit();
        parent ??= DefaultParentFor(item);
        var control = new FrmControl(item.TypeName, UniqueName(item.NameBase));
        var shortType = item.ShortType;

        if (shortType == "Menu")
        {
            control.SetProperty("Caption", new FrmValue.String(control.Name));
        }
        else if (ControlCatalog.IsNonVisual(control) ||
                 IsCustomNonVisual(control))
        {
            // Component tray slot: sequential positions under the
            // form (Left/Top are tray coordinates in twips).
            var slot = Document.AllControls()
                .Count(c => ControlCatalog.IsNonVisual(c) ||
                            IsCustomNonVisual(c));
            control.SetProperty("Left",
                FrmValue.Number.Of(left ?? 240 + 960 * (slot % 8)));
            control.SetProperty("Top",
                FrmValue.Number.Of(top ?? 120 + 960 * (slot / 8)));
            if (shortType == "NotifyIcon")
            {
                control.SetProperty("Caption",
                    new FrmValue.String(control.Name));
                control.SetProperty("Visible", FrmValue.Number.OfBool(true));
            }
        }
        else if (ControlCatalog.IsStripItem(control) ||
                 shortType is "TabPage" or "SplitterPanel")
        {
            // No canvas geometry: the parent strip/tab/split lays
            // these out. Caption is the visible text.
            control.SetProperty("Caption",
                new FrmValue.String(control.Name));
        }
        else
        {
            var cascade = 240 + 240 * (parent.Children.Count % 6);
            var x = Snap(left ?? cascade);
            var y = Snap(top ?? cascade);
            if (shortType == "Line")
            {
                control.SetProperty("X1", FrmValue.Number.Of(x));
                control.SetProperty("Y1", FrmValue.Number.Of(y));
                control.SetProperty("X2", FrmValue.Number.Of(x + item.DefaultWidth));
                control.SetProperty("Y2", FrmValue.Number.Of(y + item.DefaultHeight));
                control.SetProperty("BorderColor",
                    new FrmValue.Number(0, ControlCatalog.FormatColor(0)));
            }
            else
            {
                control.SetProperty("Height", FrmValue.Number.Of(item.DefaultHeight));
                control.SetProperty("Left", FrmValue.Number.Of(x));
                control.SetProperty("Top", FrmValue.Number.Of(y));
                control.SetProperty("Width", FrmValue.Number.Of(item.DefaultWidth));
            }
            switch (shortType)
            {
                case "Label" or "CommandButton" or "CheckBox" or
                     "OptionButton" or "Frame" or "DataGrid":
                    control.SetProperty("Caption",
                        new FrmValue.String(control.Name));
                    break;
                default:
                    // Custom .NET / OCX controls: seed Text (or
                    // Caption for OCX) so the placed control is
                    // labeled, when the type has such a property.
                    if (item.IsOcx)
                        control.SetProperty("Caption",
                            new FrmValue.String(control.Name));
                    else if (item.IsCustom &&
                             CustomInfoFor(control)?.FindProperty("Text")
                                 is { CanWrite: true })
                        control.SetProperty("Text",
                            new FrmValue.String(control.Name));
                    else if (item.IsCustom &&
                             CustomInfoFor(control)?.FindProperty("Caption")
                                 is { CanWrite: true })
                        control.SetProperty("Caption",
                            new FrmValue.String(control.Name));
                    break;
                case "TextBox" or "ComboBox" or "RichTextBox":
                    control.SetProperty("Text", new FrmValue.String(""));
                    break;
                case "Timer":
                    control.SetProperty("Interval", FrmValue.Number.Of(0));
                    break;
                case "HScrollBar" or "VScrollBar":
                    control.SetProperty("Max", FrmValue.Number.Of(32767));
                    break;
                case "Shape":
                    control.SetProperty("Shape", FrmValue.Number.Of(0));
                    break;
                case "NumericUpDown":
                    control.SetProperty("Maximum", FrmValue.Number.Of(100));
                    break;
                case "ProgressBar" or "TrackBar":
                    control.SetProperty("Max", FrmValue.Number.Of(100));
                    break;
                case "ToolStrip":
                    control.SetProperty("Dock", FrmValue.Number.Of(1)); // Top
                    break;
                case "StatusStrip":
                    control.SetProperty("Dock", FrmValue.Number.Of(2)); // Bottom
                    break;
            }
        }

        parent.AddChild(control);

        // Composite .NET controls come with their mandatory
        // children, like VS/Delphi: TabControl gets two pages,
        // SplitContainer its two panels.
        if (shortType == "TabControl")
        {
            var pageItem = ControlCatalog.FindPaletteItem("TabPage")!;
            for (var i = 0; i < 2; i++)
            {
                var page = new FrmControl(pageItem.TypeName,
                    UniqueName(pageItem.NameBase));
                page.SetProperty("Caption",
                    new FrmValue.String(page.Name));
                control.AddChild(page);
            }
        }
        else if (shortType == "SplitContainer")
        {
            foreach (var suffix in new[] { "Panel1", "Panel2" })
            {
                var panel = new FrmControl("VB7.SplitterPanel",
                    UniqueName(control.Name + suffix));
                control.AddChild(panel);
            }
        }

        // A docked newcomer (strips dock by default) or existing
        // docked siblings: stored bounds follow the layout.
        RelayoutContainer(parent);
        Select(control);
        RaiseChanged();
        return control;
    }

    private FrmControl DefaultParentFor(PaletteItem item)
    {
        var selected = PrimarySelection;
        // Child-type controls go into their specific parent: the
        // selected one, else the first on the form, else the form
        // (codegen then emits a not-added comment, never bad code).
        string? wantedParent = item.ShortType switch
        {
            "TabPage" => "TabControl",
            "ToolStripButton" => "ToolStrip",
            "ToolStripStatusLabel" => "StatusStrip",
            _ => null,
        };
        if (wantedParent is not null)
        {
            if (selected?.ShortType == wantedParent) return selected;
            if (selected?.Parent?.ShortType == wantedParent)
                return selected.Parent;
            return Document.AllControls().FirstOrDefault(
                       c => c.ShortType == wantedParent)
                   ?? Document.Root;
        }
        if (item.ShortType == "Menu")
            return selected is { IsMenu: true } ? selected : Document.Root;
        var probe = new FrmControl(item.TypeName, item.NameBase);
        if (ControlCatalog.IsNonVisual(probe) ||
            IsCustomNonVisual(probe)) return Document.Root;
        return selected is not null && ControlCatalog.IsContainer(selected)
            ? selected
            : Document.Root;
    }

    /// <summary>Delete a control (never the form root).</summary>
    public bool Delete(FrmControl control)
    {
        if (control == Document.Root || control.Parent is null) return false;
        BeforeEdit();
        var parent = control.Parent;
        _lockedNames.Remove(control.Name);
        parent.RemoveChild(control);
        RelayoutContainer(parent);
        _selection.Remove(control);
        if (_selection.Count == 0) _selection.Add(Document.Root);
        RaiseChanged();
        return true;
    }

    public int DeleteSelection()
    {
        var targets = _selection.Where(c => c != Document.Root).ToList();
        if (targets.Count == 0) return 0;
        BeginTransaction();
        var deleted = targets.Count(Delete);
        EndTransaction();
        return deleted;
    }

    /// <summary>Duplicate the primary selection with a fresh unique
    /// name, offset by one grid step (Ctrl+D in the shell).</summary>
    public FrmControl? DuplicateSelection()
    {
        var source = PrimarySelection;
        if (source is null || source == Document.Root ||
            source.Parent is null)
            return null;
        BeforeEdit();
        // Deep-clone through the serializer (keeps every property).
        var clone = FrmParser.Parse(
            "VERSION 5.00\n" + FrmSerializer.SerializeDesigner(source)).Root;
        var item = ControlCatalog.FindPaletteItem(source.TypeName);
        clone.Name = UniqueName(item?.NameBase ?? source.ShortType);
        if (clone.GetString("Caption") == source.Name)
            clone.SetProperty("Caption", new FrmValue.String(clone.Name));
        source.Parent.AddChild(clone);
        var bounds = GetBounds(clone);
        SetBounds(clone, bounds.Left + GridTwips, bounds.Top + GridTwips,
            bounds.Width, bounds.Height, snap: false);
        Select(clone);
        RaiseChanged();
        return clone;
    }


    // ---- clipboard (cut / copy / paste) + lock ----------------------
    //
    // Clipboard payload is text: a marker line, then per control an
    // "@parent <name>" line and the control's designer section.
    // The shell puts it on the OS clipboard as text, so copy/paste
    // works between forms and IDE instances; paste of anything
    // else is a no-op. Pasted controls get fresh unique names
    // (descendants included) and a one-grid-step offset, VB6-style.

    public const string ClipboardMarker = "VB7DesignerClipboard/1";

    public static bool IsClipboardText(string? text) =>
        text is not null &&
        text.Replace("\r\n", "\n").StartsWith(
            ClipboardMarker + "\n", StringComparison.Ordinal);

    /// <summary>Serialize the selection (never the form root) for
    /// the clipboard; null when nothing copyable is selected.</summary>
    public string? CopySelectionToText()
    {
        var targets = _selection
            .Where(c => c != Document.Root && c.Parent is not null)
            .ToList();
        if (targets.Count == 0) return null;
        var sb = new System.Text.StringBuilder();
        sb.Append(ClipboardMarker).Append('\n');
        foreach (var control in targets)
        {
            sb.Append("@parent ").Append(control.Parent!.Name)
              .Append('\n');
            sb.Append(FrmSerializer.SerializeDesigner(control));
        }
        return sb.ToString();
    }

    /// <summary>Copy then delete the selection; returns the
    /// clipboard text, or null when nothing was cut.</summary>
    public string? CutSelectionToText()
    {
        var text = CopySelectionToText();
        if (text is null) return null;
        DeleteSelection();
        return text;
    }

    /// <summary>Paste designer controls from clipboard text into
    /// their original parent when it still exists (else the form),
    /// select the pasted controls, and return how many were
    /// pasted. Foreign/invalid text pastes nothing.</summary>
    public int PasteFromText(string? text)
    {
        if (!IsClipboardText(text)) return 0;
        var lines = text!.Replace("\r\n", "\n").Split('\n');
        var blocks = new List<(string Parent, string Block)>();
        string? parent = null;
        var block = new System.Text.StringBuilder();
        void Flush()
        {
            if (parent is not null && block.Length > 0)
                blocks.Add((parent, block.ToString()));
            block.Clear();
        }
        foreach (var line in lines.Skip(1))
        {
            if (line.StartsWith("@parent ", StringComparison.Ordinal))
            {
                Flush();
                parent = line["@parent ".Length..].Trim();
            }
            else if (parent is not null)
                block.Append(line).Append('\n');
        }
        Flush();
        if (blocks.Count == 0) return 0;

        var pasted = new List<FrmControl>();
        BeginTransaction();
        try
        {
            foreach (var (parentName, blockText) in blocks)
            {
                FrmControl clone;
                try
                {
                    clone = FrmParser.Parse(
                        "VERSION 5.00\n" + blockText).Root;
                }
                catch (CompileException)
                {
                    continue; // one bad block must not lose the rest
                }
                if (clone.IsForm) continue;
                var host = FindPasteHost(parentName, clone);
                if (host is null) continue;
                RenameCloneTree(clone);
                host.AddChild(clone);
                if (ControlCatalog.HasGeometry(clone) &&
                    !ControlCatalog.IsNonVisual(clone))
                {
                    var bounds = GetBounds(clone);
                    SetBounds(clone, bounds.Left + GridTwips,
                        bounds.Top + GridTwips, bounds.Width,
                        bounds.Height, snap: false);
                }
                pasted.Add(clone);
            }
        }
        finally { EndTransaction(); }
        if (pasted.Count > 0)
        {
            Select(pasted[0]);
            foreach (var control in pasted.Skip(1))
                Select(control, additive: true);
        }
        return pasted.Count;
    }

    private FrmControl? FindPasteHost(string parentName,
        FrmControl clone)
    {
        var named = Document.AllControls().Append(Document.Root)
            .FirstOrDefault(c => c.Name.Equals(parentName,
                StringComparison.OrdinalIgnoreCase));
        if (named is not null && named != clone &&
            (named.IsForm || ControlCatalog.IsContainer(named)) &&
            CanvasOverlay.CanParentVisual(named.ShortType,
                clone.ShortType))
            return named;
        // Original parent gone/incompatible: form, unless the
        // control can only live in a special parent (TabPage,
        // strip item) — then its first legal host, else skip.
        if (CanvasOverlay.CanParentVisual(
                Document.Root.ShortType, clone.ShortType) &&
            clone.ShortType is not ("TabPage" or "ToolStripButton"
                or "ToolStripStatusLabel" or "SplitterPanel"))
            return Document.Root;
        return Document.AllControls().FirstOrDefault(c =>
            CanvasOverlay.CanParentVisual(c.ShortType,
                clone.ShortType) &&
            (clone.ShortType != "TabPage" ||
             c.ShortType == "TabControl"));
    }

    private void RenameCloneTree(FrmControl clone)
    {
        var taken = new HashSet<string>(
            Document.AllControls().Append(Document.Root)
                .Select(c => c.Name), StringComparer.OrdinalIgnoreCase);
        foreach (var control in
                 new[] { clone }.Concat(clone.Descendants()))
        {
            if (taken.Add(control.Name)) continue;
            var item = ControlCatalog.FindPaletteItem(control.TypeName);
            var fresh = UniqueName(item?.NameBase ?? control.ShortType);
            while (!taken.Add(fresh))
                fresh = UniqueName(fresh);
            if (control.GetString("Caption") == control.Name)
                control.SetProperty("Caption",
                    new FrmValue.String(fresh));
            control.Name = fresh;
        }
    }

    public bool IsLocked(FrmControl control) =>
        _lockedNames.Contains(control.Name);

    public void SetLocked(FrmControl control, bool locked)
    {
        if (locked) _lockedNames.Add(control.Name);
        else _lockedNames.Remove(control.Name);
        RaiseChanged();
    }

    /// <summary>Toggle lock for the whole selection (locked when
    /// any selected control is unlocked, else unlock all).
    /// Returns the new locked state.</summary>
    public bool ToggleLockSelection()
    {
        var targets = _selection
            .Where(c => c != Document.Root).ToList();
        var locked = targets.Any(c => !IsLocked(c));
        foreach (var control in targets)
        {
            if (locked) _lockedNames.Add(control.Name);
            else _lockedNames.Remove(control.Name);
        }
        RaiseChanged();
        return locked;
    }

    // ---- geometry (twips, grid snap) --------------------------------------

    public int Snap(int twips) =>
        SnapEnabled && GridTwips > 0
            ? (int)Math.Round(twips / (double)GridTwips) * GridTwips
            : twips;

    public TwipRect GetBounds(FrmControl control)
    {
        if (control.IsForm)
            return new TwipRect(0, 0,
                control.GetInt("ClientWidth") ?? 4800,
                control.GetInt("ClientHeight") ?? 3600);
        if (control.ShortType == "Line")
        {
            var x1 = control.GetInt("X1") ?? 0;
            var y1 = control.GetInt("Y1") ?? 0;
            var x2 = control.GetInt("X2") ?? x1;
            var y2 = control.GetInt("Y2") ?? y1;
            return new TwipRect(Math.Min(x1, x2), Math.Min(y1, y2),
                Math.Abs(x2 - x1), Math.Abs(y2 - y1));
        }
        var item = ControlCatalog.FindPaletteItem(control.TypeName);
        return new TwipRect(
            control.GetInt("Left") ?? 0,
            control.GetInt("Top") ?? 0,
            control.GetInt("Width") ??
                (item is { DefaultWidth: > 0 } ? item.DefaultWidth : 480),
            control.GetInt("Height") ??
                (item is { DefaultHeight: > 0 } ? item.DefaultHeight : 480));
    }

    /// <summary>Set bounds in twips. Form resizes ClientWidth/Height;
    /// Line moves its endpoints keeping direction; menus ignore this.
    /// Minimum size is one grid step (except Line, which may be flat).</summary>
    public void SetBounds(FrmControl control, int left, int top,
        int width, int height, bool snap = true)
    {
        if (control.IsMenu || ControlCatalog.IsStripItem(control) ||
            control.ShortType is "TabPage" or "SplitterPanel")
            return; // parent layout owns these bounds
        BeforeEdit();
        if (ControlCatalog.IsNonVisual(control))
        {
            // Tray position only; no Width/Height in the file.
            control.SetProperty("Left", FrmValue.Number.Of(snap ? Snap(left) : left));
            control.SetProperty("Top", FrmValue.Number.Of(snap ? Snap(top) : top));
            RaiseChanged();
            return;
        }
        if (snap)
        {
            left = Snap(left); top = Snap(top);
            width = Snap(width); height = Snap(height);
        }
        // Parent resize cascades to anchored/docked children
        // (below, after the new size is stored).
        var oldClient = ClientSizeOf(control);
        if (control.IsForm)
        {
            control.SetProperty("ClientWidth",
                FrmValue.Number.Of(Math.Max(GridTwips, width)));
            control.SetProperty("ClientHeight",
                FrmValue.Number.Of(Math.Max(GridTwips, height)));
        }
        else if (control.ShortType == "Line")
        {
            var old = GetBounds(control);
            var flipX = (control.GetInt("X2") ?? 0) < (control.GetInt("X1") ?? 0);
            var flipY = (control.GetInt("Y2") ?? 0) < (control.GetInt("Y1") ?? 0);
            _ = old;
            control.SetProperty("X1", FrmValue.Number.Of(flipX ? left + width : left));
            control.SetProperty("X2", FrmValue.Number.Of(flipX ? left : left + width));
            control.SetProperty("Y1", FrmValue.Number.Of(flipY ? top + height : top));
            control.SetProperty("Y2", FrmValue.Number.Of(flipY ? top : top + height));
        }
        else
        {
            control.SetProperty("Left", FrmValue.Number.Of(left));
            control.SetProperty("Top", FrmValue.Number.Of(top));
            control.SetProperty("Width",
                FrmValue.Number.Of(Math.Max(GridTwips, width)));
            control.SetProperty("Height",
                FrmValue.Number.Of(Math.Max(GridTwips, height)));
        }
        if (oldClient is { } oldSize &&
            ClientSizeOf(control) is { } newSize &&
            oldSize != newSize)
            CascadeResize(control, oldSize.Width, oldSize.Height,
                newSize.Width, newSize.Height);
        // Resizing a docked control changes its thickness; the
        // parent layout redistributes the remaining space.
        if (DockOf(control) != VbDock.None &&
            control.Parent is { } parent)
            RelayoutContainer(parent);
        RaiseChanged();
    }

    // ---- dock / anchor layout -------------------------------------------
    //
    // Stored bounds always equal the laid-out bounds (VS behavior),
    // so the canvas renders stored bounds and the .frm geometry
    // matches what WinForms layout produces at runtime from the
    // generated Dock/Anchor assignments. Relayout runs on Dock
    // edits, parent resize, and docked-sibling add/remove/reorder
    // — never on open, so an untouched file round-trips as-is.

    /// <summary>Client size a container lays children out in, or
    /// null when the model does not know it (SplitterPanel: the
    /// split distance owns it; strips/tray: no dock layout).</summary>
    private (int Width, int Height)? ClientSizeOf(FrmControl control)
    {
        if (control.IsForm)
        {
            var bounds = GetBounds(control);
            return (bounds.Width, bounds.Height);
        }
        switch (control.ShortType)
        {
            case "Frame":
            case "PictureBox":
            {
                var bounds = GetBounds(control);
                return (bounds.Width, bounds.Height);
            }
            case "TabPage":
            {
                // Page area = TabControl minus its header strip
                // (approx. 24px = 360 twips at 96 DPI).
                if (control.Parent is not { } tabs) return null;
                var bounds = GetBounds(tabs);
                return (bounds.Width,
                    Math.Max(0, bounds.Height - 360));
            }
            default:
                if (ControlCatalog.IsContainer(control) &&
                    !ControlCatalog.IsNonVisual(control) &&
                    !IsCustomNonVisual(control))
                {
                    var bounds = GetBounds(control);
                    return (bounds.Width, bounds.Height);
                }
                return null;
        }
    }

    /// <summary>Children taking part in dock/anchor layout:
    /// visual, geometry-owning, direct children only.</summary>
    private IEnumerable<FrmControl> LayoutChildren(FrmControl parent) =>
        parent.Children.Where(c =>
            !c.IsMenu && ControlCatalog.HasGeometry(c) &&
            !ControlCatalog.IsNonVisual(c) && !IsCustomNonVisual(c));

    /// <summary>Write bounds directly (no snap, no undo push —
    /// layout writes belong to the caller's edit/transaction).</summary>
    private void WriteBounds(FrmControl control, TwipRect bounds)
    {
        if (control.ShortType == "Line")
        {
            var flipX = (control.GetInt("X2") ?? 0) <
                        (control.GetInt("X1") ?? 0);
            var flipY = (control.GetInt("Y2") ?? 0) <
                        (control.GetInt("Y1") ?? 0);
            control.SetProperty("X1", FrmValue.Number.Of(
                flipX ? bounds.Right : bounds.Left));
            control.SetProperty("X2", FrmValue.Number.Of(
                flipX ? bounds.Left : bounds.Right));
            control.SetProperty("Y1", FrmValue.Number.Of(
                flipY ? bounds.Bottom : bounds.Top));
            control.SetProperty("Y2", FrmValue.Number.Of(
                flipY ? bounds.Top : bounds.Bottom));
            return;
        }
        control.SetProperty("Left", FrmValue.Number.Of(bounds.Left));
        control.SetProperty("Top", FrmValue.Number.Of(bounds.Top));
        control.SetProperty("Width", FrmValue.Number.Of(bounds.Width));
        control.SetProperty("Height",
            FrmValue.Number.Of(bounds.Height));
    }

    /// <summary>Recompute docked children's bounds from the
    /// parent's client size (DockLayout, .frm order = outermost
    /// first). Non-docked children are untouched. A docked
    /// container whose size changes cascades to its children.</summary>
    public void RelayoutContainer(FrmControl parent)
    {
        if (ClientSizeOf(parent) is not { } size) return;
        var children = LayoutChildren(parent).ToList();
        if (!children.Any(c => DockOf(c) != VbDock.None)) return;
        var laid = DockLayout.LayoutChildren(size.Width, size.Height,
            children.Select(c => new DockLayout.Child(
                DockOf(c), GetBounds(c))).ToList());
        for (var i = 0; i < children.Count; i++)
        {
            var child = children[i];
            if (DockOf(child) == VbDock.None) continue;
            var old = GetBounds(child);
            if (old == laid[i]) continue;
            WriteBounds(child, laid[i]);
            if (old.Width != laid[i].Width ||
                old.Height != laid[i].Height)
                CascadeResize(child, old.Width, old.Height,
                    laid[i].Width, laid[i].Height);
        }
    }

    /// <summary>Parent client size changed: anchored children
    /// follow their anchors, docked children relayout, and
    /// containers that changed size cascade recursively.</summary>
    private void CascadeResize(FrmControl parent,
        int oldWidth, int oldHeight, int newWidth, int newHeight)
    {
        foreach (var child in LayoutChildren(parent).ToList())
        {
            if (DockOf(child) != VbDock.None) continue;
            var old = GetBounds(child);
            var updated = DockLayout.AnchoredBounds(old,
                AnchorsOf(child), oldWidth, oldHeight,
                newWidth, newHeight);
            if (updated == old) continue;
            WriteBounds(child, updated);
            if (old.Width != updated.Width ||
                old.Height != updated.Height)
                CascadeResize(child, old.Width, old.Height,
                    updated.Width, updated.Height);
        }
        RelayoutContainer(parent);
    }

    /// <summary>Move every selected control by a twip delta (the
    /// primary selection's new position is snapped; the rest follow
    /// by the same effective delta so relative layout is kept).</summary>
    public void MoveSelection(int deltaLeft, int deltaTop)
    {
        // Docked controls are positioned by the layout, not by
        // dragging (change Dock in the inspector to re-dock).
        var targets = _selection
            .Where(c => c != Document.Root && !c.IsMenu &&
                        ControlCatalog.HasGeometry(c) &&
                        DockOf(c) == VbDock.None &&
                        !IsLocked(c)).ToList();
        if (targets.Count == 0) return;
        BeforeEdit();
        var primary = GetBounds(targets[^1]);
        var effectiveLeft = Snap(primary.Left + deltaLeft) - primary.Left;
        var effectiveTop = Snap(primary.Top + deltaTop) - primary.Top;
        foreach (var control in targets)
        {
            var b = GetBounds(control);
            SetBounds(control, b.Left + effectiveLeft, b.Top + effectiveTop,
                b.Width, b.Height, snap: false);
        }
        RaiseChanged();
    }

    public enum Alignment { Left, Right, Top, Bottom, CenterHorizontal, CenterVertical }

    /// <summary>Align the multi-selection to the primary control.</summary>
    public void AlignSelection(Alignment alignment)
    {
        var targets = _selection
            .Where(c => c != Document.Root && !c.IsMenu &&
                        DockOf(c) == VbDock.None).ToList();
        if (targets.Count < 2) return;
        BeforeEdit();
        var anchor = GetBounds(targets[^1]);
        foreach (var control in targets[..^1])
        {
            var b = GetBounds(control);
            var (left, top) = alignment switch
            {
                Alignment.Left => (anchor.Left, b.Top),
                Alignment.Right => (anchor.Right - b.Width, b.Top),
                Alignment.Top => (b.Left, anchor.Top),
                Alignment.Bottom => (b.Left, anchor.Bottom - b.Height),
                Alignment.CenterHorizontal =>
                    (anchor.Left + (anchor.Width - b.Width) / 2, b.Top),
                _ => (b.Left, anchor.Top + (anchor.Height - b.Height) / 2),
            };
            SetBounds(control, left, top, b.Width, b.Height, snap: false);
        }
        RaiseChanged();
    }

    // ---- z-order ------------------------------------------------------------
    // .frm child order is back-to-front (last child is frontmost;
    // the WinForms codegen adds children in reverse because WinForms
    // puts the first-added control front-most). Bring-to-front
    // therefore moves the control to the END of its sibling list,
    // which is also where AddControl appends new controls.

    public void BringToFront(FrmControl control)
    {
        if (control.Parent is null) return;
        BeforeEdit();
        control.Parent.Children.Remove(control);
        control.Parent.Children.Add(control);
        // Z-order is dock order: reordering re-stacks docked
        // siblings (back-most docks outermost).
        RelayoutContainer(control.Parent);
        RaiseChanged();
    }

    public void SendToBack(FrmControl control)
    {
        if (control.Parent is null) return;
        BeforeEdit();
        control.Parent.Children.Remove(control);
        control.Parent.Children.Insert(0, control);
        RelayoutContainer(control.Parent);
        RaiseChanged();
    }

    // ---- rename ---------------------------------------------------------------

    private static readonly Regex IdentifierPattern =
        new(@"^[A-Za-z_][A-Za-z0-9_]*$", RegexOptions.Compiled);

    /// <summary>
    /// Rename a control (or the form). Modern convenience VB6 lacked:
    /// code references and &lt;name&gt;_Event handler names are updated
    /// too (word-boundary replace in the code section; form handlers
    /// keep the Form_ prefix, Attribute VB_Name follows). Throws
    /// ArgumentException on an invalid or duplicate name.
    /// </summary>
    public void Rename(FrmControl control, string newName)
    {
        newName = newName.Trim();
        if (!IdentifierPattern.IsMatch(newName))
            throw new ArgumentException(
                $"'{newName}' is not a valid VB6 name");
        var clash = Document.AllControls().Append(Document.Root)
            .Any(c => c != control &&
                c.Name.Equals(newName, StringComparison.OrdinalIgnoreCase));
        if (clash)
            throw new ArgumentException($"Name '{newName}' is already in use");
        if (control.Name == newName) return;
        BeforeEdit();
        var oldName = control.Name;
        if (_lockedNames.Remove(oldName)) _lockedNames.Add(newName);
        control.Name = newName;
        if (control.IsForm)
        {
            var updated = Regex.Replace(Document.Code,
                $@"(Attribute\s+VB_Name\s*=\s*""){Regex.Escape(oldName)}("")",
                $"${{1}}{newName}${{2}}", RegexOptions.IgnoreCase);
            // Some .frm files omit Attribute VB_Name; VB6 writes it,
            // so add it when the form is renamed.
            Document.Code = updated == Document.Code
                ? $"Attribute VB_Name = \"{newName}\"\n" + Document.Code
                : updated;
        }
        // Word-boundary, but "_" may follow (cmdAdd_Click handler):
        // \b would not match before the underscore.
        Document.Code = Regex.Replace(Document.Code,
            $@"(?<![A-Za-z0-9_]){Regex.Escape(oldName)}(?![A-Za-z0-9])",
            newName);
        RaiseChanged();
    }

    // ---- property editing -------------------------------------------------------

    /// <summary>Property descriptors for a control: catalog for
    /// built-in types, metadata-driven for custom .NET controls,
    /// common VB6 surface for OCX placeholders.</summary>
    public IReadOnlyList<PropertyDescriptor> PropertyDescriptorsFor(
        FrmControl control)
    {
        if (CustomControlType.IsCustom(control.TypeName))
        {
            var info = CustomInfoFor(control);
            var list = new List<PropertyDescriptor>();
            if (info is { IsVisual: false })
            {
                // Component tray coordinates.
                list.Add(new PropertyDescriptor("Left",
                    PropertyKind.Integer, Category: "Layout"));
                list.Add(new PropertyDescriptor("Top",
                    PropertyKind.Integer, Category: "Layout"));
            }
            else
            {
                list.Add(new PropertyDescriptor("Left",
                    PropertyKind.Integer, Category: "Layout"));
                list.Add(new PropertyDescriptor("Top",
                    PropertyKind.Integer, Category: "Layout"));
                list.Add(new PropertyDescriptor("Width",
                    PropertyKind.Integer, Category: "Layout"));
                list.Add(new PropertyDescriptor("Height",
                    PropertyKind.Integer, Category: "Layout"));
                // Dock/Anchors like every visual control; the
                // metadata Dock/Anchor members are represented by
                // these rows so there is exactly one row each.
                list.Add(ControlCatalog.DockDescriptor(control.ShortType));
                list.Add(ControlCatalog.AnchorsDescriptor);
            }
            // EVERY catalogued property gets a row: inherited,
            // read-only, indexed, static, Browsable(false), complex
            // and collection types included (ControlCatalog.
            // CustomPropertiesFor). Missing assembly: geometry rows
            // plus whatever is stored in the file (extra rows).
            if (info is not null)
                list.AddRange(ControlCatalog.CustomPropertiesFor(info));
            return list;
        }
        if (CustomControlType.IsExternalOcxType(control.TypeName))
        {
            // Real hosting: inspector rows from the type library.
            if (ActiveXInfoFor(control) is { } model)
                return ControlCatalog.OcxPropertiesFor(
                    model.Library, model.CoClass);
            return new[]
            {
                new PropertyDescriptor("Caption", PropertyKind.Text),
                new PropertyDescriptor("Left", PropertyKind.Integer),
                new PropertyDescriptor("Top", PropertyKind.Integer),
                new PropertyDescriptor("Width", PropertyKind.Integer),
                new PropertyDescriptor("Height", PropertyKind.Integer),
                ControlCatalog.DockDescriptor(control.ShortType),
                ControlCatalog.AnchorsDescriptor,
                new PropertyDescriptor("Enabled", PropertyKind.Boolean),
                new PropertyDescriptor("Visible", PropertyKind.Boolean),
                new PropertyDescriptor("TabIndex", PropertyKind.Integer),
                new PropertyDescriptor("TabStop", PropertyKind.Boolean),
                new PropertyDescriptor("BackColor", PropertyKind.Color),
                new PropertyDescriptor("ForeColor", PropertyKind.Color),
                new PropertyDescriptor("Tag", PropertyKind.Text),
                new PropertyDescriptor("ToolTipText", PropertyKind.Text),
                new PropertyDescriptor("Index", PropertyKind.Integer),
            };
        }
        return ControlCatalog.PropertiesFor(control.ShortType);
    }

    /// <summary>Inspector rows: catalog properties first (with current
    /// values or blank), then any extra properties present in the file
    /// that the catalog does not know (kind inferred from the value).</summary>
    /// <summary>.frm storage name for an inspector property:
    /// Icon -> VB7Icon (the VB6 Icon property holds .frx binary
    /// data, which VB7 does not load), Dock -> VB7Dock (strips
    /// keep the legacy Dock line), Anchors -> VB7Anchors.</summary>
    private static string StorageName(PropertyDescriptor descriptor) =>
        descriptor.EffectiveStorageName;

    /// <summary>Effective Dock of a control (VB7Dock, else the
    /// legacy Dock line strips/custom controls stored).</summary>
    public static VbDock DockOf(FrmControl control) =>
        DockAnchor.DockOf(control);

    /// <summary>Effective Anchors (VB7Anchors, else Top+Left).</summary>
    public static VbAnchors AnchorsOf(FrmControl control) =>
        DockAnchor.AnchorsOf(control);

    /// <summary>Form icon state for designer placeholders:
    /// Unset (program icon), Ok (file present), Missing (VB7Icon
    /// set but file absent), Invalid (file is not a usable .ico).</summary>
    public enum FormIconState { Unset, Ok, Missing, Invalid }

    public FormIconState IconState(FrmControl form)
    {
        var path = FormIconPath(form);
        if (path is null) return FormIconState.Unset;
        if (!File.Exists(path)) return FormIconState.Missing;
        try { IcoFile.Parse(File.ReadAllBytes(path), path); }
        catch (CompileException) { return FormIconState.Invalid; }
        return FormIconState.Ok;
    }

    /// <summary>Full path of the form's VB7Icon, resolved against
    /// the .frm folder, or null when unset.</summary>
    public string? FormIconPath(FrmControl form)
    {
        var relative = form.GetString("VB7Icon");
        if (string.IsNullOrWhiteSpace(relative)) return null;
        if (Path.IsPathRooted(relative)) return relative;
        var anchor = FilePath is null
            ? Environment.CurrentDirectory
            : Path.GetDirectoryName(FilePath)!;
        return Path.GetFullPath(Path.Combine(anchor,
            relative.Replace('\\', Path.DirectorySeparatorChar)));
    }

    /// <summary>Choose a form icon file: validate it, copy it
    /// into the form's folder, and store VB7Icon = "&lt;name&gt;".
    /// Throws IOException on a same-name conflict unless
    /// overwrite (the shell asks first).</summary>
    public string ImportFormIcon(FrmControl form, string sourcePath,
        bool overwrite = false)
    {
        if (FilePath is null)
            throw new InvalidOperationException(
                "Save the form first, then choose its icon " +
                "(the .ico is copied next to the .frm).");
        var fileName = IconImport.CopyInto(sourcePath,
            Path.GetDirectoryName(FilePath)!, overwrite);
        SetPropertyFromText(form, "Icon", fileName);
        return fileName;
    }

    /// <summary>Display text for an unset custom property: its
    /// DefaultValue attribute, formatted like a set value.</summary>
    private static string DefaultDisplayText(
        PropertyDescriptor descriptor)
    {
        if (descriptor.DefaultValueText is not { } text) return "";
        if (descriptor.CustomProperty is { IsEnum: true } custom)
        {
            if (long.TryParse(text, out var value))
                return descriptor.ChoiceText(value);
            var match = custom.EffectiveEnumValues.FirstOrDefault(v =>
                v.Name.Equals(text, StringComparison.OrdinalIgnoreCase));
            if (match is not null)
                return descriptor.ChoiceText(match.Value);
        }
        return text;
    }

    public IReadOnlyList<PropertyRow> GetPropertyRows(FrmControl control)
    {
        var rows = new List<PropertyRow>();
        var known = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var descriptor in PropertyDescriptorsFor(control))
        {
            known.Add(descriptor.Name);
            known.Add(StorageName(descriptor));
            // The legacy Dock line is the same property as the
            // Dock row; never show it as an extra unknown row.
            if (descriptor.Name == "Dock")
                known.Add(DockAnchor.LegacyDockStorageName);
            var property = control.GetProperty(StorageName(descriptor))
                ?? (descriptor.Name == "Dock"
                    ? control.GetProperty(
                        DockAnchor.LegacyDockStorageName)
                    : null);
            string text;
            var enabled = true;
            if (descriptor.Name == "Dock")
                // Effective value always shown (VS style), even
                // when no line is stored: "0 - None".
                text = descriptor.ChoiceText((int)DockOf(control));
            else if (descriptor.Kind == PropertyKind.Anchors)
            {
                text = DockAnchor.AnchorsSummary(AnchorsOf(control));
                // Dock overrides Anchors (WinForms rule): grey
                // the row while docked, keep the stored value.
                enabled = DockOf(control) == VbDock.None;
            }
            else if (descriptor.Kind == PropertyKind.Font)
                // BeginProperty block (any property name), or a
                // string-form font stored by hand.
                text = property is { IsBlock: true }
                    ? FormatFont(property)
                    : property?.Value is FrmValue.String fontText
                        ? fontText.Value : "";
            else if (descriptor.CustomProperty is { } custom)
                // Codec formatting: enum actual value + name,
                // alpha/named colors, collections one item per
                // line, Nothing as (none), exact numeric digits.
                // Unset rows show the DefaultValue attribute (VS
                // style, not bold) when the control declares one.
                text = property is not null
                    ? CustomValueCodec.FormatInspectorText(
                        custom, property.Value)
                    : DefaultDisplayText(descriptor);
            else if (descriptor.Kind == PropertyKind.Icon)
            {
                // Placeholder text for missing/invalid files and
                // for a legacy .frx Icon; SetPropertyFromText
                // strips these suffixes back off.
                text = property is null
                    ? control.GetProperty("Icon") is { } legacy
                        ? ControlCatalog.FormatValue(descriptor,
                              legacy.Value) + " (.frx, not loaded)"
                        : ""
                    : ControlCatalog.FormatValue(descriptor,
                          property.Value) + IconState(control) switch
                      {
                          FormIconState.Missing => " (not found)",
                          FormIconState.Invalid => " (invalid .ico)",
                          _ => "",
                      };
            }
            else
                text = property is null ? "" :
                    ControlCatalog.FormatValue(descriptor, property.Value);
            if (descriptor.ReadOnly) enabled = false;
            rows.Add(new PropertyRow(descriptor, text,
                property is not null, enabled));
        }
        foreach (var property in control.Properties)
        {
            if (known.Contains(property.Name)) continue;
            // Stored properties the catalog does not know (missing
            // assembly, hand edits, BeginProperty blocks) are
            // shown too — never silently hidden or dropped.
            var kind = property.IsBlock
                ? PropertyKind.Complex
                : property.Value is FrmValue.String
                    ? PropertyKind.Text : PropertyKind.Number;
            var descriptor = new PropertyDescriptor(property.Name, kind,
                Description: property.IsBlock
                    ? "BeginProperty block stored in the .frm " +
                      "(sub-properties preserved verbatim)."
                    : null,
                ReadOnly: property.IsBlock);
            var text = property.IsBlock
                ? property.Name.Equals("Font",
                      StringComparison.OrdinalIgnoreCase)
                    ? FormatFont(property)
                    : "(" + string.Join(", ",
                        (property.SubProperties ?? new())
                        .Select(sub => sub.Name)) + ")"
                : ControlCatalog.FormatValue(descriptor,
                      property.Value);
            rows.Add(new PropertyRow(descriptor, text, true,
                Enabled: !property.IsBlock));
        }
        return rows;
    }

    /// <summary>Set a property from inspector text (VB6 value formats).
    /// "Name" renames. Empty text removes the property (reset to
    /// default), except for text properties where empty is a value.</summary>
    public void SetPropertyFromText(FrmControl control, string name, string text)
    {
        // Explicit user edit: the property may apply now (e.g.
        // the cell type changed), so forget the failure.
        _ocxUnappliable.Remove(UnappliableKey(control, name));
        if (name.Equals("Name", StringComparison.OrdinalIgnoreCase))
        {
            Rename(control, text);
            return;
        }
        var descriptor = PropertyDescriptorsFor(control).FirstOrDefault(p =>
                p.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
            ?? new PropertyDescriptor(name,
                control.GetProperty(name)?.Value is FrmValue.String
                    ? PropertyKind.Text : PropertyKind.Number);
        if (descriptor.ReadOnly)
            throw new FormatException(
                $"{descriptor.Name} is read-only at design time " +
                "(read-only / indexed / Shared member — set it in code).");
        if (descriptor.Kind == PropertyKind.Font)
        {
            if (text.Trim().Length == 0)
            {
                BeforeEdit();
                control.RemoveProperty(StorageName(descriptor));
                RaiseChanged();
                return;
            }
            // "Segoe UI, 9" / "Segoe UI, 9, Bold, Italic"
            var parts = text.Split(',').Select(p => p.Trim())
                .Where(p => p.Length > 0).ToList();
            var size = 9.0;
            if (parts.Count > 1 && double.TryParse(parts[1],
                    System.Globalization.NumberStyles.Float,
                    System.Globalization.CultureInfo.InvariantCulture,
                    out var parsed))
                size = parsed;
            bool Has(string flag) => parts.Any(p =>
                p.Equals(flag, StringComparison.OrdinalIgnoreCase));
            SetFont(control, StorageName(descriptor), parts[0], size,
                Has("Bold"), Has("Italic"), Has("Underline"),
                Has("Strikethrough") || Has("Strikeout"));
            return;
        }
        if (descriptor.Kind == PropertyKind.Icon)
        {
            // Strip the placeholder suffixes GetPropertyRows adds.
            var path = text.Trim();
            foreach (var suffix in new[]
                     { " (not found)", " (invalid .ico)",
                       " (.frx, not loaded)" })
                if (path.EndsWith(suffix,
                        StringComparison.OrdinalIgnoreCase))
                    path = path[..^suffix.Length].Trim();
            BeforeEdit();
            if (path.Length == 0)
            {
                control.RemoveProperty("VB7Icon");
            }
            else
            {
                var value = ControlCatalog.ParseValue(descriptor, path);
                control.SetProperty("VB7Icon", value);
                // The VB7 icon supersedes a legacy .frx Icon.
                control.RemoveProperty("Icon");
            }
            RaiseChanged();
            return;
        }
        if (descriptor.Name == "Dock")
        {
            // Empty / None removes the line (pure VB6 file stays
            // clean); a docked value writes VB7Dock (strips keep
            // their legacy Dock name) with the edge as comment,
            // then the parent relayouts so stored bounds match
            // the docked layout immediately.
            var dock = text.Trim().Length == 0
                ? VbDock.None
                : (VbDock)(ControlCatalog.ParseValue(descriptor, text)
                    is FrmValue.Number n
                    ? Math.Clamp((int)n.Value, 0, 5) : 0);
            BeforeEdit();
            if (dock == VbDock.None)
            {
                control.RemoveProperty(DockAnchor.DockStorageName);
                control.RemoveProperty(
                    DockAnchor.LegacyDockStorageName);
            }
            else
            {
                var storage = StorageName(descriptor);
                control.SetProperty(storage,
                    FrmValue.Number.Of((int)dock));
                control.GetProperty(storage)!.Comment =
                    DockAnchor.DockName(dock);
                // One spelling only: drop the other if present.
                control.RemoveProperty(
                    storage == DockAnchor.DockStorageName
                        ? DockAnchor.LegacyDockStorageName
                        : DockAnchor.DockStorageName);
            }
            if (control.Parent is { } dockParent)
                RelayoutContainer(dockParent);
            RaiseChanged();
            return;
        }
        if (descriptor.Kind == PropertyKind.Anchors)
        {
            // Empty / the Top+Left default removes the line.
            var anchors = text.Trim().Length == 0
                ? DockAnchor.DefaultAnchors
                : DockAnchor.ParseAnchors(text);
            BeforeEdit();
            StoreAnchors(control, anchors);
            RaiseChanged();
            return;
        }
        if (descriptor.CustomProperty is { } custom)
        {
            // Custom .NET property: empty text resets to the
            // control's default (line removed); `""` sets an empty
            // string, `[]` an empty collection, `(none)` Nothing.
            // Everything else goes through the codec — enum actual
            // values, alpha/named colors, DateTime/Point/Guid,
            // collections, nullable, and complex types as their
            // invariant TypeConverter string. No silent drops.
            if (text.Trim().Length == 0)
            {
                BeforeEdit();
                control.RemoveProperty(StorageName(descriptor));
                RaiseChanged();
                return;
            }
            var customValue = CustomValueCodec.ParseInspectorText(
                custom, text, out var comment);
            BeforeEdit();
            control.SetProperty(StorageName(descriptor), customValue);
            control.GetProperty(StorageName(descriptor))!.Comment =
                comment ?? (descriptor.Kind == PropertyKind.Boolean
                    ? customValue is FrmValue.Number { Value: not 0 }
                        ? "True" : "False"
                    : null);
            RaiseChanged();
            return;
        }
        if (text.Trim().Length == 0 && descriptor.Kind != PropertyKind.Text)
        {
            BeforeEdit();
            control.RemoveProperty(StorageName(descriptor));
            RaiseChanged();
            return;
        }
        var parsedValue = ControlCatalog.ParseValue(descriptor, text);
        BeforeEdit();
        control.SetProperty(StorageName(descriptor), parsedValue);
        if (descriptor.Kind == PropertyKind.Boolean)
            control.GetProperty(StorageName(descriptor))!.Comment =
                parsedValue is FrmValue.Number { Value: not 0 } ? "True" : "False";
        RaiseChanged();
    }

    /// <summary>Write VB7Anchors (or remove it at the Top+Left
    /// default, keeping the file pure VB6). Caller handles undo.</summary>
    private static void StoreAnchors(FrmControl control,
        VbAnchors anchors)
    {
        if (anchors == DockAnchor.DefaultAnchors)
        {
            control.RemoveProperty(DockAnchor.AnchorsStorageName);
            return;
        }
        control.SetProperty(DockAnchor.AnchorsStorageName,
            FrmValue.Number.Of((int)anchors));
        control.GetProperty(DockAnchor.AnchorsStorageName)!.Comment =
            DockAnchor.AnchorsComment(anchors);
    }

    /// <summary>Toggle one Anchors side (the inspector's expanded
    /// +/- sub-rows). Undoable; stored like the summary edit.</summary>
    public void SetAnchorSide(FrmControl control, VbAnchors side,
        bool anchored)
    {
        var anchors = AnchorsOf(control);
        var updated = anchored ? anchors | side : anchors & ~side;
        if (updated == anchors) return;
        BeforeEdit();
        StoreAnchors(control, updated);
        RaiseChanged();
    }

    /// <summary>Inspector display text for a BeginProperty Font
    /// block: "Segoe UI, 9, Bold". Empty when no block is stored.</summary>
    public static string FormatFont(FrmProperty? font)
    {
        if (font is not { IsBlock: true }) return "";
        var parts = new List<string>
        {
            font.GetSubString("Name") ?? "MS Sans Serif",
            (font.GetSubNumber("Size") ?? 8.25).ToString(
                System.Globalization.CultureInfo.InvariantCulture),
        };
        if ((font.GetSubNumber("Bold") ?? 0) != 0) parts.Add("Bold");
        if ((font.GetSubNumber("Italic") ?? 0) != 0) parts.Add("Italic");
        if ((font.GetSubNumber("Underline") ?? 0) != 0) parts.Add("Underline");
        if ((font.GetSubNumber("Strikethrough") ?? 0) != 0)
            parts.Add("Strikethrough");
        return string.Join(", ", parts);
    }

    /// <summary>Write the BeginProperty Font block (VB6 layout,
    /// GUID comment preserved when replacing). Used by the
    /// inspector font picker and by typed "Name, Size, Bold" text.</summary>
    public void SetFont(FrmControl control, string name, double size,
        bool bold, bool italic, bool underline, bool strikethrough) =>
        SetFont(control, "Font", name, size, bold, italic, underline,
            strikethrough);

    /// <summary>SetFont for any Font-typed property (HeaderFont,
    /// TitleFont, …): the BeginProperty block carries that
    /// property's name.</summary>
    public void SetFont(FrmControl control, string propertyName,
        string name, double size, bool bold, bool italic,
        bool underline, bool strikethrough)
    {
        BeforeEdit();
        WriteFontBlock(control, propertyName, name, size, bold,
            italic, underline, strikethrough);
        RaiseChanged();
    }

    /// <summary>Write the BeginProperty Font block without undo/
    /// notification (the caller owns both — inspector edit or OCX
    /// read-back sync).</summary>
    private static void WriteFontBlock(FrmControl control,
        string propertyName, string name, double size, bool bold,
        bool italic, bool underline, bool strikethrough,
        int charset = 0)
    {
        var existing = control.GetProperty(propertyName);
        var font = new FrmProperty(propertyName)
        {
            SubProperties = new List<FrmProperty>(),
            Comment = existing?.Comment ??
                      "{0BE35203-8F91-11CE-9DE3-00AA004BB851}",
        };
        void Sub(string subName, FrmValue value, string? comment = null) =>
            font.SubProperties.Add(new FrmProperty(subName, value)
                { Comment = comment });
        Sub("Name", new FrmValue.String(name));
        Sub("Size", FrmValue.Number.Of(size));
        Sub("Charset", FrmValue.Number.Of(charset));
        Sub("Weight", FrmValue.Number.Of(bold ? 700 : 400));
        Sub("Underline", FrmValue.Number.OfBool(underline),
            underline ? "True" : "False");
        Sub("Italic", FrmValue.Number.OfBool(italic),
            italic ? "True" : "False");
        Sub("Strikethrough", FrmValue.Number.OfBool(strikethrough),
            strikethrough ? "True" : "False");
        Sub("Bold", FrmValue.Number.OfBool(bold), bold ? "True" : "False");
        if (existing is not null)
            control.Properties[control.Properties.IndexOf(existing)] = font;
        else
            control.Properties.Add(font);
    }

    /// <summary>Capture the pre-dialog snapshot for an OCX
    /// control (call BEFORE opening its property pages / running
    /// a verb). The post-dialog sync persists only values that
    /// changed versus this snapshot. Null when there is no
    /// type-library model. Per-property read failures are
    /// recorded in the snapshot, never thrown.</summary>
    public OcxPropertySnapshot? CaptureOcxSnapshot(
        FrmControl control,
        Func<AxProperty, object?> getter,
        Func<byte[]?>? blobGetter = null)
    {
        if (ActiveXInfoFor(control) is not { } model)
            return null;
        return OcxPropertySync.CaptureSnapshot(
            model.CoClass, getter, blobGetter,
            OcxSyncExcluded(control));
    }

    /// <summary>Read-back sync after the OCX's own property pages
    /// or a verb closes (2026-12-14: without this the edit lived
    /// only on the live control and vanished on reopen — a half
    /// feature). Reads the sync-eligible type-library properties
    /// through <paramref name="getter"/> plus the persisted
    /// state through <paramref name="blobGetter"/>
    /// (IPersistStream/IPersistPropertyBag), and applies ONLY
    /// the values that changed versus the pre-dialog
    /// <paramref name="snapshot"/> (defaults/unchanged/volatile
    /// state never reach the .frm — the fpSpread ~300-line
    /// regression) to the model as ONE undo step: scalars to
    /// .frm lines, Font to a BeginProperty block,
    /// Picture/array/OleObjectBlob to .frx blobs referenced
    /// from the .frm. Marks the document dirty
    /// (serialization/.frx comparison) and raises Changed once
    /// so canvas + inspector refresh. No changes = no undo step,
    /// no notification. Per-property and blob-capture failures
    /// are isolated into the result's diagnostics — they never
    /// fail activation or placeholder the control.</summary>
    public OcxSyncResult SyncOcxProperties(
        FrmControl control,
        Func<AxProperty, object?> getter,
        Func<byte[]?>? blobGetter = null,
        OcxPropertySnapshot? snapshot = null)
    {
        if (ActiveXInfoFor(control) is not { } model)
            return new OcxSyncResult(
                Array.Empty<string>(), 0,
                Array.Empty<(string, string)>(),
                new[]
                {
                    $"{control.Name}: no type-library model; " +
                    "property-page edits cannot be read back",
                },
                BlobChanged: false);
        var (edits, result) = OcxPropertySync.Plan(
            control, model.Library, model.CoClass, getter,
            blobGetter, ReadFrxBlob, snapshot,
            OcxSyncExcluded(control));
        if (edits.Count == 0) return result;
        ApplyOcxSyncEdits(control, edits);
        // The live state is now in the model/.frx.
        _ocxLiveDirty.Remove(control.Name);
        return result;
    }

    private void ApplyOcxSyncEdits(FrmControl control,
        IReadOnlyList<OcxSyncEdit> edits)
    {
        BeforeEdit();
        foreach (var edit in edits)
        {
            switch (edit.Action)
            {
                case OcxSyncAction.SetValue:
                    control.SetProperty(edit.Name, edit.Value!);
                    control.GetProperty(edit.Name)!.Comment =
                        edit.Comment;
                    break;
                case OcxSyncAction.SetFont:
                    WriteFontBlock(control, edit.Name,
                        edit.Font!.Name, edit.Font.Size,
                        edit.Font.Bold, edit.Font.Italic,
                        edit.Font.Underline,
                        edit.Font.Strikethrough,
                        edit.Font.Charset);
                    break;
                case OcxSyncAction.SetBlob:
                {
                    var (bytes, offset) = FrxFile.AppendBlob(
                        _frxBytes ?? Array.Empty<byte>(),
                        edit.Blob!);
                    _frxBytes = bytes;
                    control.SetProperty(edit.Name,
                        new FrmValue.FrxReference(FrxFileName,
                            FrxFile.FormatOffset(offset)));
                    break;
                }
                case OcxSyncAction.Remove:
                    control.RemoveProperty(edit.Name);
                    break;
            }
        }
        RaiseChanged();
    }

    /// <summary>What a live OCX property-change notification
    /// (IPropertyNotifySink.OnChanged dispid) means for the
    /// document. Pure classification, headless-tested.</summary>
    public enum OcxNotifyDisposition
    {
        /// <summary>Known sync-eligible property: read it back
        /// into the model (SyncOcxPropertyByDispId).</summary>
        SyncProperty,
        /// <summary>Volatile/read-only/indexed/write-only/
        /// extender state: not design state, never dirties.</summary>
        Ignore,
        /// <summary>Unknown dispid (incl. DISPID_UNKNOWN=-1),
        /// hidden/non-browsable/restricted property, or no
        /// type-library model: live state changed in a way with
        /// no single .frm line — mark dirty (NoteOcxLiveChange),
        /// the blob sync captures it at the next dialog.</summary>
        MarkLiveDirty,
    }

    public OcxNotifyDisposition ClassifyOcxNotify(
        FrmControl control, int dispid)
    {
        if (ActiveXInfoFor(control) is not { } model)
            return OcxNotifyDisposition.MarkLiveDirty;
        var property = model.CoClass.Props.FirstOrDefault(
            p => p.DispId == dispid);
        if (property is null)
            return OcxNotifyDisposition.MarkLiveDirty;
        if (OcxPropertySync.IsSyncEligible(property, out _))
            return OcxNotifyDisposition.SyncProperty;
        // Hidden/restricted/non-browsable state belongs to the
        // OleObjectBlob: a change there is a document change.
        // Everything else ineligible (volatile, read-only,
        // indexed, write-only, extender) is runtime state.
        return property.Hidden || property.Restricted ||
               property.NonBrowsable
            ? OcxNotifyDisposition.MarkLiveDirty
            : OcxNotifyDisposition.Ignore;
    }

    /// <summary>Read back ONE property after its OnChanged
    /// notification, outside any property-page/verb dialog.
    /// Only that property is read (a sentinel snapshot makes
    /// the shared Plan skip every other property without
    /// calling its getter, and Convert still guards against
    /// rewriting a value the model already has — no mass sync,
    /// no defaults). Applies as one undo step and raises
    /// Changed (canvas + inspector refresh) only when the model
    /// actually changed. A failing get is a diagnostic in the
    /// result, never an exception.</summary>
    public OcxSyncResult SyncOcxPropertyByDispId(
        FrmControl control, int dispid,
        Func<AxProperty, object?> getter)
    {
        if (ActiveXInfoFor(control) is not { } model)
            return new OcxSyncResult(
                Array.Empty<string>(), 0,
                Array.Empty<(string, string)>(),
                new[]
                {
                    $"{control.Name}: no type-library model; " +
                    $"property dispid {dispid} cannot be read back",
                },
                BlobChanged: false);
        var property = model.CoClass.Props.FirstOrDefault(
            p => p.DispId == dispid);
        string? why = null;
        if (property is null ||
            !OcxPropertySync.IsSyncEligible(property, out why))
            return new OcxSyncResult(
                Array.Empty<string>(), 0,
                new[]
                {
                    (property?.Name ?? $"dispid {dispid}",
                     why ?? "unknown dispid"),
                },
                Array.Empty<string>(), BlobChanged: false);
        var snapshot = new OcxPropertySnapshot(
            new Dictionary<string, object?>
            {
                // Sentinel unequal to any live value: proves
                // "changed" for this property only.
                [property.Name] = new object(),
            },
            new Dictionary<string, string>());
        var (edits, result) = OcxPropertySync.Plan(
            control, model.Library, model.CoClass, getter,
            blobGetter: null, ReadFrxBlob, snapshot,
            OcxSyncExcluded(control));
        if (edits.Count > 0)
        {
            ApplyOcxSyncEdits(control, edits);
            _ocxLiveDirty.Remove(control.Name);
        }
        return result;
    }

    /// <summary>Record live OCX state changed outside a dialog
    /// in a way that has no single .frm line (unknown dispid,
    /// hidden property, IAdviseSink data change): document
    /// dirty until save, Changed raised once so the inspector
    /// refreshes and the dirty indicator updates. Returns true
    /// when this newly dirtied the control (repeat
    /// notifications do not re-raise).</summary>
    public bool NoteOcxLiveChange(FrmControl control, int dispid)
    {
        if (!_ocxLiveDirty.Add(control.Name)) return false;
        RaiseChanged();
        return true;
    }

    public bool IsOcxLiveDirty(FrmControl control) =>
        _ocxLiveDirty.Contains(control.Name);

    public void SetProperty(FrmControl control, string name, FrmValue value)
    {
        _ocxUnappliable.Remove(UnappliableKey(control, name));
        BeforeEdit();
        control.SetProperty(name, value);
        RaiseChanged();
    }

    // ---- events / handler stubs ---------------------------------------------------

    /// <summary>Handler name for a control event: Command1_Click;
    /// form events use the Form_ prefix regardless of the form's name.</summary>
    public static string HandlerName(FrmControl control, string eventName) =>
        (control.IsForm ? "Form" : control.Name) + "_" + eventName;

    /// <summary>All Sub names defined in the code section.</summary>
    public IReadOnlyList<string> DefinedSubs() =>
        Regex.Matches(Document.Code,
                @"(?im)^\s*(?:Private\s+|Public\s+)?Sub\s+([A-Za-z_][A-Za-z0-9_]*)")
            .Select(m => m.Groups[1].Value).ToList();

    public bool HandlerExists(FrmControl control, string eventName) =>
        DefinedSubs().Any(s => s.Equals(
            HandlerName(control, eventName), StringComparison.OrdinalIgnoreCase));

    public IReadOnlyList<EventDescriptor> EventDescriptorsFor(
        FrmControl control)
    {
        if (CustomControlType.IsCustom(control.TypeName) &&
            CustomInfoFor(control) is { } info)
            // Every event, with its real delegate signature as the
            // stub parameters (custom EventArgs included).
            return ControlCatalog.CustomEventsFor(info);
        if (CustomControlType.IsExternalOcxType(control.TypeName))
        {
            // Real hosting: events + VB6 signatures from the type
            // library (double-click stub generation uses these).
            if (ActiveXInfoFor(control) is { } model)
                return ControlCatalog.OcxEventsFor(model.CoClass);
            // Common events the placeholder actually raises.
            return new[]
            {
                new EventDescriptor("Click", "", true),
                new EventDescriptor("DblClick", ""),
                new EventDescriptor("MouseDown",
                    "Button As Integer, Shift As Integer, X As Single, Y As Single"),
                new EventDescriptor("MouseUp",
                    "Button As Integer, Shift As Integer, X As Single, Y As Single"),
                new EventDescriptor("MouseMove",
                    "Button As Integer, Shift As Integer, X As Single, Y As Single"),
                new EventDescriptor("KeyDown",
                    "KeyCode As Integer, Shift As Integer"),
                new EventDescriptor("KeyUp",
                    "KeyCode As Integer, Shift As Integer"),
                new EventDescriptor("KeyPress", "KeyAscii As Integer"),
                new EventDescriptor("GotFocus", ""),
                new EventDescriptor("LostFocus", ""),
                new EventDescriptor("Resize", ""),
            };
        }
        return ControlCatalog.EventsFor(control.ShortType);
    }

    public IReadOnlyList<EventRow> GetEventRows(FrmControl control) =>
        EventDescriptorsFor(control)
            .Select(e => new EventRow(e, HandlerName(control, e.Name),
                HandlerExists(control, e.Name)))
            .ToList();

    /// <summary>
    /// Ensure a handler stub exists in the code section (Delphi/VB6
    /// double-click behavior). Control-array elements get the Index
    /// parameter first, as VB6 writes it. Returns the handler name;
    /// existing handlers are left untouched.
    /// </summary>
    public string EnsureHandler(FrmControl control, string eventName)
    {
        var descriptor = EventDescriptorsFor(control)
            .FirstOrDefault(e => e.Name.Equals(eventName,
                StringComparison.OrdinalIgnoreCase))
            ?? throw new ArgumentException(
                $"{control.ShortType} has no {eventName} event");
        var handler = HandlerName(control, descriptor.Name);
        if (HandlerExists(control, descriptor.Name)) return handler;

        BeforeEdit();
        var parameters = descriptor.Parameters;
        if (control.Index is not null)
            parameters = parameters.Length > 0
                ? "Index As Integer, " + parameters
                : "Index As Integer";
        var code = Document.Code;
        if (code.Length > 0 && !code.EndsWith('\n')) code += "\n";
        if (!code.EndsWith("\n\n", StringComparison.Ordinal)) code += "\n";
        code += $"Private Sub {handler}({parameters})\nEnd Sub\n";
        Document.Code = code;
        RaiseChanged();
        return handler;
    }

    /// <summary>Replace the code section (the shell's code viewer;
    /// full code editing is phase 4). Undoable like any other edit.</summary>
    public void ReplaceCode(string code)
    {
        if (code == Document.Code) return;
        BeforeEdit();
        Document.Code = code;
        RaiseChanged();
    }

    // ---- compile + run hook ---------------------------------------------------------

    /// <summary>The .vbp next to the .frm that includes it, if any;
    /// otherwise the .frm itself (vb7c compiles a lone form too).</summary>
    public string? FindCompileInput()
    {
        if (FilePath is null) return null;
        var dir = Path.GetDirectoryName(FilePath)!;
        var frmName = Path.GetFileName(FilePath);
        foreach (var vbp in Directory.GetFiles(dir, "*.vbp"))
        {
            if (File.ReadAllText(vbp).Contains(frmName,
                    StringComparison.OrdinalIgnoreCase))
                return vbp;
        }
        return FilePath;
    }

    /// <summary>Locate vb7c: $VB7C, then next to the designer, then a
    /// sibling vb7c build output (repo layout).</summary>
    public static string? ResolveVb7c()
    {
        var env = Environment.GetEnvironmentVariable("VB7C");
        if (!string.IsNullOrEmpty(env) && File.Exists(env)) return env;
        var baseDir = AppContext.BaseDirectory;
        string[] candidates =
        {
            Path.Combine(baseDir, "vb7c.exe"),
            Path.Combine(baseDir, "vb7c.dll"),
            Path.GetFullPath(Path.Combine(baseDir,
                "..", "..", "..", "vb7c", "bin", "Release", "net10.0", "vb7c.dll")),
            Path.GetFullPath(Path.Combine(baseDir,
                "..", "..", "..", "vb7c", "bin", "Debug", "net10.0", "vb7c.dll")),
        };
        return candidates.FirstOrDefault(File.Exists);
    }

    /// <summary>
    /// Construct (but do not run) the vb7c command for this form's
    /// project. Pure construction, so it is testable on Linux where
    /// the produced WinForms exe cannot run.
    /// </summary>
    public CompileCommand BuildCompileCommand(string vb7cPath,
        string? inputPath = null, string? outputDirectory = null)
    {
        var input = inputPath ?? FindCompileInput()
            ?? throw new InvalidOperationException(
                "Save the form before compiling.");
        var outDir = outputDirectory ?? Path.Combine(
            Path.GetDirectoryName(Path.GetFullPath(input))!, "bin");
        var assemblyName = AssemblyNameFor(input);
        var expectedExe = Path.Combine(outDir, assemblyName + ".exe");
        if (vb7cPath.EndsWith(".dll", StringComparison.OrdinalIgnoreCase))
            return new CompileCommand("dotnet",
                new[] { vb7cPath, input, outDir }, input, outDir, expectedExe);
        return new CompileCommand(vb7cPath,
            new[] { input, outDir }, input, outDir, expectedExe);
    }

    private string AssemblyNameFor(string inputPath)
    {
        if (inputPath.EndsWith(".vbp", StringComparison.OrdinalIgnoreCase))
        {
            foreach (var line in File.ReadAllLines(inputPath))
            {
                var eq = line.IndexOf('=');
                if (eq > 0 && line[..eq].Trim().Equals("Name",
                        StringComparison.OrdinalIgnoreCase))
                    return line[(eq + 1)..].Trim().Trim('"');
            }
        }
        return Path.GetFileNameWithoutExtension(inputPath);
    }

    /// <summary>Run vb7c and capture its output. The shell shows this
    /// in its output pane; on success it may launch ExpectedExePath.</summary>
    public async Task<(int ExitCode, string Output)> RunCompileAsync(
        CompileCommand command, CancellationToken cancellationToken = default)
    {
        Directory.CreateDirectory(command.OutputDirectory);
        var start = new ProcessStartInfo(command.FileName)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        foreach (var argument in command.Arguments)
            start.ArgumentList.Add(argument);
        using var process = Process.Start(start)
            ?? throw new InvalidOperationException(
                $"Could not start {command.FileName}");
        var stdout = process.StandardOutput.ReadToEndAsync(cancellationToken);
        var stderr = process.StandardError.ReadToEndAsync(cancellationToken);
        await process.WaitForExitAsync(cancellationToken);
        return (process.ExitCode,
            (await stdout) + (await stderr));
    }

    // Bounded coalescing notification: a Changed handler that
    // edits the model again (canvas/inspector refresh loops)
    // queues one more round instead of recursing until
    // StackOverflow (2026-12-13).
    private readonly ChangeGuard _changeGuard = new();

    private void RaiseChanged() => _changeGuard.Raise(Changed);
}
