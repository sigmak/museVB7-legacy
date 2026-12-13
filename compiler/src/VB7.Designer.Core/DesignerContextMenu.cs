using VB7.Compiler.ActiveX;

namespace VB7.Designer;

// ---------------------------------------------------------------------
// Designer right-click context menu model (headless).
//
// 2026-12-14 user follow-up: right-clicking a placed control
// (standard, .NET custom, or OCX/DLL) must show a popup menu, and
// for OCX controls the control's own designer window where it
// provides one. The menu is built here as data so its shape per
// control kind is unit-tested; DesignCanvas renders it as a
// ContextMenuStrip and executes the commands. Right-click reaches
// the designer even over a real AxHost through the same foreign-
// child message interception as drag-move (CanvasMouseRouting).
// ---------------------------------------------------------------------

public enum DesignerMenuCommand
{
    Cut,
    Copy,
    Paste,
    Delete,
    BringToFront,
    SendToBack,
    Lock,
    Properties,
    OcxPropertyPages,
    OcxVerb,
    Separator,
}

/// <summary>One context-menu entry. VerbId is set for OcxVerb.</summary>
public readonly record struct DesignerMenuItem(
    DesignerMenuCommand Command, string Text,
    bool Enabled = true, bool Checked = false, int VerbId = 0)
{
    public static DesignerMenuItem Sep =>
        new(DesignerMenuCommand.Separator, "");
}

/// <summary>What was right-clicked.</summary>
public enum DesignerMenuTargetKind
{
    Form,
    Standard,
    Custom,
    Ocx,
    Menu,
}

public static class DesignerContextMenu
{
    /// <summary>Build the menu for a right-click. OCX entries
    /// (property pages + verbs) appear only for a single OCX
    /// selection; edit/z-order/lock entries apply to the
    /// selection. Paste is enabled only when the clipboard holds
    /// designer controls.</summary>
    public static IReadOnlyList<DesignerMenuItem> Build(
        DesignerMenuTargetKind kind, int selectionCount,
        bool canPaste, bool locked, bool hasPropertyPages,
        IReadOnlyList<OcxVerbInfo>? verbs = null)
    {
        var items = new List<DesignerMenuItem>();
        if (kind == DesignerMenuTargetKind.Form)
        {
            items.Add(new(DesignerMenuCommand.Paste, "&Paste",
                Enabled: canPaste));
            items.Add(DesignerMenuItem.Sep);
            items.Add(new(DesignerMenuCommand.Properties,
                "P&roperties"));
            return items;
        }

        var single = selectionCount <= 1;
        items.Add(new(DesignerMenuCommand.Cut, "Cu&t"));
        items.Add(new(DesignerMenuCommand.Copy, "&Copy"));
        items.Add(new(DesignerMenuCommand.Paste, "&Paste",
            Enabled: canPaste));
        items.Add(new(DesignerMenuCommand.Delete, "&Delete"));
        items.Add(DesignerMenuItem.Sep);
        if (kind != DesignerMenuTargetKind.Menu)
        {
            items.Add(new(DesignerMenuCommand.BringToFront,
                "Bring to &Front"));
            items.Add(new(DesignerMenuCommand.SendToBack,
                "Send to &Back"));
            items.Add(DesignerMenuItem.Sep);
            items.Add(new(DesignerMenuCommand.Lock, "&Lock",
                Checked: locked));
            items.Add(DesignerMenuItem.Sep);
        }
        if (kind == DesignerMenuTargetKind.Ocx && single)
        {
            var ocxItems = new List<DesignerMenuItem>();
            if (hasPropertyPages)
                ocxItems.Add(new(
                    DesignerMenuCommand.OcxPropertyPages,
                    "Properties..."));
            if (verbs is not null)
                foreach (var verb in verbs)
                    ocxItems.Add(new(DesignerMenuCommand.OcxVerb,
                        verb.Name, Enabled: verb.Enabled,
                        Checked: verb.Checked, VerbId: verb.VerbId));
            if (ocxItems.Count > 0)
            {
                items.AddRange(ocxItems);
                items.Add(DesignerMenuItem.Sep);
            }
        }
        items.Add(new(DesignerMenuCommand.Properties, "P&roperties"));
        return items;
    }
}
