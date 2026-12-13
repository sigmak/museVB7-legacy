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
            // OLEIVERB_PROPERTIES (-7) is the control's OWN
            // designer entry (fpSpread's Spread designer). When
            // the control offers it, it wins over the generic
            // ISpecifyPropertyPages frame — for fpSpread that
            // frame only exposes a Font page, and dropping the
            // -7 verb (the old mapping) left the real designer
            // unreachable from the menu (2026-12-14).
            var hasPropertiesVerb = verbs is not null &&
                verbs.Any(v => v.VerbId ==
                    OcxVerbMapping.VerbProperties);
            if (hasPropertyPages && !hasPropertiesVerb)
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

/// <summary>
/// Lifetime of one shown designer context menu (headless).
///
/// 2026-12-14 Windows test: picking any item from the fpSpread
/// popup threw ObjectDisposedException ('ContextMenuStrip').
/// Cause: the shell disposed the strip synchronously in its
/// Closed handler, but WinForms raises Closed BEFORE dispatching
/// the clicked item's Click — the click then touched the disposed
/// strip. The strip must outlive the click dispatch: Closed only
/// schedules disposal (the shell posts it to the message queue,
/// which runs after the click has been delivered), an item click
/// executes exactly once while the strip is still alive, and the
/// deferred tick finally disposes — whether the menu was
/// dismissed without a pick or a command ran.
/// </summary>
public sealed class DesignerContextMenuLifetime
{
    public bool IsClosed { get; private set; }
    public bool IsDisposed { get; private set; }
    public bool CommandExecuted { get; private set; }

    /// <summary>An item was clicked. Returns true when the caller
    /// should execute the command now (strip still alive, first
    /// click only); false after disposal or a duplicate click.</summary>
    public bool ItemClicked()
    {
        if (IsDisposed || CommandExecuted) return false;
        CommandExecuted = true;
        return true;
    }

    /// <summary>The menu closed. Never dispose here — the item
    /// Click may not have been dispatched yet. Returns true when
    /// the caller should schedule the deferred disposal tick.</summary>
    public bool Closed()
    {
        if (IsClosed || IsDisposed) return false;
        IsClosed = true;
        return true;
    }

    /// <summary>Deferred disposal tick (posted to the message
    /// queue from Closed, so it runs after any pending item
    /// Click). Returns true exactly once, when the caller should
    /// dispose the strip now.</summary>
    public bool DeferredDispose()
    {
        if (!IsClosed || IsDisposed) return false;
        IsDisposed = true;
        return true;
    }
}

/// <summary>Actions behind the designer context menu. The shell
/// supplies one callback per command; Dispatch is the single
/// routing table (headless-tested) so a menu item can never be
/// wired to the wrong handler or silently no-op: every enabled
/// item executes exactly its own action, OCX verbs carry their
/// verb id through, and only separators/disabled items do
/// nothing (2026-12-14 fpSpread popup audit).</summary>
public sealed record DesignerMenuActions(
    Action Cut, Action Copy, Action Paste, Action Delete,
    Action BringToFront, Action SendToBack, Action Lock,
    Action Properties, Action OcxPropertyPages,
    Action<int> OcxVerb);

public static class DesignerMenuDispatch
{
    public static void Dispatch(DesignerMenuItem item,
        DesignerMenuActions actions)
    {
        if (!item.Enabled) return;
        switch (item.Command)
        {
            case DesignerMenuCommand.Cut: actions.Cut(); break;
            case DesignerMenuCommand.Copy: actions.Copy(); break;
            case DesignerMenuCommand.Paste: actions.Paste(); break;
            case DesignerMenuCommand.Delete:
                actions.Delete(); break;
            case DesignerMenuCommand.BringToFront:
                actions.BringToFront(); break;
            case DesignerMenuCommand.SendToBack:
                actions.SendToBack(); break;
            case DesignerMenuCommand.Lock: actions.Lock(); break;
            case DesignerMenuCommand.Properties:
                actions.Properties(); break;
            case DesignerMenuCommand.OcxPropertyPages:
                actions.OcxPropertyPages(); break;
            case DesignerMenuCommand.OcxVerb:
                actions.OcxVerb(item.VerbId); break;
            case DesignerMenuCommand.Separator: break;
        }
    }
}
