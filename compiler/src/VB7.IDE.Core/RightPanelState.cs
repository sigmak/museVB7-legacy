namespace VB7.Ide;

// ---------------------------------------------------------------------
// Right-panel (Toolbox + Object Inspector) activation state, and
// active-document tracking (headless, unit-tested).
//
// Root cause of the 2026-12-13 Windows test bug "Toolbox is visible
// but cannot be used, Object Inspector cannot be used": the IDE
// learned which document was active ONLY from the document
// TabControl's SelectedIndexChanged event. That event does not
// fire for the first tab added before the control's handle exists
// (the startup form opened from the MainForm constructor), so the
// active view stayed null, the palette stayed disabled and the
// inspector stayed unbound — while the form's Design tab was
// plainly on screen. Clicking the already-selected tab does not
// fire the event either, so there was no way to recover.
//
// Fix: opening a document activates it explicitly
// (ActiveDocumentTracker.Opened), selection changes still update
// it, and the shell re-syncs from the selected tab as a fallback.
// The enabled/bound/hint decision itself is a pure function of
// (toolbox visible, active view kind) so every transition —
// empty IDE, form Design, form Code, module, tab switch, close —
// is verified headlessly.
// ---------------------------------------------------------------------

/// <summary>What the center area is showing, for right-panel
/// activation purposes.</summary>
public enum ActiveViewKind
{
    /// <summary>No document open (empty IDE).</summary>
    None,
    /// <summary>A form's Design tab: palette + inspector live.</summary>
    FormDesign,
    /// <summary>A form's Code tab.</summary>
    FormCode,
    /// <summary>A module/class code document.</summary>
    CodeOnly,
}

/// <summary>Resolved right-panel state for one moment in time.</summary>
public readonly record struct RightPanelState(
    bool PanelVisible,
    bool PaletteEnabled,
    bool InspectorBound,
    bool HintVisible)
{
    public static RightPanelState Resolve(bool toolboxVisible,
        ActiveViewKind activeView)
    {
        var design = activeView == ActiveViewKind.FormDesign;
        return new RightPanelState(
            PanelVisible: toolboxVisible,
            PaletteEnabled: design,
            InspectorBound: design,
            HintVisible: !design);
    }
}

/// <summary>
/// Tracks the active document view without depending on a single
/// UI event: Opened() activates explicitly (the startup-form case
/// where SelectedIndexChanged never fires), Selected() follows
/// tab switches, Closed() falls back to whatever tab is selected
/// now, Cleared() empties (project switch / empty IDE).
/// </summary>
public sealed class ActiveDocumentTracker<T> where T : class
{
    public T? Active { get; private set; }

    /// <summary>A document was opened and shown: it is active,
    /// whether or not a selection-changed event follows.</summary>
    public void Opened(T view) => Active = view;

    /// <summary>The selected tab changed (or was re-synced from
    /// the tab control as a missed-event fallback).</summary>
    public void Selected(T? view) => Active = view;

    /// <summary>A document closed; fallback is the view whose tab
    /// is selected after the close (null when none remain).</summary>
    public void Closed(T view, T? fallback)
    {
        if (Active == view) Active = fallback;
    }

    public void Cleared() => Active = null;
}
