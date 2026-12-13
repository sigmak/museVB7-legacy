namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// OCX verb enumeration mapping (IOleObject::EnumVerbs -> designer
// context menu). 2026-12-14 user follow-up: right-clicking a placed
// OCX/DLL control must show a popup menu, and where the control
// provides one, its designer window — property pages
// (ISpecifyPropertyPages) and/or custom verbs (About, a control
// designer verb, ...) executed via IOleObject::DoVerb, like
// VB6/VS. This file is the pure mapping from raw OLEVERB entries
// to menu verbs, headless-tested; VbAxHost does the COM calls.
// Linked into VB7.WinForms (internal there) like AxExtender.
// ---------------------------------------------------------------------

/// <summary>One raw OLEVERB entry as enumerated.</summary>
#if VB7_LINKED_INTERNAL
internal
#else
public
#endif
readonly record struct OcxVerbRaw(
    int VerbId, string? Name, uint Flags, uint Attribs);

/// <summary>One menu-ready OCX verb.</summary>
#if VB7_LINKED_INTERNAL
internal
#else
public
#endif
readonly record struct OcxVerbInfo(
    int VerbId, string Name, bool Enabled, bool Checked);

#if VB7_LINKED_INTERNAL
internal
#else
public
#endif
static class OcxVerbMapping
{
    // Standard OLE verbs (negative ids). The container-action ones
    // (show/open/hide/activate) are not menu items — the designer
    // already hosts the control in place. Properties (-7) IS a
    // menu item and is kept even when ISpecifyPropertyPages pages
    // exist: -7 is the control's own designer (fpSpread's Spread
    // designer), while the generic property frame may expose only
    // a Font page. DesignerContextMenu.Build then drops the
    // generic "Properties..." entry instead of this verb.
    public const int VerbPrimary = 0;
    public const int VerbShow = -1;
    public const int VerbOpen = -2;
    public const int VerbHide = -3;
    public const int VerbUiActivate = -4;
    public const int VerbInPlaceActivate = -5;
    public const int VerbDiscardUndoState = -6;
    public const int VerbProperties = -7;

    // OLEVERB fuFlags are MF_* menu flags.
    private const uint MfGrayed = 0x0001;
    private const uint MfDisabled = 0x0002;
    private const uint MfChecked = 0x0008;

    // OLEVERBATTRIB_ONCONTAINERMENU: the verb belongs on the
    // container's context menu.
    private const uint AttribOnContainerMenu = 0x0002;

    /// <summary>Map enumerated verbs to context-menu entries, in
    /// enumeration order, duplicates by id removed. Named custom
    /// verbs (About, designer verbs) are kept even when the
    /// control forgot the ONCONTAINERMENU attribute — VB6 shows
    /// them, and a verb the user cannot reach is a missing
    /// feature. Unnamed entries and container-action standard
    /// verbs are dropped.</summary>
    public static IReadOnlyList<OcxVerbInfo> Map(
        IEnumerable<OcxVerbRaw> rawVerbs,
        // Kept for call-site compatibility; the -7 verb is no
        // longer dropped when pages exist (see above).
        bool hasPropertyPages = false)
    {
        var result = new List<OcxVerbInfo>();
        var seen = new HashSet<int>();
        foreach (var raw in rawVerbs)
        {
            var name = raw.Name?.Trim();
            if (string.IsNullOrEmpty(name)) continue;
            if (!seen.Add(raw.VerbId)) continue;
            switch (raw.VerbId)
            {
                case VerbShow or VerbOpen or VerbHide or
                    VerbUiActivate or VerbInPlaceActivate or
                    VerbDiscardUndoState:
                    continue;
            }
            // A negative id we don't know, without the container-
            // menu attribute, is a container action, not a menu
            // verb. Custom (non-negative) verbs always show.
            if (raw.VerbId < 0 &&
                (raw.Attribs & AttribOnContainerMenu) == 0 &&
                raw.VerbId != VerbProperties)
                continue;
            result.Add(new OcxVerbInfo(
                raw.VerbId, name,
                Enabled: (raw.Flags & (MfGrayed | MfDisabled)) == 0,
                Checked: (raw.Flags & MfChecked) != 0));
        }
        return result;
    }
}
