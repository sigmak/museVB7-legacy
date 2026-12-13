namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// VB6 extender-property routing for OCX controls (2026-12-14 user
// test: fpSpread in the x86 IDE hosted for real, then activation
// "failed" with "FPUSpreadADO.fpSpread has no member 'Height'
// (GetIDsOfNames HRESULT 0x80020006; VB6 error 438)").
//
// Height/Left/Top/Width/Visible/TabIndex/Tag/Name/Container/Parent
// and friends are EXTENDER properties: the container (VB6, VS, and
// here VbAxHost) provides them, they are NOT members of the OCX.
// Forwarding them through IDispatch is a category error — the OCX
// correctly answers DISP_E_UNKNOWNNAME. VB6/VB.NET/C# never send
// them to the control; neither may we, on any path: designer
// property application, .frm loading, inspector edits, generated
// runtime code, or the typed wrapper facade.
//
// This file is the single routing table every path consults. It is
// also linked into VB7.WinForms (internal there) so the runtime
// host enforces the same rule as a safety net: a host-only name
// reaching SetMember/SetOcxProperty is applied to the host control,
// never dispatched.
// ---------------------------------------------------------------------

/// <summary>Where a design-time/runtime property assignment for an
/// OCX control must go.</summary>
#if VB7_LINKED_INTERNAL
internal
#else
public
#endif
enum AxPropertyRoute
{
    /// <summary>Container extender property: apply to the host
    /// control (bounds in twips, Visible, TabIndex, ...). Never
    /// forwarded to the OCX, even when the type library declares a
    /// stock property of the same name.</summary>
    Host,

    /// <summary>Host property that also forwards to the OCX when it
    /// declares one (OLE BackColor/ForeColor, MousePointer,
    /// Caption): set the host, try the OCX, absence is a no-op.</summary>
    HostAndOcxTry,

    /// <summary>Real type-library member: dispatch to the OCX.</summary>
    Ocx,

    /// <summary>Not in the type library and not an extender: try
    /// late-bound by name; a missing member is logged and skipped,
    /// never an activation failure.</summary>
    LateBoundTry,

    /// <summary>VB6 extender persistence (_ExtentX/_ExtentY/_Version/
    /// _StockProps, VB7Dock/VB7Anchors): already represented by the
    /// host geometry/layout; nothing to apply.</summary>
    Skip,
}

#if VB7_LINKED_INTERNAL
internal
#else
public
#endif
static class AxExtender
{
    /// <summary>Extender properties the container owns outright.
    /// The OCX is never asked for these.</summary>
    private static readonly HashSet<string> HostOnlyMembers =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "Left", "Top", "Width", "Height",
            "Name", "Index", "TabIndex", "TabStop",
            "Enabled", "Visible", "Tag",
            "Container", "Parent",
            "ToolTipText", "HelpContextID", "WhatsThisHelpID",
            "DragMode", "DragIcon",
            "Dock", "Anchor", "Anchors",
        };

    /// <summary>Host properties that forward to a same-named OCX
    /// stock property when present (VB6 behavior for OLE colors).</summary>
    private static readonly HashSet<string> HostForwardMembers =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "BackColor", "ForeColor", "MousePointer", "Caption",
        };

    /// <summary>Every member the host provides with VB6 extender
    /// semantics; the generated facade does not regenerate these
    /// (code access resolves to the host member: geometry in twips,
    /// Visible/Enabled/TabIndex/... on the host control).</summary>
    public static IReadOnlyCollection<string> HostMembers { get; } =
        HostOnlyMembers.Concat(HostForwardMembers)
            .Where(name => name != "Caption")
            .ToArray();
    // Caption stays facade-generated when the OCX declares it
    // (typed member); the host Caption is the fallback.

    public static bool IsHostOnly(string name) =>
        HostOnlyMembers.Contains(name);

    public static bool IsHostForward(string name) =>
        HostForwardMembers.Contains(name);

    /// <summary>True for any member the host provides (facade must
    /// not regenerate it as a dispatch member).</summary>
    public static bool IsHostMember(string name) =>
        HostOnlyMembers.Contains(name) ||
        (HostForwardMembers.Contains(name) &&
         !name.Equals("Caption", StringComparison.OrdinalIgnoreCase));

    /// <summary>VB6/VB7 persistence keys that are not properties to
    /// apply at all (_ExtentX etc. duplicate Left/Top/Width/Height;
    /// VB7Dock/VB7Anchors are layout, applied separately).</summary>
    public static bool IsPersistenceKey(string name) =>
        name.StartsWith('_') ||
        name.Equals("VB7Dock", StringComparison.OrdinalIgnoreCase) ||
        name.Equals("VB7Anchors", StringComparison.OrdinalIgnoreCase);

    /// <summary>Route one property assignment. inTypeLib = the
    /// coclass model declares a writable property of this name.
    /// Extender names win over the type library: some libraries
    /// declare stock Height/Width that the control does not
    /// actually dispatch (fpSpread), and the container value is
    /// the VB6 meaning either way.</summary>
    public static AxPropertyRoute Route(string name, bool inTypeLib)
    {
        if (IsPersistenceKey(name)) return AxPropertyRoute.Skip;
        if (HostOnlyMembers.Contains(name)) return AxPropertyRoute.Host;
        if (HostForwardMembers.Contains(name))
            return AxPropertyRoute.HostAndOcxTry;
        return inTypeLib
            ? AxPropertyRoute.Ocx
            : AxPropertyRoute.LateBoundTry;
    }

    /// <summary>DISP_E_UNKNOWNNAME / DISP_E_MEMBERNOTFOUND: the OCX
    /// does not have the member. During design-time/.frm property
    /// application this is log-and-skip, never activation failure.</summary>
    public static bool IsUnknownMemberHResult(int hresult) =>
        hresult == unchecked((int)0x80020006) || // DISP_E_UNKNOWNNAME
        hresult == unchecked((int)0x80020003);   // DISP_E_MEMBERNOTFOUND

    /// <summary>Unknown-member detection from an exception: COM
    /// HRESULT when present, else the 438 message shape our own
    /// ResolveDispId throws.</summary>
    public static bool IsUnknownMemberFailure(
        int? hresult, string? message) =>
        (hresult is { } hr && IsUnknownMemberHResult(hr)) ||
        (message is not null &&
         (message.Contains("0x80020006",
              StringComparison.OrdinalIgnoreCase) ||
          message.Contains("0x80020003",
              StringComparison.OrdinalIgnoreCase) ||
          message.Contains("has no member",
              StringComparison.OrdinalIgnoreCase)));
}
