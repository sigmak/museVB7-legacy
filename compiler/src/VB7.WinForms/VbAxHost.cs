using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;
using VB7.Compiler.ActiveX;

namespace VB7.WinForms;

// ---------------------------------------------------------------------
// Real ActiveX (OCX) hosting (2026-12-13): the shared runtime host
// behind every generated OCX wrapper (VB7.Compiler.ActiveX.
// AxWrapperGenerator) and the designer canvas.
//
//   * AxHost does the OLE in-place activation (the hard part);
//     VbAxHost adds VB6 extender semantics (twips geometry, OLE
//     colors, Caption, Index, Move/ZOrder/SetFocus) matching the
//     other VB7.WinForms wrappers.
//   * Property/method access is late-bound IDispatch
//     (GetIDsOfNames + Invoke with manual VARIANT marshaling), so no
//     tlbimp/AxImp interop assembly is needed and the generated
//     facade stays thin. Dispids from the type library are used
//     directly; name resolution is the fallback (designer).
//   * Events arrive through IConnectionPointContainer with a generic
//     IDispatch sink (ICustomQueryInterface answers the event
//     interface IID with IDispatch, the standard dispinterface sink
//     trick), dispatched by dispid to the wrapper's typed events.
//   * Missing/unregistered/wrong-bitness OCX fails with a clear
//     message naming the CLSID and the fix, never a bare COMException
//     or a silent placeholder at run time. (The designer shows the
//     labeled VbOcxPlaceholder instead; see DesignCanvas.)
//
// Container site contract audit (2026-12-14, part B). AxHost's
// private OleInterfaces object is the IOleClientSite the control
// is sited with; it also implements IOleInPlaceSite (+ IOleWindow),
// IOleControlSite, ISimpleFrameSite, IGetVBAObject, IVBGetControl
// and IPropertyNotifySink, and AxHost answers ambient properties
// through that site's IDispatch ([DISPID=-7xx] InvokeMember):
//   UserMode       Site == null || !Site.DesignMode
//   Back/ForeColor Parent.BackColor / Parent.ForeColor (OLE color)
//   Font           Parent.Font as IFont;  DisplayName via the
//                  AxContainer name for the host;  LocaleId
//                  Thread.CurrentCulture.LCID;  MessageReflect /
//                  AutoClip true;  UIDead / ShowGrabHandles /
//                  ShowHatching / DisplayAsDefault false;
//                  RightToLeft from the parent chain. Everything
//                  else (SupportsMnemonics, ScaleUnits, TextAlign,
//                  Appearance, CodePage, ...) is NOT answered
//                  (null -> member-not-found), although
//                  IQuickActivate's QACONTAINER flags do claim
//                  SUPPORTSMNEMONICS + MESSAGEREFLECT + AUTOCLIP.
// AxHost also advises its OWN IPropertyNotifySink (descriptor
// refresh + IComponentChangeService from Site.GetService) and
// freezes events while depersisting. None of that surfaces to the
// VB7 designer, and two answers were wrong for us until now:
// Site was never set, so UserMode always answered TRUE in the
// designer, and the immediate parent's ForeColor/Font were the
// canvas theme, not the designed form's. What is OURS, below:
//   * a design ISite (DesignMode=true, Name=control name,
//     GetService -> null, deliberately: no IComponentChangeService,
//     so AxHost's sink never reads property values back through
//     descriptors — our sink + snapshot sync own that path),
//     applied when AmbientUserMode=false once parented (setting
//     Site makes AxHost create the OCX; unsited creation is what
//     fpSpread refuses, so parenting must come first);
//   * ambient mirror properties (UserMode/LocaleId/DisplayName/
//     Back/ForeColor/Font/SupportsMnemonics/MessageReflect) with
//     VB6 defaults, synced from the parent on siting and on
//     parent color/font change, each change notified via
//     IOleControl.OnAmbientPropertyChange with the CORRECT
//     DISPID_AMBIENT_* (the old table had MessageReflect=-710,
//     ScaleUnits=-706, TextAlign=-707, SupportsMnemonics=-712;
//     olectl.h says -706/-707/-708/-714);
//   * our own IPropertyNotifySink advise (a second sink on the
//     same connection point; OnChanged -> OcxPropertyChanged,
//     OnRequestEdit -> S_OK/allow) and an IOleObject IAdviseSink
//     advise (AxHost passes pAdviseSink=null to QuickActivate and
//     never advises one; OnDataChange/OnSave -> OcxPropertyChanged
//     with DISPID_UNKNOWN, view/rename/close are diagnostics only
//     — a view change is a repaint, not a document edit);
//   * ref-counted FreezeOcxEvents + suppression of our notify
//     dispatch while frozen / applying design-time state / inside
//     a property-page or verb dialog, so a control that fires
//     OnChanged from a property GET (the ASURT 20190 class) cannot
//     recurse into the designer or rebuild the canvas under a
//     modal dialog. The post-dialog snapshot sync persists edits.
// Honest limits: the site ANSWERS above belong to AxHost and
// cannot be overridden from a subclass; our ambient properties
// mirror/notify them and the designer makes the parent (form
// client area / container visual) carry the form's colors/font
// so the answers are the form's. SupportsMnemonics is claimed
// only via QuickActivate flags, not via the ambient dispid.
// ---------------------------------------------------------------------

/// <summary>Value conversions for generated OCX facades: IDispatch
/// results arrive as boxed VARIANTs (short/int/double/string/bool/
/// DateTime/decimal/object/VB.Empty/null) and are coerced to the
/// facade type with VB6-ish leniency (Empty/Null -> 0/""/False).</summary>
public static class VbAxConvert
{
    public static int ToInt32(object? value) => value switch
    {
        null => 0,
        VB7.VB.VBEmpty => 0,
        bool flag => flag ? -1 : 0,
        string text => int.TryParse(text, out var parsed) ? parsed : 0,
        IConvertible convertible =>
            Convert.ToInt32(convertible,
                System.Globalization.CultureInfo.InvariantCulture),
        _ => 0,
    };

    public static long ToInt64(object? value) => value switch
    {
        null => 0,
        VB7.VB.VBEmpty => 0,
        bool flag => flag ? -1 : 0,
        IConvertible convertible =>
            Convert.ToInt64(convertible,
                System.Globalization.CultureInfo.InvariantCulture),
        _ => 0,
    };

    public static double ToDouble(object? value) => value switch
    {
        null => 0,
        VB7.VB.VBEmpty => 0,
        bool flag => flag ? -1 : 0,
        IConvertible convertible =>
            Convert.ToDouble(convertible,
                System.Globalization.CultureInfo.InvariantCulture),
        _ => 0,
    };

    public static bool ToBoolean(object? value) => value switch
    {
        null => false,
        VB7.VB.VBEmpty => false,
        bool flag => flag,
        string text => bool.TryParse(text, out var parsed) && parsed,
        IConvertible convertible =>
            Convert.ToDouble(convertible,
                System.Globalization.CultureInfo.InvariantCulture) != 0,
        _ => false,
    };

    public static string ToStringValue(object? value) => value switch
    {
        null => "",
        VB7.VB.VBEmpty => "",
        string text => text,
        bool flag => flag ? "True" : "False",
        IConvertible convertible => Convert.ToString(convertible,
            System.Globalization.CultureInfo.InvariantCulture) ?? "",
        _ => value.ToString() ?? "",
    };

    public static DateTime ToDateTime(object? value) => value switch
    {
        DateTime date => date,
        double number => SafeFromOaDate(number),
        IConvertible convertible => SafeFromOaDate(
            Convert.ToDouble(convertible,
                System.Globalization.CultureInfo.InvariantCulture)),
        _ => VB7.VB.ZeroDate,
    };

    private static DateTime SafeFromOaDate(double value)
    {
        try { return DateTime.FromOADate(value); }
        catch (ArgumentException) { return VB7.VB.ZeroDate; }
    }

    public static decimal ToDecimal(object? value) => value switch
    {
        decimal number => number,
        IConvertible convertible => Convert.ToDecimal(convertible,
            System.Globalization.CultureInfo.InvariantCulture),
        _ => 0m,
    };

    /// <summary>Enum-typed facade value from a boxed VARIANT.</summary>
    public static T ToEnum<T>(object? value) where T : struct, Enum =>
        (T)Enum.ToObject(typeof(T), ToInt32(value));

    /// <summary>SAFEARRAY result -> typed array. The host already
    /// materializes VT_ARRAY as a CLR array (typed when the element
    /// VARTYPE is known, object[] for VT_VARIANT); this coerces
    /// element-wise so e.g. a VT_ARRAY|VT_I2 result still fills an
    /// int[] facade slot. Null/Empty -> empty array (VB6 arrays
    /// are never null).</summary>
    public static T[] ToArray<T>(object? value,
        Func<object?, T> convert)
    {
        switch (value)
        {
            case null:
            case VB7.VB.VBEmpty:
                return Array.Empty<T>();
            case T[] typed:
                return typed;
            case Array array:
            {
                var result = new T[array.Length];
                var i = 0;
                foreach (var item in array)
                    result[i++] = convert(item);
                return result;
            }
            default:
                return new[] { convert(value) };
        }
    }

    public static object?[] ToObjectArray(object? value) =>
        ToArray<object?>(value, item => item);
    public static string[] ToStringArray(object? value) =>
        ToArray(value, ToStringValue);
    public static int[] ToInt32Array(object? value) =>
        ToArray(value, ToInt32);
    public static long[] ToInt64Array(object? value) =>
        ToArray(value, ToInt64);
    public static double[] ToDoubleArray(object? value) =>
        ToArray(value, ToDouble);
    public static bool[] ToBooleanArray(object? value) =>
        ToArray(value, ToBoolean);
    public static DateTime[] ToDateTimeArray(object? value) =>
        ToArray(value, ToDateTime);
    public static decimal[] ToDecimalArray(object? value) =>
        ToArray(value, ToDecimal);
}

/// <summary>The VB6 "argument omitted" sentinel: an optional
/// parameter with no type-library default must reach the OCX as
/// VT_ERROR/DISP_E_PARAMNOTFOUND (Type.Missing semantics), not as
/// 0/"" — controls branch on IsMissing (Farpoint optional args).
/// Generated facades substitute this when the caller omits such an
/// argument; codegen may pass it directly too.</summary>
public static class VbAxMissing
{
    public static readonly object Value = new MissingSentinel();
    private sealed class MissingSentinel
    {
        public override string ToString() => "<Missing>";
    }
    public static bool IsMissing(object? value) =>
        ReferenceEquals(value, Value) || value is Type { } t &&
        t == typeof(System.Reflection.Missing) ||
        value == System.Reflection.Missing.Value;
}

/// <summary>Pure container-site contract logic: ambient dispids
/// and defaults, property-notify dispatch decision, freeze
/// pairing. No WinForms/COM types in any signature, so the
/// headless checks can load this one type from VB7.WinForms.dll
/// on Linux and drive it directly (the COM half cannot run
/// there). VbAxHost is the only caller; keep it that way.</summary>
public static class VbAxSiteContract
{
    // DISPID_AMBIENT_* (olectl.h). The pre-2026-12-14 table in
    // VbAxHost.AmbientDispId had MessageReflect/ScaleUnits/
    // TextAlign/SupportsMnemonics shifted; these are the header
    // values and AmbientDispId now aliases them.
    public const int AmbientBackColor = -701;
    public const int AmbientDisplayName = -702;
    public const int AmbientFont = -703;
    public const int AmbientForeColor = -704;
    public const int AmbientLocaleId = -705;
    public const int AmbientMessageReflect = -706;
    public const int AmbientScaleUnits = -707;
    public const int AmbientTextAlign = -708;
    public const int AmbientUserMode = -709;
    public const int AmbientUiDead = -710;
    public const int AmbientShowGrabHandles = -711;
    public const int AmbientShowHatching = -712;
    public const int AmbientDisplayAsDefault = -713;
    public const int AmbientSupportsMnemonics = -714;
    public const int AmbientAutoClip = -715;
    public const int AmbientAppearance = -716;
    public const int AmbientCodePage = -725;
    public const int AmbientPalette = -726;
    public const int AmbientCharset = -727;
    public const int AmbientRightToLeft = -732;

    /// <summary>DISPID_UNKNOWN: OnChanged/OnAmbientPropertyChange
    /// with this id means "an unspecified set changed".</summary>
    public const int DispIdUnknown = -1;

    // Container ambient defaults (VB6 container / AxHost site +
    // QuickActivate flags; see the audit at the top of the file).
    public const bool DefaultUserMode = true;
    public const bool DefaultSupportsMnemonics = true;
    public const bool DefaultMessageReflect = true;
    public const bool DefaultAutoClip = true;
    public const bool DefaultUiDead = false;
    public const bool DefaultShowGrabHandles = false;
    public const bool DefaultShowHatching = false;
    public const bool DefaultDisplayAsDefault = false;

    /// <summary>Effective ambient LocaleId: an explicitly set
    /// value wins; 0 (unset) means the current culture, which is
    /// also what AxHost's site answers.</summary>
    public static int ResolveLocaleId(int storedLocaleId,
        int currentCultureLocaleId) =>
        storedLocaleId != 0 ? storedLocaleId
                            : currentCultureLocaleId;

    /// <summary>What the host does with one IPropertyNotifySink
    /// OnChanged (or IAdviseSink data/save) notification.</summary>
    public enum NotifyAction
    {
        /// <summary>Raise OcxPropertyChanged(dispid).</summary>
        Raise,
        /// <summary>Events frozen (property page / verb /
        /// design-time apply): the snapshot sync owns edits.</summary>
        SuppressFrozen,
        /// <summary>Inside our own notify dispatch or design-time
        /// state application: a control firing OnChanged from a
        /// property get must not recurse into the designer.</summary>
        SuppressReentrant,
    }

    public static NotifyAction DecideNotify(int freezeDepth,
        int suppressDepth, bool inNotifyDispatch) =>
        inNotifyDispatch || suppressDepth > 0
            ? NotifyAction.SuppressReentrant
            : freezeDepth > 0
                ? NotifyAction.SuppressFrozen
                : NotifyAction.Raise;

    /// <summary>IAdviseSink callbacks: only data/save mean the
    /// persisted state changed. View change is a repaint, rename
    /// and close are lifecycle — none may dirty the document.</summary>
    public enum AdviseKind
    {
        DataChange, ViewChange, Rename, Save, Close,
    }

    public static bool AdviseMeansPropertyChanged(
        AdviseKind kind) =>
        kind is AdviseKind.DataChange or AdviseKind.Save;

    /// <summary>Ref-counted IOleControl.FreezeEvents pairing.
    /// FreezeEvents is a boolean on the control, but our callers
    /// nest (canvas dialog scope around host property-page scope
    /// around snapshot reads), so only the 0->1 and 1->0
    /// transitions may call COM. Unfreezing at depth 0 is an
    /// underflow: reported, never a COM call, depth stays 0.</summary>
    public struct FreezeCounter
    {
        public int Depth { get; private set; }
        public bool IsFrozen => Depth > 0;

        /// <summary>Enter a freeze scope; true when the caller
        /// must call FreezeEvents(true) on the control.</summary>
        public bool Freeze() => Depth++ == 0;

        /// <summary>Leave a freeze scope; true when the caller
        /// must call FreezeEvents(false). False also on
        /// underflow — check <see cref="Depth"/> via
        /// <see cref="TryUnfreeze"/> when it matters.</summary>
        public bool Unfreeze() => TryUnfreeze(out var callCom) &&
                                  callCom;

        public bool TryUnfreeze(out bool callCom)
        {
            callCom = false;
            if (Depth == 0) return false; // underflow
            callCom = --Depth == 0;
            return true;
        }
    }

    /// <summary>Ambient dispids to notify when the parent form's
    /// colors/font change (parent sync on siting passes all
    /// three true). Order is Back, Fore, Font.</summary>
    public static int[] ParentAmbientDispIds(bool backColorChanged,
        bool foreColorChanged, bool fontChanged)
    {
        var result = new List<int>(3);
        if (backColorChanged) result.Add(AmbientBackColor);
        if (foreColorChanged) result.Add(AmbientForeColor);
        if (fontChanged) result.Add(AmbientFont);
        return result.ToArray();
    }
}

/// <summary>StdFont values read back from an OCX Font property.</summary>
public sealed record VbAxFontInfo(
    string Name, double Size, bool Bold, bool Italic,
    bool Underline, bool Strikethrough, int Weight = 400,
    int Charset = 0);

/// <summary>AxHost-based ActiveX host with VB6 extender semantics and
/// late-bound IDispatch access. Generated wrappers derive from this;
/// the designer instantiates it directly when the type library is
/// known and the process bitness matches.</summary>
public class VbAxHost : AxHost, IVbControl
{
    private readonly string _clsid;
    private readonly string? _eventInterfaceId;
    private AxEventSink? _sink;
    private readonly List<(IConnectionPoint Point, int Cookie)>
        _connections = new();
    private bool _sinkAttached;
    // Design-time property sets (InitializeComponent) arrive before
    // the OCX is sited/activated; like AxHost BeginInit/EndInit they
    // are queued and applied when the OCX is created, instead of
    // forcing in-place activation without a parent. Method calls
    // and property reads force creation (VB6 Load semantics).
    private bool _ocxCreated;
    private bool _flushingQueue;
    private readonly List<QueuedOcxAction> _queue = new();
    // Site contract state (see audit at top): our property-notify
    // + advise sinks, freeze/suppress pairing, design site.
    private PropertyNotifySink? _notifySink;
    private IConnectionPoint? _notifyPoint;
    private int _notifyCookie;
    private AdviseSink? _adviseSink;
    private uint _adviseCookie;
    private VbAxSiteContract.FreezeCounter _freeze;
    private int _suppressNotifyDepth;
    private bool _inNotifyDispatch;
    private bool _designSitePending;
    private Control? _ambientParent;

    private sealed record QueuedOcxAction(
        string Kind, string Name, int DispId, object? Value,
        int VtHint, object?[]? IndexArgs, bool Strict,
        byte[]? Blob = null,
        (string Name, double Size, bool Bold, bool Italic,
         bool Underline, bool Strikethrough)? Font = null);

    public VbAxHost(string clsid)
        : this(clsid, "", null) { }

    public VbAxHost(string clsid, string ocxTypeName,
        string? eventInterfaceId)
        : base(clsid)
    {
        _clsid = clsid;
        OcxTypeName = ocxTypeName;
        _eventInterfaceId = eventInterfaceId;
    }

    /// <summary>Original OCX type name, e.g.
    /// "MSFlexGridLib.MSFlexGrid".</summary>
    public string OcxTypeName { get; set; }

    public string Clsid => _clsid;

    public int Index { get; set; } = -1;

    /// <summary>Generic event notification for the designer/direct
    /// host use; generated wrappers override OnOcxEvent instead.
    /// Arguments are the event's VARIANTs boxed; ByRef write-back is
    /// only supported through the typed wrapper events.</summary>
    public event Action<int, object?[]>? OcxEventReceived;

    /// <summary>Non-fatal OCX diagnostics (a design-time/.frm
    /// property the control does not have, skipped instead of
    /// failing activation). The designer routes this to the
    /// Output log; Diagnostics keeps every line for inspection.</summary>
    public event Action<string>? OcxDiagnostic;

    /// <summary>A bindable property changed on the live control
    /// (IPropertyNotifySink.OnChanged), or its persisted data
    /// changed (IAdviseSink OnDataChange/OnSave, reported as
    /// DISPID_UNKNOWN=-1). The designer marks the document dirty
    /// and refreshes the inspector; generated runtime wrappers
    /// may subscribe too. Never raised while events are frozen
    /// (property page / verb dialog — the snapshot sync owns
    /// those edits), while design-time state is being applied,
    /// or reentrantly from inside this event. Subscriber
    /// exceptions are isolated into OcxDiagnostic: a sink
    /// callback must never unwind into the OCX.</summary>
    public event Action<int>? OcxPropertyChanged;

    /// <summary>A queued design-time property set failed when
    /// applied to the live control (property name + message).
    /// The designer remembers it so read-back sync does not
    /// re-persist/re-dirty an un-appliable value (fpSpread
    /// TypeOwnerDrawStyle, 0x8000FFFF) on every menu action.</summary>
    public event Action<string, string>? OcxApplyFailed;

    private readonly List<string> _diagnostics = new();
    public IReadOnlyList<string> Diagnostics => _diagnostics;

    internal void ReportDiagnostic(string line)
    {
        _diagnostics.Add(line);
        try { OcxDiagnostic?.Invoke(line); }
        catch (Exception ex)
            when (ex is not OutOfMemoryException)
        {
            // A diagnostic subscriber must never take the host
            // (or, via a COM sink callback, the OCX) down with it.
            _diagnostics.Add(
                "ActiveX: diagnostic subscriber failed: " +
                ex.Message.Split('\n')[0]);
        }
    }

    // ---- VB6 extender surface (twips / OLE colors) --------------------

    public new int Left
    {
        get => VbConvert.PxToTwips(base.Left);
        set => base.Left = VbConvert.TwipsToPx(value);
    }
    public new int Top
    {
        get => VbConvert.PxToTwips(base.Top);
        set => base.Top = VbConvert.TwipsToPx(value);
    }
    public new int Width
    {
        get => VbConvert.PxToTwips(base.Width);
        set => base.Width = VbConvert.TwipsToPx(value);
    }
    public new int Height
    {
        get => VbConvert.PxToTwips(base.Height);
        set => base.Height = VbConvert.TwipsToPx(value);
    }

    /// <summary>OLE BackColor: forwarded to the OCX BackColor
    /// property when it has one (VB6 behavior), else the WinForms
    /// background. Sets before the OCX is created are queued and
    /// applied at creation (InitializeComponent order); a missing
    /// OCX fails clearly when the form loads, as in VB6.</summary>
    public new int BackColor
    {
        get => TryGetOcxProperty("BackColor") is { } value
            ? VbAxConvert.ToInt32(value)
            : VbConvert.ToOle(base.BackColor);
        set
        {
            base.BackColor = VbConvert.FromOle(value);
            TrySetOcxProperty("BackColor", value, VtUInt32);
        }
    }

    public new int ForeColor
    {
        get => TryGetOcxProperty("ForeColor") is { } value
            ? VbAxConvert.ToInt32(value)
            : VbConvert.ToOle(base.ForeColor);
        set
        {
            base.ForeColor = VbConvert.FromOle(value);
            TrySetOcxProperty("ForeColor", value, VtUInt32);
        }
    }

    /// <summary>Caption forwards to the OCX Caption property when it
    /// has one; generated wrappers with a Caption property hide this
    /// with their typed member.</summary>
    public string Caption
    {
        get => TryGetOcxProperty("Caption") is { } value
            ? VbAxConvert.ToStringValue(value)
            : Text ?? "";
        set
        {
            Text = value;
            TrySetOcxProperty("Caption", value, VtBstr);
        }
    }

    private int _mousePointer;
    public int MousePointer
    {
        get => _mousePointer;
        set
        {
            _mousePointer = value;
            Cursor = VbConvert.MousePointerToCursor(value);
            TrySetOcxProperty("MousePointer", value, VtI4);
        }
    }

    // Container extender properties (AxExtender.HostOnlyMembers):
    // provided by the host, never dispatched to the OCX. Geometry
    // above (twips), Name/Index/TabIndex/TabStop/Enabled/Visible/
    // Tag/Parent come from Control; these complete the VB6 set so
    // code access compiles and behaves like VB6.
    public string ToolTipText { get; set; } = "";
    public int HelpContextID { get; set; }
    public bool WhatsThisHelpID { get; set; }
    public int DragMode { get; set; }
    public object? DragIcon { get; set; }

    /// <summary>VB6 Container extender: the containing control.
    /// Setting it reparents, as in VB6.</summary>
    public new Control? Container
    {
        get => Parent;
        set => Parent = value;
    }

    public void SetFocus() => Focus();
    public new void Move(params object?[] args) => VbMove.Apply(this, args);
    public void ZOrder(params object?[] args) => VbMove.ZOrder(this, args);

    // ---- OCX creation / failure reporting -------------------------------

    /// <summary>The underlying OCX object, created on demand.
    /// Throws InvalidOperationException with the CLSID, the likely
    /// cause (not registered / wrong bitness) and the fix when the
    /// control cannot be created.</summary>
    public object EnsureOcx()
    {
        object? ocx;
        try
        {
            ApplyLicenseKey();
            ocx = GetOcx();
        }
        catch (Exception ex)
        {
            throw CreationFailure(ex);
        }
        if (ocx is null) throw CreationFailure(null);
        if (!_ocxCreated)
        {
            _ocxCreated = true;
            FlushQueue();
        }
        return ocx;
    }

    protected override void AttachInterfaces()
    {
        base.AttachInterfaces();
        _ocxCreated = true;
        // Our sinks advise as soon as the object exists, before
        // queued design-time state is applied (FlushQueue
        // suppresses notify dispatch while applying it).
        AttachPropertyNotify();
        AttachAdviseSink();
        // A freeze taken before creation (dialog scope around
        // EnsureOcx) tracked depth only; apply it to the real
        // control now so event firing is actually frozen.
        if (_freeze.IsFrozen) CallFreezeEvents(true);
        FlushQueue();
    }

    protected override void OnParentChanged(EventArgs e)
    {
        base.OnParentChanged(e);
        // Ambient Back/ForeColor/Font are answered by AxHost's
        // site from the immediate parent, so siting is when the
        // mirror syncs from the parent form/container and the
        // control is told. Parent changes after siting notify
        // through the parent's Changed events (subscribed here,
        // unsubscribed from the previous parent).
        if (_ambientParent is not null)
            SubscribeAmbientParent(_ambientParent, subscribe: false);
        _ambientParent = Parent;
        if (_ambientParent is not null)
        {
            SubscribeAmbientParent(_ambientParent, subscribe: true);
            SyncAmbientFromParent(notify: true);
            // AmbientUserMode=false was set before parenting
            // (designer order): now that a parent exists, the
            // design site can be applied without forcing unsited
            // OCX creation.
            if (_designSitePending) ApplyDesignSite();
        }
    }

    private void SubscribeAmbientParent(Control parent,
        bool subscribe)
    {
        // AxHost hides BackColorChanged/FontChanged/etc. with
        // add-accessors that throw NotSupportedException, so a
        // host nested inside another OCX host cannot subscribe;
        // the siting sync still ran, later parent changes then
        // reach the control only via AxHost's own ambient notify.
        try
        {
            if (subscribe)
            {
                parent.BackColorChanged +=
                    OnAmbientParentBackColorChanged;
                parent.ForeColorChanged +=
                    OnAmbientParentForeColorChanged;
                parent.FontChanged +=
                    OnAmbientParentFontChanged;
            }
            else
            {
                parent.BackColorChanged -=
                    OnAmbientParentBackColorChanged;
                parent.ForeColorChanged -=
                    OnAmbientParentForeColorChanged;
                parent.FontChanged -=
                    OnAmbientParentFontChanged;
            }
        }
        catch (NotSupportedException) { /* AxHost parent: above */ }
    }

    private void OnAmbientParentBackColorChanged(
        object? sender, EventArgs e) =>
        SyncAmbientFromParent(back: true);

    private void OnAmbientParentForeColorChanged(
        object? sender, EventArgs e) =>
        SyncAmbientFromParent(fore: true);

    private void OnAmbientParentFontChanged(
        object? sender, EventArgs e) =>
        SyncAmbientFromParent(font: true);

    protected override void OnHandleCreated(EventArgs e)
    {
        // Handle creation can trigger OCX creation inside AxHost;
        // the license key must be in place before that.
        ApplyLicenseKey();
        base.OnHandleCreated(e);
        if (!_ocxCreated && GetOcx() is not null)
        {
            _ocxCreated = true;
            FlushQueue();
        }
    }

    private void FlushQueue()
    {
        if (_flushingQueue || _queue.Count == 0) return;
        _flushingQueue = true;
        // Applying stored design-time state is not a user edit:
        // OnChanged fired by these sets must not dirty the
        // document or recurse into the designer.
        _suppressNotifyDepth++;
        try
        {
            var queued = _queue.ToList();
            _queue.Clear();
            foreach (var action in queued)
            {
                try
                {
                    switch (action.Kind)
                    {
                        case "put":
                            SetOcxProperty(action.Name, action.DispId,
                                action.Value, action.VtHint,
                                action.IndexArgs);
                            break;
                        case "putref":
                            SetOcxPropertyRef(action.Name,
                                action.DispId, action.Value,
                                action.VtHint, action.IndexArgs);
                            break;
                        case "tryput":
                            TrySetOcxProperty(action.Name,
                                action.Value, action.VtHint);
                            break;
                        case "trymember":
                            TrySetMemberNow(action.Name,
                                action.Value, action.VtHint);
                            break;
                        case "blob":
                            LoadOcxBlob(action.Blob!);
                            break;
                        case "font":
                            var font = action.Font!.Value;
                            SetOcxFontProperty(
                                action.Name.Length > 0
                                    ? action.Name : "Font",
                                font.Name, font.Size, font.Bold,
                                font.Italic, font.Underline,
                                font.Strikethrough);
                            break;
                        case "picture":
                            SetOcxPicture(action.Name, action.Blob!);
                            break;
                    }
                }
                catch (Exception ex)
                    when (ex is not OutOfMemoryException)
                {
                    // Queued design-time/stored-state application
                    // NEVER fails activation: every failure is
                    // log-and-skip. Extender/unknown members
                    // (fpSpread 'Height'), volatile runtime state
                    // a polluted .frm stored (fpSpread
                    // 'ActiveCol', HRESULT 0x8000FFFF), a blob
                    // the control refuses — none of these may
                    // drop a successfully created control to a
                    // placeholder (2026-12-14). Direct runtime
                    // sets after creation stay strict; only the
                    // pre-creation queue is forgiving, like the
                    // VB6/VS designers applying stored state.
                    if (AxExtender.IsUnknownMemberFailure(
                            (ex as COMException)?.ErrorCode,
                            ex.Message))
                        ReportDiagnostic(
                            $"ActiveX: {DisplayName()} has no member " +
                            $"'{action.Name}' — design-time value " +
                            "skipped (extender/unknown property, " +
                            "not an activation failure).");
                    else
                    {
                        ReportDiagnostic(
                            $"ActiveX: {DisplayName()}." +
                            $"{action.Name} stored value not " +
                            $"applied: " +
                            ex.Message.Split('\n')[0] +
                            " (skipped; not an activation " +
                            "failure).");
                        if (action.Name.Length > 0)
                            OcxApplyFailed?.Invoke(action.Name,
                                ex.Message.Split('\n')[0]);
                    }
                }
            }
        }
        finally
        {
            _suppressNotifyDepth--;
            _flushingQueue = false;
        }
    }

    private InvalidOperationException CreationFailure(Exception? inner)
    {
        // Evidence-based diagnosis (AxActivation): both bitnesses
        // from the registered server's PE header, the registry
        // view it was found in, and the real HRESULT. The old
        // message guessed "bitness" whenever anything was
        // registered — wrong for licensed controls (Farpoint
        // Spread) and useless for missing dependencies.
        var name = OcxTypeName.Length > 0 ? OcxTypeName : "ActiveX control";
        return new InvalidOperationException(
            AxActivation.ComposeCreationFailure(
                name, _clsid, PeBitness.CurrentProcess,
                RegisteredServer(_clsid),
                AxActivation.ExtractHResult(inner),
                inner?.Message),
            inner);
    }

    /// <summary>True when the CLSID has an InprocServer32 registered
    /// (either registry view). Designer placeholder decision.</summary>
    public static bool IsRegistered(string clsid) =>
        RegisteredServerPath(clsid) is not null;

    /// <summary>Registered in-process server path for a CLSID,
    /// normalized (quotes stripped, environment variables
    /// expanded), from the registry view matching this process
    /// first — a same-CLSID registration in the other view must
    /// not shadow the one COM activation here can actually use.</summary>
    public static string? RegisteredServerPath(string clsid) =>
        RegisteredServer(clsid)?.Path;

    /// <summary>Full registration facts for a CLSID: server path,
    /// registry view, ThreadingModel, file existence and the
    /// server file's PE bitness.</summary>
    internal static AxRegisteredServer? RegisteredServer(
        string clsid)
    {
        foreach (var view in AxActivation.ViewsToProbe(
                     PeBitness.CurrentProcess))
        {
            try
            {
                using var root = RegistryKey.OpenBaseKey(
                    RegistryHive.ClassesRoot,
                    view == AxRegistryView.Registry32
                        ? RegistryView.Registry32
                        : RegistryView.Registry64);
                using var key = root.OpenSubKey(
                    $@"CLSID\{clsid}\InprocServer32");
                if (key?.GetValue(null) is not string raw ||
                    raw.Length == 0)
                    continue;
                var path = AxActivation.NormalizeServerPath(raw);
                var exists = File.Exists(path);
                return new AxRegisteredServer(
                    path, view,
                    key.GetValue("ThreadingModel") as string,
                    exists,
                    exists ? PeBitness.ReadFile(path)
                           : AxBitness.Unknown);
            }
            catch (Exception ex) when (ex is System.Security.SecurityException
                                           or UnauthorizedAccessException
                                           or IOException)
            {
                // Registry view unavailable: try the other view.
            }
        }
        return null;
    }

    // ---- late-bound IDispatch -------------------------------------------

    private const int VtI4 = 3;
    private const int VtBstr = 8;
    private const int VtUInt32 = 19;
    private const int DispIdPropertyPut = -3;

    internal IDispatch Dispatch =>
        (IDispatch)EnsureOcx();

    internal int ResolveDispId(IDispatch dispatch, string name, int dispid)
    {
        if (dispid != 0) return dispid;
        var hr = TryResolveDispId(dispatch, name, out var id);
        if (hr < 0)
            throw new InvalidOperationException(
                $"{DisplayName()} has no member '{name}' " +
                $"(GetIDsOfNames HRESULT 0x{hr:X8}; VB6 error 438).");
        return id;
    }

    /// <summary>IDispatch::GetIDsOfNames with manual buffers:
    /// rgNames is LPOLESTR* and rgDispId is DISPID*, plain C
    /// arrays — NOT SAFEARRAYs. The previous declaration
    /// (string[] + [Out] int[]) sent the [Out] array through
    /// MngdSafeArrayMarshaler, which walked a SAFEARRAY descriptor
    /// the callee had overwritten with raw DISPIDs and killed the
    /// x86 IDE designer with Internal CLR error 0x80131506
    /// (Farpoint fpSpread, FlushQueue, 2026-12-13). Same class as
    /// the ITypeInfo::GetNames helper crash: no array parameters
    /// on COM declarations, buffers via ComBuffers.</summary>
    internal static int TryResolveDispId(IDispatch dispatch,
        string name, out int dispid)
    {
        dispid = 0;
        var names = ComBuffers.AllocNameArray(
            new[] { name }, out var strings);
        var ids = ComBuffers.AllocInt32Buffer(1);
        try
        {
            var hr = dispatch.GetIDsOfNames(Guid.Empty, names, 1,
                0, ids);
            if (hr >= 0)
                dispid = ComBuffers.ReadInt32Buffer(ids, 1)[0];
            return hr;
        }
        finally
        {
            ComBuffers.FreeNameArray(names, strings);
            Marshal.FreeHGlobal(ids);
        }
    }

    /// <summary>Enumerate every connection point with a manual
    /// IConnectionPoint** buffer (Next's rgp is a C array of
    /// interface pointers, not a SAFEARRAY). Returned points are
    /// owned by the caller (Unadvise + ReleaseComObject).</summary>
    internal static List<IConnectionPoint> EnumConnectionPoints(
        IConnectionPointContainer container)
    {
        var points = new List<IConnectionPoint>();
        if (container.EnumConnectionPoints(out var enumerator) < 0 ||
            enumerator is null)
            return points;
        try
        {
            const int capacity = 4;
            var buffer = ComBuffers.AllocPointerBuffer(capacity);
            try
            {
                while (true)
                {
                    // Zero the slots: only fetched entries hold
                    // references we own.
                    for (var i = 0; i < capacity; i++)
                        Marshal.WriteIntPtr(buffer,
                            i * IntPtr.Size, IntPtr.Zero);
                    var hr = enumerator.Next(capacity, buffer,
                        out var fetched);
                    foreach (var ptr in ComBuffers.ReadPointerBuffer(
                                 buffer, fetched, capacity))
                    {
                        if (ptr == IntPtr.Zero) continue;
                        try
                        {
                            if (Marshal.GetTypedObjectForIUnknown(ptr,
                                    typeof(IConnectionPoint)) is
                                IConnectionPoint point)
                                points.Add(point);
                        }
                        finally { Marshal.Release(ptr); }
                    }
                    if (hr != 0 || fetched == 0) break;
                }
            }
            finally { Marshal.FreeHGlobal(buffer); }
        }
        finally { Marshal.ReleaseComObject(enumerator); }
        return points;
    }

    /// <summary>IStream::Write with a manual pv buffer (void*,
    /// not a SAFEARRAY).</summary>
    internal static int StreamWrite(IStream stream, byte[] bytes,
        out int written)
    {
        var buffer = ComBuffers.AllocByteBuffer(bytes);
        try
        {
            written = 0;
            return stream.Write(buffer, bytes.Length, ref written);
        }
        finally { Marshal.FreeHGlobal(buffer); }
    }

    /// <summary>IStream::Read with a manual pv buffer; returns
    /// the bytes actually read.</summary>
    internal static byte[] StreamRead(IStream stream, int length)
    {
        var buffer = ComBuffers.AllocZeroed(length);
        try
        {
            var read = 0;
            stream.Read(buffer, length, ref read);
            return ComBuffers.ReadByteBuffer(buffer,
                Math.Clamp(read, 0, Math.Max(0, length)));
        }
        finally { Marshal.FreeHGlobal(buffer); }
    }

    internal string DisplayName() =>
        OcxTypeName.Length > 0 ? OcxTypeName : "ActiveX control " + _clsid;

    // ---- extender routing safety net -----------------------------------
    // Every property path (designer, .frm, inspector, generated
    // code, late-bound SetMember) funnels through the methods
    // below. A container extender name is applied to / read from
    // this host control here, so no caller can accidentally
    // dispatch Height/Visible/TabIndex/... to the OCX, which
    // correctly has no such member (DISP_E_UNKNOWNNAME).

    internal bool TryApplyExtender(string name, object? value)
    {
        switch (name.ToLowerInvariant())
        {
            case "left": Left = VbAxConvert.ToInt32(value); return true;
            case "top": Top = VbAxConvert.ToInt32(value); return true;
            case "width": Width = VbAxConvert.ToInt32(value); return true;
            case "height": Height = VbAxConvert.ToInt32(value); return true;
            case "name": Name = VbAxConvert.ToStringValue(value); return true;
            case "index": Index = VbAxConvert.ToInt32(value); return true;
            case "tabindex":
                TabIndex = VbAxConvert.ToInt32(value); return true;
            case "tabstop":
                TabStop = VbAxConvert.ToBoolean(value); return true;
            case "enabled":
                Enabled = VbAxConvert.ToBoolean(value); return true;
            case "visible":
                Visible = VbAxConvert.ToBoolean(value); return true;
            case "tag": Tag = value; return true;
            case "tooltiptext":
                ToolTipText = VbAxConvert.ToStringValue(value);
                return true;
            case "helpcontextid":
                HelpContextID = VbAxConvert.ToInt32(value); return true;
            case "whatsthishelpid":
                WhatsThisHelpID = VbAxConvert.ToBoolean(value);
                return true;
            case "dragmode":
                DragMode = VbAxConvert.ToInt32(value); return true;
            case "dragicon": DragIcon = value; return true;
            case "container":
            case "parent":
                if (value is Control container) Parent = container;
                return true;
            case "dock":
                base.Dock = (DockStyle)Math.Clamp(
                    VbAxConvert.ToInt32(value), 0, 5);
                return true;
            case "anchor":
            case "anchors":
                return true; // layout applied by designer/codegen
            default:
                return false;
        }
    }

    internal bool TryGetExtender(string name, out object? value)
    {
        value = name.ToLowerInvariant() switch
        {
            "left" => Left,
            "top" => Top,
            "width" => Width,
            "height" => Height,
            "name" => Name,
            "index" => Index,
            "tabindex" => TabIndex,
            "tabstop" => TabStop,
            "enabled" => Enabled,
            "visible" => Visible,
            "tag" => Tag,
            "tooltiptext" => ToolTipText,
            "helpcontextid" => HelpContextID,
            "whatsthishelpid" => WhatsThisHelpID,
            "dragmode" => DragMode,
            "dragicon" => DragIcon,
            "container" => Container,
            "parent" => Parent,
            _ => null,
        };
        return AxExtender.IsHostOnly(name);
    }

    /// <summary>Property get by dispid (0 = resolve by name), with
    /// optional index arguments for indexed properties. Extender
    /// names read from the host, never the OCX.</summary>
    public object? GetOcxProperty(string name, int dispid = 0,
        object?[]? indexArgs = null)
    {
        if ((indexArgs is null or { Length: 0 }) &&
            TryGetExtender(name, out var extender))
            return extender;
        if (!_ocxCreated && indexArgs is null or { Length: 0 })
        {
            // Read-back of a queued design-time set.
            var queued = _queue.LastOrDefault(a =>
                a.Kind is "put" or "putref" or "tryput" &&
                a.Name.Equals(name,
                    StringComparison.OrdinalIgnoreCase));
            if (queued is not null) return queued.Value;
        }
        return InvokeDispatch(name, dispid,
            DispatchFlags.PropertyGet,
            indexArgs ?? Array.Empty<object?>(), null);
    }

    /// <summary>Property put (DISPATCH_PROPERTYPUT). vtHint is the
    /// type-library VARTYPE (0 = infer from the value).</summary>
    public void SetOcxProperty(string name, int dispid, object? value,
        int vtHint = 0, object?[]? indexArgs = null)
    {
        if ((indexArgs is null or { Length: 0 }) &&
            TryApplyExtender(name, value))
            return;
        if (!_ocxCreated)
        {
            _queue.Add(new QueuedOcxAction("put", name, dispid, value,
                vtHint, indexArgs, Strict: true));
            return;
        }
        var args = new List<object?>(indexArgs ?? Array.Empty<object?>())
        {
            value,
        };
        var hints = new int[args.Count];
        hints[^1] = vtHint;
        InvokeDispatch(name, dispid, DispatchFlags.PropertyPut,
            args.ToArray(), hints);
    }

    /// <summary>Property put by reference (DISPATCH_PROPERTYPUTREF,
    /// for object-valued properties).</summary>
    public void SetOcxPropertyRef(string name, int dispid, object? value,
        int vtHint = 0, object?[]? indexArgs = null)
    {
        if ((indexArgs is null or { Length: 0 }) &&
            TryApplyExtender(name, value))
            return;
        if (!_ocxCreated)
        {
            _queue.Add(new QueuedOcxAction("putref", name, dispid,
                value, vtHint, indexArgs, Strict: true));
            return;
        }
        var args = new List<object?>(indexArgs ?? Array.Empty<object?>())
        {
            value,
        };
        var hints = new int[args.Count];
        hints[^1] = vtHint;
        InvokeDispatch(name, dispid, DispatchFlags.PropertyPutRef,
            args.ToArray(), hints);
    }

    /// <summary>Method call; args is mutated in place for ByRef
    /// parameters (the generated facade reads them back).</summary>
    public object? InvokeOcxMethod(string name, int dispid,
        int[] vtHints, object?[] args) =>
        InvokeDispatch(name, dispid, DispatchFlags.Method, args, vtHints);

    /// <summary>Designer/extender probe: property get that returns
    /// null instead of throwing when the OCX is missing or has no
    /// such property. Never creates the OCX just to probe.</summary>
    public object? TryGetOcxProperty(string name)
    {
        try
        {
            if (!_ocxCreated)
                return _queue.LastOrDefault(a =>
                    a.Name.Equals(name,
                        StringComparison.OrdinalIgnoreCase))?.Value;
            return GetOcxProperty(name);
        }
        catch (Exception ex) when (ex is InvalidOperationException or
                                       COMException)
        {
            return null;
        }
    }

    /// <summary>Extender property set that is a no-op when the OCX
    /// has no such property (BackColor on a control without one),
    /// but still fails clearly when the OCX itself cannot be
    /// created — that distinction is the runtime missing-OCX error.</summary>
    public void TrySetOcxProperty(string name, object? value, int vtHint)
    {
        if (TryApplyExtender(name, value)) return;
        if (!_ocxCreated)
        {
            _queue.Add(new QueuedOcxAction("tryput", name, 0, value,
                vtHint, null, Strict: false));
            return;
        }
        var dispatch = Dispatch; // throws the clear creation error
        if (TryResolveDispId(dispatch, name, out var id) < 0)
            return; // control has no such property: extender no-op
        SetOcxProperty(name, id, value, vtHint);
    }

    // ---- public late-bound API (any member, incl. hidden) -------------
    // The generated facade covers the type library; this is the
    // escape hatch for everything else (members the facade cannot
    // express, name-based designer access, VB6 CallByName-style
    // code). Args arrays are mutated in place for ByRef slots when
    // vtHints mark them (hint | 0x4000); pass VbAxMissing.Value for
    // an omitted optional argument.

    /// <summary>Dispid of a member by name (throws VB6-438-style
    /// when absent). Hidden/restricted members resolve too.</summary>
    public int GetDispId(string name) =>
        ResolveDispId(Dispatch, name, 0);

    public bool TryGetDispId(string name, out int dispid)
    {
        dispid = 0;
        if (!_ocxCreated) return false;
        return TryResolveDispId(Dispatch, name, out dispid) >= 0;
    }

    /// <summary>True when the OCX has a member of this name
    /// (creates the OCX; false when it cannot be created).</summary>
    public bool HasMember(string name)
    {
        try { GetDispId(name); return true; }
        catch (InvalidOperationException) { return false; }
    }

    /// <summary>Call any method by name. The args array is mutated
    /// for ByRef parameters when vtHints are supplied.</summary>
    public object? CallMember(string name, object?[] args,
        int[]? vtHints = null) =>
        InvokeDispatch(name, 0, DispatchFlags.Method, args, vtHints);

    public object? CallMember(string name, params object?[] args) =>
        CallMember(name, args, null);

    /// <summary>Call any method by dispid (hidden members and
    /// standard dispids included; -4 is _NewEnum).</summary>
    public object? CallMemberByDispId(int dispid, object?[] args,
        int[]? vtHints = null) =>
        InvokeDispatchCore(Dispatch, DisplayName(),
            "dispid " + dispid, dispid, DispatchFlags.Method, args,
            vtHints);

    /// <summary>Get any property by name, indexed when indexArgs
    /// are given.</summary>
    public object? GetMember(string name,
        params object?[] indexArgs) =>
        GetOcxProperty(name, 0,
            indexArgs.Length == 0 ? null : indexArgs);

    public object? GetMemberByDispId(int dispid,
        params object?[] indexArgs) =>
        InvokeDispatchCore(Dispatch, DisplayName(),
            "dispid " + dispid, dispid,
            DispatchFlags.PropertyGet, indexArgs, null);

    /// <summary>Set any property by name (indexed when indexArgs
    /// precede the value in the overload below).</summary>
    public void SetMember(string name, object? value,
        int vtHint = 0) =>
        SetOcxProperty(name, 0, value, vtHint);

    public void SetMember(string name, object?[] indexArgs,
        object? value, int vtHint = 0) =>
        SetOcxProperty(name, 0, value, vtHint, indexArgs);

    public void SetMemberRef(string name, object? value,
        int vtHint = 0) =>
        SetOcxPropertyRef(name, 0, value, vtHint);

    /// <summary>Design-time/.frm property application: extender
    /// names go to the host, real members dispatch, and a member
    /// the OCX does not have is logged (OcxDiagnostic) and
    /// skipped — never an activation failure. Generated code for
    /// unknown .frm properties and the designer use this; explicit
    /// user-code SetMember stays strict (VB6 error 438).</summary>
    public void TrySetMember(string name, object? value,
        int vtHint = 0)
    {
        if (TryApplyExtender(name, value)) return;
        if (AxExtender.IsPersistenceKey(name)) return;
        if (!_ocxCreated)
        {
            _queue.Add(new QueuedOcxAction("trymember", name, 0,
                value, vtHint, null, Strict: false));
            return;
        }
        TrySetMemberNow(name, value, vtHint);
    }

    private void TrySetMemberNow(string name, object? value,
        int vtHint)
    {
        if (TryApplyExtender(name, value)) return;
        var dispatch = Dispatch; // creation failure stays clear
        if (TryResolveDispId(dispatch, name, out var id) < 0)
        {
            ReportDiagnostic(
                $"ActiveX: {DisplayName()} has no member '{name}' " +
                "— design-time value skipped (extender/unknown " +
                "property, not an activation failure).");
            return;
        }
        SetOcxProperty(name, id, value, vtHint);
    }

    public void SetMemberByDispId(int dispid, object? value,
        int vtHint = 0, bool byRef = false)
    {
        var args = new object?[] { value };
        InvokeDispatchCore(Dispatch, DisplayName(),
            "dispid " + dispid, dispid,
            byRef ? DispatchFlags.PropertyPutRef
                  : DispatchFlags.PropertyPut,
            args, new[] { vtHint });
    }

    /// <summary>Full-control invoke: method/get/put/putref by name
    /// or dispid (dispid 0 resolves by name; name may be "" when a
    /// dispid is given). Args mutated for ByRef hints.</summary>
    public object? InvokeMember(string name, int dispid,
        VbAxInvokeKind kind, object?[] args, int[]? vtHints = null) =>
        InvokeDispatch(name.Length > 0 ? name : "dispid " + dispid,
            dispid, kind switch
            {
                VbAxInvokeKind.PropertyGet =>
                    DispatchFlags.PropertyGet,
                VbAxInvokeKind.PropertyPut =>
                    DispatchFlags.PropertyPut,
                VbAxInvokeKind.PropertyPutRef =>
                    DispatchFlags.PropertyPutRef,
                _ => DispatchFlags.Method,
            }, args, vtHints);

    /// <summary>_NewEnum (DISPID -4) as a CLR enumerator for
    /// VB6 For Each over the control. Throws a clear error when
    /// the control is not enumerable.</summary>
    public System.Collections.IEnumerator GetOcxEnumerator()
    {
        var result = CallMemberByDispId(-4, Array.Empty<object?>());
        return VbAxEnumerator.FromObject(result, DisplayName());
    }

    // ---- property pages (ISpecifyPropertyPages) ------------------------

    /// <summary>Property-page CLSIDs the control offers
    /// (ISpecifyPropertyPages); empty when it has none.</summary>
    public Guid[] GetPropertyPageClsids()
    {
        var ocx = EnsureOcx();
        if (ocx is not ISpecifyPropertyPages specify)
            return Array.Empty<Guid>();
        var hr = specify.GetPages(out var pages);
        if (hr < 0 || pages.Count == 0 || pages.Elements == IntPtr.Zero)
            return Array.Empty<Guid>();
        try
        {
            var result = new Guid[pages.Count];
            for (var i = 0; i < pages.Count; i++)
                result[i] = Marshal.PtrToStructure<Guid>(
                    pages.Elements + i * Marshal.SizeOf<Guid>());
            return result;
        }
        finally { Marshal.FreeCoTaskMem(pages.Elements); }
    }

    /// <summary>True when the control offers property pages
    /// (AxHost.HasPropertyPages is the same probe on the base).</summary>
    public bool HasOcxPropertyPages =>
        GetPropertyPageClsids().Length > 0;

    /// <summary>Show the control's own property pages (the VB6
    /// design-time "(Custom)" dialog) via OleCreatePropertyFrame.
    /// Returns false when the control offers no pages; the
    /// designer then falls back to the Object Inspector. Edits
    /// apply to the live control; the designer re-reads property
    /// values afterwards. Events are frozen for the dialog:
    /// edits inside it are persisted by the designer's
    /// post-dialog snapshot sync, not by notify dispatch (which
    /// would rebuild the canvas under the modal frame).</summary>
    public bool ShowPropertyPages(IWin32Window? owner = null,
        string? caption = null)
    {
        var pages = GetPropertyPageClsids();
        if (pages.Length == 0) return false;
        using var frozen = FreezeOcxEventScope();
        var ocx = EnsureOcx();
        var unknown = Marshal.GetIUnknownForObject(ocx);
        var objects = Marshal.AllocHGlobal(IntPtr.Size);
        var pageIds = Marshal.AllocHGlobal(
            pages.Length * Marshal.SizeOf<Guid>());
        try
        {
            Marshal.WriteIntPtr(objects, unknown);
            for (var i = 0; i < pages.Length; i++)
                Marshal.StructureToPtr(pages[i],
                    pageIds + i * Marshal.SizeOf<Guid>(),
                    fDeleteOld: false);
            var hr = OleCreatePropertyFrame(
                owner?.Handle ?? Handle, 0, 0,
                caption ?? (OcxTypeName.Length > 0
                    ? OcxTypeName : Name),
                1, objects, (uint)pages.Length, pageIds,
                0, 0, IntPtr.Zero);
            if (hr < 0)
                throw new InvalidOperationException(
                    $"{DisplayName()}: OleCreatePropertyFrame " +
                    $"failed (HRESULT 0x{hr:X8}).");
            return true;
        }
        finally
        {
            Marshal.FreeHGlobal(objects);
            Marshal.FreeHGlobal(pageIds);
            Marshal.Release(unknown);
        }
    }


    // ---- verbs (IOleObject::EnumVerbs / DoVerb) ------------------------
    //
    // The control's own designer entries (About, a custom designer
    // verb, Properties) for the designer's right-click menu, like
    // VB6/VS. Enumeration mapping (which verbs are menu items) is
    // OcxVerbMapping, headless-tested; this is only the COM call.
    // OLEVERB entries are read through a manual buffer — an array
    // parameter would marshal as SAFEARRAY and crash the CLR (the
    // 2026-12-13 GetIDsOfNames lesson; the IdeCheck scan forbids
    // array parameters on every COM interface).

    /// <summary>Menu-ready verbs the control offers; empty when it
    /// has none or does not implement IOleObject verbs.</summary>
    public IReadOnlyList<(int VerbId, string Name, bool Enabled,
        bool Checked)> GetOcxVerbs()
    {
        var raw = new List<OcxVerbRaw>();
        try
        {
            if (EnsureOcx() is not IOleObject oleObject)
                return Array.Empty<(int, string, bool, bool)>();
            var hr = oleObject.EnumVerbs(out var enumerator);
            if (hr < 0 || enumerator is null)
                return Array.Empty<(int, string, bool, bool)>();
            try
            {
                var entrySize = Marshal.SizeOf<OleVerb>();
                var buffer = Marshal.AllocHGlobal(entrySize);
                try
                {
                    while (true)
                    {
                        Marshal.WriteIntPtr(buffer, IntPtr.Zero);
                        hr = enumerator.Next(1, buffer, out var fetched);
                        if (hr < 0 || fetched == 0) break;
                        var entry = Marshal.PtrToStructure<OleVerb>(
                            buffer);
                        var name = entry.Name == IntPtr.Zero
                            ? null
                            : Marshal.PtrToStringUni(entry.Name);
                        if (entry.Name != IntPtr.Zero)
                            Marshal.FreeCoTaskMem(entry.Name);
                        raw.Add(new OcxVerbRaw(entry.VerbId, name,
                            entry.Flags, entry.Attribs));
                    }
                }
                finally { Marshal.FreeHGlobal(buffer); }
            }
            finally
            {
                Marshal.ReleaseComObject(enumerator);
            }
        }
        catch (Exception ex) when (ex is InvalidOperationException
                                       or COMException)
        {
            return Array.Empty<(int, string, bool, bool)>();
        }
        return OcxVerbMapping.Map(raw, HasOcxPropertyPages)
            .Select(v => (v.VerbId, v.Name, v.Enabled, v.Checked))
            .ToList();
    }

    /// <summary>Execute one verb (IOleObject::DoVerb) — About
    /// boxes, custom designer windows, Properties. Throws
    /// InvalidOperationException naming the HRESULT on failure;
    /// the designer logs it and stays up.</summary>
    public void ExecuteOcxVerb(int verbId, IWin32Window? owner = null)
    {
        // Frozen like property pages: a verb dialog's edits are
        // persisted by the post-dialog snapshot sync.
        using var frozen = FreezeOcxEventScope();
        if (EnsureOcx() is not IOleObject oleObject)
            throw new InvalidOperationException(
                $"{DisplayName()}: control does not implement " +
                "IOleObject verbs.");
        // DoVerb needs the REAL client site: passing a null
        // pActiveSite (the old code) makes many controls
        // silently do nothing — fpSpread's designer/About verbs
        // never opened, only the generic property frame (Font
        // page) worked (2026-12-14). AxHost sited the control,
        // so ask the object for its site and hand it back.
        var site = IntPtr.Zero;
        oleObject.GetClientSite(out site);
        try
        {
            // hwndParent owns any dialog the verb opens;
            // lprcPosRect is in that window's client coords.
            var parent = owner as Control ?? Parent;
            var bounds = Bounds;
            if (parent is not null && Parent is not null &&
                !ReferenceEquals(parent, Parent))
            {
                var screen = Parent.RectangleToScreen(Bounds);
                bounds = parent.RectangleToClient(screen);
            }
            var rect = new OleRect
            {
                Left = bounds.Left, Top = bounds.Top,
                Right = bounds.Right, Bottom = bounds.Bottom,
            };
            var hr = oleObject.DoVerb(verbId, IntPtr.Zero, site,
                0, parent?.Handle ?? Handle, ref rect);
            if (hr < 0)
                throw new InvalidOperationException(
                    $"{DisplayName()}: DoVerb({verbId}) failed " +
                    $"(HRESULT 0x{hr:X8}).");
        }
        finally
        {
            if (site != IntPtr.Zero) Marshal.Release(site);
        }
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct OleVerb
    {
        public int VerbId;
        public IntPtr Name; // LPWSTR, caller frees (CoTaskMem)
        public uint Flags;
        public uint Attribs;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct OleRect
    {
        public int Left, Top, Right, Bottom;
    }

    [ComImport]
    [Guid("00000112-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IOleObject
    {
        // Full vtable order; only DoVerb/EnumVerbs are called, the
        // rest are IntPtr-shaped placeholders. No array parameters
        // anywhere (SAFEARRAY marshaling crash class).
        [PreserveSig] int SetClientSite(IntPtr clientSite);
        [PreserveSig] int GetClientSite(out IntPtr clientSite);
        [PreserveSig] int SetHostNames(
            [MarshalAs(UnmanagedType.LPWStr)] string containerApp,
            [MarshalAs(UnmanagedType.LPWStr)] string containerObj);
        [PreserveSig] int Close(uint saveOption);
        [PreserveSig] int SetMoniker(uint whichMoniker, IntPtr moniker);
        [PreserveSig] int GetMoniker(uint assign, uint whichMoniker,
            out IntPtr moniker);
        [PreserveSig] int InitFromData(IntPtr dataObject, int fCreation,
            uint reserved);
        [PreserveSig] int GetClipboardData(uint reserved,
            out IntPtr dataObject);
        [PreserveSig] int DoVerb(int verbId, IntPtr message,
            IntPtr clientSite, int index, IntPtr hwndParent,
            ref OleRect posRect);
        [PreserveSig] int EnumVerbs(out IEnumOleVerb? enumerator);
        [PreserveSig] int Update();
        [PreserveSig] int IsUpToDate();
        [PreserveSig] int GetUserClassID(out Guid clsid);
        [PreserveSig] int GetUserType(uint formOfType,
            out IntPtr userType);
        [PreserveSig] int SetExtent(uint drawAspect, IntPtr size);
        [PreserveSig] int GetExtent(uint drawAspect, IntPtr size);
        [PreserveSig] int Advise(IntPtr adviseSink, out uint connection);
        [PreserveSig] int Unadvise(uint connection);
        [PreserveSig] int EnumAdvise(out IntPtr enumerator);
        [PreserveSig] int GetMiscStatus(uint aspect, out uint status);
        [PreserveSig] int SetColorScheme(IntPtr logPalette);
    }

    [ComImport]
    [Guid("00000104-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IEnumOleVerb
    {
        [PreserveSig] int Next(uint count, IntPtr verbs,
            out uint fetched);
        [PreserveSig] int Skip(uint count);
        [PreserveSig] int Reset();
        [PreserveSig] int Clone(out IEnumOleVerb? enumerator);
    }

    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode)]
    private static extern int OleCreatePropertyFrame(
        IntPtr hwndOwner, int x, int y, string caption,
        uint objectCount, IntPtr objects, uint pageCount,
        IntPtr pageClsids, int lcid, uint reserved,
        IntPtr reservedPtr);

    [StructLayout(LayoutKind.Sequential)]
    private struct Cauuid
    {
        public uint Count;
        public IntPtr Elements;
    }

    [ComImport]
    [Guid("B196B28B-BAB4-101A-B69C-00AA00341D07")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface ISpecifyPropertyPages
    {
        [PreserveSig] int GetPages(out Cauuid pages);
    }

    // ---- ambient properties ---------------------------------------------
    // AxHost's site answers ambient queries (audit at top of
    // file): UserMode from Site.DesignMode, Back/ForeColor/Font
    // from the immediate parent, LocaleId from the current
    // culture, DisplayName from the container name. The
    // properties below mirror those answers with VB6 defaults,
    // keep them in sync (design site for UserMode, parent sync
    // for colors/font), and notify the control via
    // IOleControl.OnAmbientPropertyChange on every change.
    // Honest limit: the answers themselves belong to AxHost and
    // cannot be overridden from here; SupportsMnemonics is
    // claimed only through QuickActivate flags, not the ambient
    // dispid, so its mirror is container state + notification.

    /// <summary>DISPID_AMBIENT_* constants (olectl.h; aliases of
    /// VbAxSiteContract, which the headless checks drive).</summary>
    public static class AmbientDispId
    {
        public const int BackColor =
            VbAxSiteContract.AmbientBackColor;
        public const int DisplayName =
            VbAxSiteContract.AmbientDisplayName;
        public const int Font = VbAxSiteContract.AmbientFont;
        public const int ForeColor =
            VbAxSiteContract.AmbientForeColor;
        public const int LocaleId =
            VbAxSiteContract.AmbientLocaleId;
        public const int MessageReflect =
            VbAxSiteContract.AmbientMessageReflect;
        public const int ScaleUnits =
            VbAxSiteContract.AmbientScaleUnits;
        public const int TextAlign =
            VbAxSiteContract.AmbientTextAlign;
        public const int UserMode =
            VbAxSiteContract.AmbientUserMode;
        public const int UiDead = VbAxSiteContract.AmbientUiDead;
        public const int ShowGrabHandles =
            VbAxSiteContract.AmbientShowGrabHandles;
        public const int ShowHatching =
            VbAxSiteContract.AmbientShowHatching;
        public const int DisplayAsDefault =
            VbAxSiteContract.AmbientDisplayAsDefault;
        public const int SupportsMnemonics =
            VbAxSiteContract.AmbientSupportsMnemonics;
        public const int AutoClip =
            VbAxSiteContract.AmbientAutoClip;
        public const int Appearance =
            VbAxSiteContract.AmbientAppearance;
        public const int CodePage =
            VbAxSiteContract.AmbientCodePage;
        public const int Palette =
            VbAxSiteContract.AmbientPalette;
        public const int Charset =
            VbAxSiteContract.AmbientCharset;
        public const int RightToLeft =
            VbAxSiteContract.AmbientRightToLeft;
    }

    private bool _ambientUserMode =
        VbAxSiteContract.DefaultUserMode;
    private int _ambientLocaleId; // 0 = current culture
    private string _ambientDisplayName = "";
    private int? _ambientBackColor;
    private int? _ambientForeColor;
    private Font? _ambientFont;
    private bool _ambientSupportsMnemonics =
        VbAxSiteContract.DefaultSupportsMnemonics;
    private bool _ambientMessageReflect =
        VbAxSiteContract.DefaultMessageReflect;

    /// <summary>Ambient UserMode: false in the designer, true at
    /// run time. AxHost's site answers this from
    /// Site.DesignMode, so false also installs our design site
    /// (deferred until parented — setting Site makes AxHost
    /// create the OCX, and unsited creation is what fpSpread
    /// refuses) and true removes it again. Changing it notifies
    /// the control (-709).</summary>
    public bool AmbientUserMode
    {
        get => _ambientUserMode;
        set
        {
            if (_ambientUserMode == value) return;
            _ambientUserMode = value;
            if (value)
            {
                _designSitePending = false;
                if (Site is VbAxDesignSite) Site = null;
            }
            else if (Parent is not null)
                ApplyDesignSite();
            else
                _designSitePending = true;
            NotifyAmbientPropertyChange(AmbientDispId.UserMode);
        }
    }

    /// <summary>Ambient LocaleId (-705): defaults to the current
    /// culture's LCID, exactly what AxHost's site answers;
    /// setting 0 restores that default.</summary>
    public int AmbientLocaleId
    {
        get => VbAxSiteContract.ResolveLocaleId(_ambientLocaleId,
            System.Globalization.CultureInfo.CurrentCulture.LCID);
        set
        {
            if (_ambientLocaleId == value) return;
            _ambientLocaleId = value;
            NotifyAmbientPropertyChange(AmbientDispId.LocaleId);
        }
    }

    /// <summary>Ambient DisplayName (-702): the control's design
    /// name. Also carried by the design site's Name (AxHost
    /// answers DisplayName from the container name, which falls
    /// back to Site.Name / host Name).</summary>
    public string AmbientDisplayName
    {
        get => _ambientDisplayName;
        set
        {
            value ??= "";
            if (_ambientDisplayName == value) return;
            _ambientDisplayName = value;
            if (Site is VbAxDesignSite site) site.Name = value;
            NotifyAmbientPropertyChange(AmbientDispId.DisplayName);
        }
    }

    /// <summary>Ambient SupportsMnemonics (-714): the VB6/VB7
    /// container processes mnemonics, so true. AxHost claims
    /// this only via QuickActivate flags and does not answer
    /// the ambient dispid (audit at top); this mirror + change
    /// notification is the part that is ours.</summary>
    public bool AmbientSupportsMnemonics
    {
        get => _ambientSupportsMnemonics;
        set
        {
            if (_ambientSupportsMnemonics == value) return;
            _ambientSupportsMnemonics = value;
            NotifyAmbientPropertyChange(
                AmbientDispId.SupportsMnemonics);
        }
    }

    /// <summary>Ambient MessageReflect (-706): reflected
    /// WM_CTLCOLOR/WM_DRAWITEM-style messages reach the control,
    /// as in VB6; AxHost's site answers true and its
    /// QuickActivate flags claim it too.</summary>
    public bool AmbientMessageReflect
    {
        get => _ambientMessageReflect;
        set
        {
            if (_ambientMessageReflect == value) return;
            _ambientMessageReflect = value;
            NotifyAmbientPropertyChange(
                AmbientDispId.MessageReflect);
        }
    }

    /// <summary>Ambient BackColor (OLE color, -701): the
    /// container/form background the control should blend with.
    /// AxHost's site answers the immediate parent's BackColor;
    /// this mirror syncs from the parent on siting and on parent
    /// change, and an explicit set also paints the host
    /// background. It never forces the OCX's own BackColor
    /// property (that is the BackColor extender above).</summary>
    public int AmbientBackColor
    {
        get => _ambientBackColor ??
               VbConvert.ToOle(Parent?.BackColor ?? base.BackColor);
        set => SetAmbientColor(ref _ambientBackColor, value,
            AmbientDispId.BackColor, applyToHost: true);
    }

    /// <summary>Ambient ForeColor (OLE color, -704): container
    /// text color; same contract as AmbientBackColor.</summary>
    public int AmbientForeColor
    {
        get => _ambientForeColor ??
               VbConvert.ToOle(Parent?.ForeColor ?? base.ForeColor);
        set => SetAmbientColor(ref _ambientForeColor, value,
            AmbientDispId.ForeColor, applyToHost: true);
    }

    private void SetAmbientColor(ref int? stored, int value,
        int dispid, bool applyToHost)
    {
        if (stored == value) return;
        stored = value;
        if (applyToHost)
        {
            // Host background/foreground: also fires AxHost's own
            // AmbientChanged via OnBack/ForeColorChanged. The
            // explicit notify below covers the same-color case
            // where no Changed event fires; a duplicate ambient
            // notification is harmless (control re-queries).
            if (dispid == AmbientDispId.BackColor)
                base.BackColor = VbConvert.FromOle(value);
            else
                base.ForeColor = VbConvert.FromOle(value);
        }
        NotifyAmbientPropertyChange(dispid);
    }

    /// <summary>Ambient Font (-703): the container/form font.
    /// AxHost's site answers the immediate parent's Font as
    /// IFont; this mirror syncs from the parent on siting and on
    /// parent change, and an explicit set also sets the host
    /// Font (firing AxHost's ambient notify). The OCX's own Font
    /// property is separate (SetOcxFont).</summary>
    public Font AmbientFont
    {
        get => _ambientFont ?? Parent?.Font ?? base.Font;
        set
        {
            if (value is null ||
                Equals(_ambientFont, value)) return;
            _ambientFont = value;
            base.Font = value;
            NotifyAmbientPropertyChange(AmbientDispId.Font);
        }
    }

    /// <summary>Sync the ambient color/font mirrors from the
    /// immediate parent (the designed form's client area or
    /// container visual in the designer; the form/container at
    /// run time) and notify the control for each value that
    /// actually changed. Mirror-only: the host's own
    /// Back/ForeColor/Font (the control's design properties)
    /// are not overwritten.</summary>
    private void SyncAmbientFromParent(bool notify = false,
        bool back = false, bool fore = false, bool font = false)
    {
        if (Parent is not { } parent) return;
        if (notify) back = fore = font = true;
        if (back)
            SetAmbientColor(ref _ambientBackColor,
                VbConvert.ToOle(parent.BackColor),
                AmbientDispId.BackColor, applyToHost: false);
        if (fore)
            SetAmbientColor(ref _ambientForeColor,
                VbConvert.ToOle(parent.ForeColor),
                AmbientDispId.ForeColor, applyToHost: false);
        if (font && !Equals(_ambientFont, parent.Font))
        {
            _ambientFont = parent.Font;
            NotifyAmbientPropertyChange(AmbientDispId.Font);
        }
    }

    /// <summary>Install the design site (DesignMode=true) so
    /// AxHost's site answers UserMode=false and DisplayName
    /// correctly. Isolated: a siting failure is a diagnostic,
    /// never a designer crash — the control then simply keeps
    /// AxHost's runtime-mode answers, as before this fix.</summary>
    private void ApplyDesignSite()
    {
        _designSitePending = false;
        // Never overwrite a foreign site (a real WinForms
        // designer sited us already; its DesignMode answer is
        // authoritative).
        if (Site is not null) return;
        try
        {
            Site = new VbAxDesignSite(this,
                _ambientDisplayName.Length > 0
                    ? _ambientDisplayName : Name);
        }
        catch (Exception ex)
            when (ex is not OutOfMemoryException)
        {
            // Setting Site makes AxHost create the OCX, so this
            // can also be a creation failure; EndInitOcx /
            // EnsureOcx then produce the specific placeholder
            // reason. Either way the designer stays up.
            ReportDiagnostic(
                $"ActiveX: {DisplayName()} design site/creation " +
                $"failed: {ex.Message.Split('\n')[0]} " +
                "(ambient UserMode may answer True)");
        }
    }

    /// <summary>Minimal design-time ISite: DesignMode drives
    /// AxHost's ambient UserMode answer, Name its DisplayName.
    /// GetService returns null for everything — deliberately no
    /// IComponentChangeService/ISelectionService, so AxHost's
    /// own property-notify sink only refreshes descriptors and
    /// never reads values back or drives selection; our sink
    /// and the designer's snapshot sync own those paths.</summary>
    private sealed class VbAxDesignSite : System.ComponentModel.ISite
    {
        public VbAxDesignSite(System.ComponentModel.IComponent component,
            string name)
        {
            Component = component;
            Name = name;
        }

        public System.ComponentModel.IComponent Component { get; }
        public System.ComponentModel.IContainer? Container => null;
        public bool DesignMode => true;
        public string? Name { get; set; }
        public object? GetService(Type serviceType) => null;
    }

    /// <summary>Notify the control that an ambient property
    /// changed (DISPID_UNKNOWN=-1, the default here, = an
    /// unspecified set; the old default 0 was not a valid
    /// ambient dispid). No-op before creation or when the
    /// control does not implement IOleControl. A failing
    /// control is a diagnostic, never an exception into the
    /// designer.</summary>
    public void NotifyAmbientPropertyChange(
        int dispid = VbAxSiteContract.DispIdUnknown)
    {
        if (!_ocxCreated) return;
        try
        {
            if (GetOcx() is IOleControl oleControl)
            {
                var hr = oleControl.OnAmbientPropertyChange(dispid);
                if (hr < 0)
                    ReportDiagnostic(
                        $"ActiveX: {DisplayName()} " +
                        "OnAmbientPropertyChange(" +
                        $"{dispid}) failed " +
                        $"(HRESULT 0x{hr:X8})");
            }
        }
        catch (Exception ex)
            when (ex is COMException or InvalidOperationException)
        {
            ReportDiagnostic(
                $"ActiveX: {DisplayName()} ambient notify " +
                $"failed: {ex.Message.Split('\n')[0]}");
        }
    }

    [ComImport]
    [Guid("B196B288-BAB4-101A-B69C-00AA00341D07")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IOleControl
    {
        [PreserveSig] int GetControlInfo(IntPtr info);
        [PreserveSig] int OnMnemonic(IntPtr message);
        [PreserveSig] int OnAmbientPropertyChange(int dispid);
        [PreserveSig] int FreezeEvents(
            [MarshalAs(UnmanagedType.Bool)] bool freeze);
    }

    /// <summary>Freeze/unfreeze the control's event firing
    /// (IOleControl.FreezeEvents), ref-counted: nested freezes
    /// (canvas dialog scope around host property-page scope)
    /// call COM only on the 0->1 / 1->0 transitions, and our
    /// property-notify dispatch is suppressed while frozen.
    /// Returns false when the control does not implement
    /// IOleControl, the COM call fails (diagnostic logged), or
    /// an unfreeze underflows (diagnostic logged, no COM call).
    /// Before creation the depth is still tracked, so a freeze
    /// taken pre-creation pairs with its unfreeze; the COM call
    /// itself is skipped until the object exists.</summary>
    public bool FreezeOcxEvents(bool freeze)
    {
        if (freeze)
        {
            return !_freeze.Freeze() || CallFreezeEvents(true);
        }
        if (!_freeze.TryUnfreeze(out var callCom))
        {
            ReportDiagnostic(
                $"ActiveX: {DisplayName()} FreezeOcxEvents(false) " +
                "without a matching freeze (ignored)");
            return false;
        }
        return !callCom || CallFreezeEvents(false);
    }

    private bool CallFreezeEvents(bool freeze)
    {
        if (!_ocxCreated) return true; // depth tracked; see above
        try
        {
            if (GetOcx() is not IOleControl oleControl)
                return false;
            var hr = oleControl.FreezeEvents(freeze);
            if (hr >= 0) return true;
            ReportDiagnostic(
                $"ActiveX: {DisplayName()} FreezeEvents({freeze}) " +
                $"failed (HRESULT 0x{hr:X8})");
            return false;
        }
        catch (Exception ex)
            when (ex is COMException or InvalidOperationException)
        {
            ReportDiagnostic(
                $"ActiveX: {DisplayName()} FreezeEvents({freeze}) " +
                $"failed: {ex.Message.Split('\n')[0]}");
            return false;
        }
    }

    /// <summary>Current freeze nesting depth (0 = events live).</summary>
    public int OcxFreezeDepth => _freeze.Depth;

    /// <summary>Freeze scope: freeze on entry, unfreeze on
    /// Dispose, pairing guaranteed even when the dialog throws.
    /// Used around property pages / verbs here and around the
    /// whole snapshot+dialog+sync in the designer.</summary>
    public IDisposable FreezeOcxEventScope()
    {
        FreezeOcxEvents(true);
        return new FreezeScope(this);
    }

    private sealed class FreezeScope(VbAxHost host) : IDisposable
    {
        private VbAxHost? _host = host;
        public void Dispose()
        {
            _host?.FreezeOcxEvents(false);
            _host = null;
        }
    }

    /// <summary>Suppress our property-notify dispatch without
    /// freezing the control's events (design-time state
    /// application in the designer). Ref-counted scope.</summary>
    public IDisposable SuppressOcxPropertyNotify()
    {
        _suppressNotifyDepth++;
        return new SuppressScope(this);
    }

    private sealed class SuppressScope(VbAxHost host) : IDisposable
    {
        private VbAxHost? _host = host;
        public void Dispose()
        {
            if (_host is not null) _host._suppressNotifyDepth--;
            _host = null;
        }
    }

    // ---- property-notify + advise sinks ---------------------------------
    //
    // Our own IPropertyNotifySink advise, in addition to AxHost's
    // (connection points take multiple sinks; AxHost's only
    // refreshes descriptors). OnChanged -> OcxPropertyChanged
    // with freeze/reentrancy suppression; OnRequestEdit -> S_OK
    // (allow: the designer has no read-only lock on bindable
    // properties, and refusing would silently break edits).
    // IAdviseSink via IOleObject.Advise covers controls whose
    // persisted state changes without a bindable-property
    // notification. Every failure here is a diagnostic: a
    // control without these connection points is normal, not a
    // placeholder reason.

    private void AttachPropertyNotify()
    {
        if (_notifySink is not null) return;
        try
        {
            if (GetOcx() is not IConnectionPointContainer container)
                return;
            var iid = typeof(IPropertyNotifySink).GUID;
            if (container.FindConnectionPoint(ref iid,
                    out var point) < 0 || point is null)
                return; // no bindable properties: normal
            _notifySink = new PropertyNotifySink(this);
            var sinkPtr = Marshal.GetComInterfaceForObject(
                _notifySink, typeof(IPropertyNotifySink));
            try
            {
                var hr = point.Advise(sinkPtr, out var cookie);
                if (hr < 0)
                {
                    ReportDiagnostic(
                        $"ActiveX: {DisplayName()} " +
                        "IPropertyNotifySink advise failed " +
                        $"(HRESULT 0x{hr:X8}); property-change " +
                        "notifications unavailable");
                    _notifySink = null;
                    Marshal.ReleaseComObject(point);
                    return;
                }
                _notifyPoint = point;
                _notifyCookie = cookie;
            }
            finally { Marshal.Release(sinkPtr); }
        }
        catch (Exception ex)
            when (ex is COMException or InvalidOperationException)
        {
            _notifySink = null;
            ReportDiagnostic(
                $"ActiveX: {DisplayName()} IPropertyNotifySink " +
                $"advise failed: {ex.Message.Split('\n')[0]}");
        }
    }

    private void DetachPropertyNotify()
    {
        if (_notifyPoint is not null)
        {
            try { _notifyPoint.Unadvise(_notifyCookie); }
            catch (COMException) { /* control already gone */ }
            Marshal.ReleaseComObject(_notifyPoint);
            _notifyPoint = null;
        }
        _notifySink = null;
    }

    private void AttachAdviseSink()
    {
        if (_adviseSink is not null) return;
        try
        {
            if (GetOcx() is not IOleObject oleObject) return;
            _adviseSink = new AdviseSink(this);
            var sinkPtr = Marshal.GetComInterfaceForObject(
                _adviseSink, typeof(IAdviseSink));
            try
            {
                var hr = oleObject.Advise(sinkPtr,
                    out _adviseCookie);
                if (hr < 0)
                {
                    // E_NOTIMPL-class answers are common for
                    // controls with no advise support; only a
                    // diagnostic, hosting continues.
                    ReportDiagnostic(
                        $"ActiveX: {DisplayName()} IAdviseSink " +
                        $"advise failed (HRESULT 0x{hr:X8}); " +
                        "data-change notifications unavailable");
                    _adviseSink = null;
                    _adviseCookie = 0;
                }
            }
            finally { Marshal.Release(sinkPtr); }
        }
        catch (Exception ex)
            when (ex is COMException or InvalidOperationException)
        {
            _adviseSink = null;
            ReportDiagnostic(
                $"ActiveX: {DisplayName()} IAdviseSink advise " +
                $"failed: {ex.Message.Split('\n')[0]}");
        }
    }

    private void DetachAdviseSink()
    {
        if (_adviseSink is not null && _adviseCookie != 0)
        {
            try
            {
                if (GetOcx() is IOleObject oleObject)
                    oleObject.Unadvise(_adviseCookie);
            }
            catch (Exception ex)
                when (ex is COMException
                           or InvalidOperationException)
            { /* control already gone */ }
        }
        _adviseSink = null;
        _adviseCookie = 0;
    }

    /// <summary>Dispatch one property-change notification to
    /// subscribers with freeze/reentrancy suppression and
    /// exception isolation. Returns the HRESULT for the sink:
    /// always S_OK — a container must not fail the control's
    /// property set because its own handler misbehaved.</summary>
    internal int RaiseOcxPropertyChanged(int dispid)
    {
        switch (VbAxSiteContract.DecideNotify(_freeze.Depth,
                    _suppressNotifyDepth, _inNotifyDispatch))
        {
            case VbAxSiteContract.NotifyAction.SuppressFrozen:
            case VbAxSiteContract.NotifyAction.SuppressReentrant:
                return 0;
        }
        _inNotifyDispatch = true;
        try
        {
            OcxPropertyChanged?.Invoke(dispid);
        }
        catch (Exception ex)
            when (ex is not OutOfMemoryException)
        {
            ReportDiagnostic(
                $"ActiveX: {DisplayName()} property-change " +
                $"handler failed (dispid {dispid}): " +
                ex.Message.Split('\n')[0]);
        }
        finally { _inNotifyDispatch = false; }
        return 0;
    }

    internal void RaiseAdvise(
        VbAxSiteContract.AdviseKind kind)
    {
        if (VbAxSiteContract.AdviseMeansPropertyChanged(kind))
            RaiseOcxPropertyChanged(
                VbAxSiteContract.DispIdUnknown);
        // View/rename/close: no document consequence (see
        // VbAxSiteContract.AdviseMeansPropertyChanged).
    }

    [ComImport]
    [Guid("9BFBBC02-EFF1-101A-84ED-00AA00341D07")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPropertyNotifySink
    {
        [PreserveSig] int OnChanged(int dispid);
        [PreserveSig] int OnRequestEdit(int dispid);
    }

    [ComVisible(true)]
    private sealed class PropertyNotifySink(VbAxHost host)
        : IPropertyNotifySink
    {
        public int OnChanged(int dispid) =>
            host.RaiseOcxPropertyChanged(dispid);

        // Allow the edit (S_OK): see section comment.
        public int OnRequestEdit(int dispid) => 0;
    }

    [ComImport]
    [Guid("0000010F-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IAdviseSink
    {
        // FORMATETC*/STGMEDIUM* and IMoniker* are opaque here:
        // bare IntPtr, never marshaled structs/arrays.
        void OnDataChange(IntPtr formatEtc, IntPtr stgMedium);
        void OnViewChange(uint aspect, int index);
        void OnRename(IntPtr moniker);
        void OnSave();
        void OnClose();
    }

    [ComVisible(true)]
    private sealed class AdviseSink(VbAxHost host) : IAdviseSink
    {
        public void OnDataChange(IntPtr formatEtc,
            IntPtr stgMedium) =>
            host.RaiseAdvise(
                VbAxSiteContract.AdviseKind.DataChange);
        public void OnViewChange(uint aspect, int index) =>
            host.RaiseAdvise(
                VbAxSiteContract.AdviseKind.ViewChange);
        public void OnRename(IntPtr moniker) =>
            host.RaiseAdvise(
                VbAxSiteContract.AdviseKind.Rename);
        public void OnSave() =>
            host.RaiseAdvise(VbAxSiteContract.AdviseKind.Save);
        public void OnClose() =>
            host.RaiseAdvise(VbAxSiteContract.AdviseKind.Close);
    }

    // ---- license ---------------------------------------------------------

    /// <summary>Design-time license key for licensed controls
    /// (TYPEFLAG_FLICENSED, e.g. Farpoint Spread). When set — or
    /// when a key is registered under HKCR\Licenses\&lt;CLSID&gt;,
    /// where control installers put the developer license —
    /// AxHost creates the control through
    /// IClassFactory2.CreateInstanceLic instead of plain
    /// CoCreateInstance, which licensed controls refuse with
    /// CLASS_E_NOTLICENSED (0x80040112).</summary>
    public string? OcxLicenseKey { get; set; }

    /// <summary>Hand the license key to AxHost before creation.
    /// AxHost exposes no public license hook (its licenseKey is a
    /// private field normally filled from the serialized OcxState
    /// by AxImp-generated wrappers), so set it by reflection —
    /// the documented KB326652 approach. No-op when no key is
    /// known or the field shape changes.</summary>
    private void ApplyLicenseKey()
    {
        var license = OcxLicenseKey ?? RegisteredLicenseKey(_clsid);
        if (license is null) return;
        try
        {
            for (var type = typeof(AxHost); type is not null;
                 type = type.BaseType)
            {
                var field = type.GetField("licenseKey",
                        System.Reflection.BindingFlags.NonPublic |
                        System.Reflection.BindingFlags.Instance) ??
                    type.GetField("_licenseKey",
                        System.Reflection.BindingFlags.NonPublic |
                        System.Reflection.BindingFlags.Instance);
                if (field is null) continue;
                if (field.GetValue(this) is null)
                    field.SetValue(this, license);
                return;
            }
        }
        catch (Exception ex) when (ex is
            System.Reflection.TargetException or
            FieldAccessException or MemberAccessException)
        {
            // Creation will fail with the licensed-control
            // diagnosis instead of a reflection error.
        }
    }

    /// <summary>Developer license key from HKCR\Licenses\&lt;CLSID&gt;
    /// (process-matching registry view first), or null when the
    /// control installer registered none.</summary>
    internal static string? RegisteredLicenseKey(string clsid)
    {
        foreach (var view in AxActivation.ViewsToProbe(
                     PeBitness.CurrentProcess))
        {
            try
            {
                using var root = RegistryKey.OpenBaseKey(
                    RegistryHive.ClassesRoot,
                    view == AxRegistryView.Registry32
                        ? RegistryView.Registry32
                        : RegistryView.Registry64);
                foreach (var keyName in new[]
                         {
                             $@"Licenses\{clsid}",
                             $@"Licenses\{clsid.Trim('{', '}')}",
                         })
                {
                    using var key = root.OpenSubKey(keyName);
                    if (key?.GetValue(null) is string license &&
                        license.Length > 0)
                        return license;
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException
                                           or UnauthorizedAccessException
                                           or IOException)
            {
                // No readable license in this view.
            }
        }
        return null;
    }

    private object? InvokeDispatch(string name, int dispid,
        DispatchFlags flags, object?[] args, int[]? vtHints) =>
        InvokeDispatchCore(Dispatch, DisplayName(), name,
            ResolveDispId(Dispatch, name, dispid), flags, args,
            vtHints);

    /// <summary>Shared IDispatch invoke (host + VbComObject):
    /// VARIANT marshaling with type-library hints, ByRef write-back
    /// into args, SAFEARRAY/missing/enum handling in Variant.</summary>
    internal static object? InvokeDispatchCore(IDispatch dispatch,
        string displayName, string name, int id,
        DispatchFlags flags, object?[] args, int[]? vtHints)
    {
        var isPut = flags is DispatchFlags.PropertyPut or
                    DispatchFlags.PropertyPutRef;
        // DISPPARAMS.rgvarg is in reverse order.
        var variants = new Variant[args.Length];
        var byRefInners = new IntPtr[args.Length];
        for (var i = 0; i < args.Length; i++)
        {
            var hint = vtHints is not null && i < vtHints.Length
                ? vtHints[i] : 0;
            variants[args.Length - 1 - i] =
                Variant.FromObject(args[i], hint,
                    byRef: (hint & Variant.ByRefFlag) != 0,
                    out byRefInners[i]);
        }
        var argsPtr = Marshal.AllocHGlobal(
            Math.Max(1, variants.Length) * Marshal.SizeOf<Variant>());
        var namedPtr = IntPtr.Zero;
        try
        {
            for (var i = 0; i < variants.Length; i++)
                Marshal.StructureToPtr(variants[i],
                    argsPtr + i * Marshal.SizeOf<Variant>(),
                    fDeleteOld: false);
            if (isPut)
            {
                namedPtr = Marshal.AllocHGlobal(sizeof(int));
                Marshal.WriteInt32(namedPtr, DispIdPropertyPut);
            }
            var parameters = new DispParams
            {
                Args = variants.Length > 0 ? argsPtr : IntPtr.Zero,
                NamedArgs = namedPtr,
                ArgCount = (uint)variants.Length,
                NamedArgCount = isPut ? 1u : 0u,
            };
            var result = new Variant();
            var exception = new ExcepInfo();
            var hr = dispatch.Invoke(id, Guid.Empty, 0,
                (ushort)flags, ref parameters, ref result,
                ref exception, out var argError);
            if (hr < 0)
            {
                var detail = exception.DescriptionPtr != IntPtr.Zero
                    ? Marshal.PtrToStringBSTR(exception.DescriptionPtr)
                    : null;
                FreeExcepInfo(ref exception);
                throw new InvalidOperationException(
                    $"{displayName}.{name} failed " +
                    $"(HRESULT 0x{hr:X8}" +
                    (detail is null ? "" : ": " + detail) +
                    (argError != 0xFFFFFFFF
                        ? $", argument {argError}" : "") +
                    ").");
            }
            // ByRef write-back into the caller's array.
            for (var i = 0; i < args.Length; i++)
            {
                if (byRefInners[i] == IntPtr.Zero) continue;
                var inner = Marshal.PtrToStructure<Variant>(
                    byRefInners[i]);
                args[i] = inner.ToObject();
                Variant.Clear(ref inner);
                Marshal.StructureToPtr(new Variant(),
                    byRefInners[i], fDeleteOld: false);
            }
            var value = result.ToObject();
            Variant.Clear(ref result);
            return value;
        }
        finally
        {
            for (var i = 0; i < variants.Length; i++)
            {
                if (byRefInners[args.Length - 1 - i] != IntPtr.Zero)
                {
                    // Inner payload (BSTR/SAFEARRAY/interface) is
                    // ours unless the write-back loop already
                    // cleared it; VariantClear on a cleared variant
                    // (VT_EMPTY) is a no-op, so always clear.
                    var inner = Marshal.PtrToStructure<Variant>(
                        byRefInners[args.Length - 1 - i]);
                    Variant.Clear(ref inner);
                    Marshal.FreeHGlobal(byRefInners[args.Length - 1 - i]);
                }
                else
                {
                    var variant = Marshal.PtrToStructure<Variant>(
                        argsPtr + i * Marshal.SizeOf<Variant>());
                    Variant.Clear(ref variant);
                }
            }
            Marshal.FreeHGlobal(argsPtr);
            if (namedPtr != IntPtr.Zero) Marshal.FreeHGlobal(namedPtr);
        }
    }

    internal static void FreeExcepInfo(ref ExcepInfo exception)
    {
        if (exception.SourcePtr != IntPtr.Zero)
            Marshal.FreeBSTR(exception.SourcePtr);
        if (exception.DescriptionPtr != IntPtr.Zero)
            Marshal.FreeBSTR(exception.DescriptionPtr);
        if (exception.HelpFilePtr != IntPtr.Zero)
            Marshal.FreeBSTR(exception.HelpFilePtr);
    }

    // ---- design-time state (.frx OleObjectBlob / Font) -------------------

    /// <summary>Load an opaque VB6 OleObjectBlob (.frx) into the
    /// control through IPersistStreamInit/IPersistStream — the
    /// interface the blob was persisted through. Failure is a clear
    /// error naming the control (the blob may belong to another
    /// version), never a silent ignore.</summary>
    public void LoadOcxBlob(byte[] blob)
    {
        if (!_ocxCreated)
        {
            _queue.Add(new QueuedOcxAction("blob", "", 0, null, 0,
                null, Strict: true, Blob: blob));
            return;
        }
        var ocx = EnsureOcx();
        var stream = CreateStreamOnHGlobal(IntPtr.Zero, true,
            out var streamObject);
        if (stream < 0 || streamObject is null)
            throw new InvalidOperationException(
                $"{DisplayName()}: cannot create a stream for the " +
                ".frx OleObjectBlob.");
        try
        {
            var hr = StreamWrite(streamObject, blob, out _);
            if (hr < 0)
                throw new InvalidOperationException(
                    $"{DisplayName()}: writing the .frx OleObjectBlob " +
                    $"to a stream failed (HRESULT 0x{hr:X8}).");
            streamObject.Seek(0, 0, out _);
            if (ocx is IPersistStreamInit persistInit)
                hr = persistInit.Load(streamObject);
            else if (ocx is IPersistStream persist)
                hr = persist.Load(streamObject);
            else
                throw new InvalidOperationException(
                    $"{DisplayName()} does not implement " +
                    "IPersistStreamInit/IPersistStream, so its .frx " +
                    "OleObjectBlob cannot be loaded; the text " +
                    "properties in the .frm still apply.");
            if (hr < 0)
                throw new InvalidOperationException(
                    $"{DisplayName()}: loading the .frx OleObjectBlob " +
                    $"failed (HRESULT 0x{hr:X8}); the blob may be " +
                    "from a different version of the control.");
        }
        finally
        {
            Marshal.ReleaseComObject(streamObject);
        }
    }

    /// <summary>Persist the control's design-time state through
    /// IPersistStreamInit/IPersistStream (the OleObjectBlob the
    /// designer writes into the .frx). Null when the control does
    /// not implement persistence.</summary>
    public byte[]? SaveOcxBlob()
    {
        var ocx = EnsureOcx();
        var hr = CreateStreamOnHGlobal(IntPtr.Zero, true,
            out var streamObject);
        if (hr < 0 || streamObject is null) return null;
        try
        {
            if (ocx is IPersistStreamInit persistInit)
                hr = persistInit.Save(streamObject, false);
            else if (ocx is IPersistStream persist)
                hr = persist.Save(streamObject, false);
            else
                return null;
            if (hr < 0)
                throw new InvalidOperationException(
                    $"{DisplayName()}: saving the OleObjectBlob " +
                    $"failed (HRESULT 0x{hr:X8}).");
            streamObject.Seek(0, 2 /* STREAM_SEEK_END */,
                out var end);
            var length = (int)end;
            streamObject.Seek(0, 0, out _);
            return StreamRead(streamObject, length);
        }
        finally
        {
            Marshal.ReleaseComObject(streamObject);
        }
    }

    /// <summary>Set a Picture/Icon property from image bytes:
    /// OleLoadPicture builds the StdPicture, putref assigns it.
    /// No-op (false) when the control has no such property.</summary>
    public bool SetOcxPicture(string propertyName, byte[] imageBytes)
    {
        if (!_ocxCreated)
        {
            // Designer applies stored properties before siting;
            // queue like every other design-time set instead of
            // forcing unsited activation.
            _queue.Add(new QueuedOcxAction("picture",
                propertyName, 0, null, 0, null, Strict: false,
                Blob: imageBytes));
            return true;
        }
        var dispatch = Dispatch;
        if (TryResolveDispId(dispatch, propertyName, out var id) < 0)
            return false;
        var hr = CreateStreamOnHGlobal(IntPtr.Zero, true,
            out var streamObject);
        if (hr < 0 || streamObject is null)
            throw new InvalidOperationException(
                $"{DisplayName()}: cannot create a stream for " +
                "the picture.");
        try
        {
            StreamWrite(streamObject, imageBytes, out _);
            streamObject.Seek(0, 0, out _);
            var iidPicture = new Guid(
                "7BF80980-BF32-101A-8BBB-00AA00300CAB");
            hr = OleLoadPicture(streamObject, imageBytes.Length,
                false, ref iidPicture, out var picture);
            if (hr < 0 || picture is null)
                throw new InvalidOperationException(
                    $"{DisplayName()}: OleLoadPicture failed " +
                    $"(HRESULT 0x{hr:X8}); the bytes may not be " +
                    "a supported image (bmp/gif/jpg/ico/wmf).");
            try
            {
                SetOcxPropertyRef(propertyName, id, picture, 9);
            }
            finally { Marshal.ReleaseComObject(picture); }
            return true;
        }
        finally
        {
            Marshal.ReleaseComObject(streamObject);
        }
    }

    [DllImport("oleaut32.dll")]
    private static extern int OleLoadPicture(
        [MarshalAs(UnmanagedType.Interface)] IStream stream,
        int size, [MarshalAs(UnmanagedType.Bool)] bool keepOriginal,
        ref Guid iid,
        [MarshalAs(UnmanagedType.Interface)] out object? picture);

    /// <summary>Read back a Picture property as image bytes
    /// (IPicture::SaveAsFile into a stream — the bytes the
    /// designer stores in the .frx). Null when the control has
    /// no such property or no picture set.</summary>
    public byte[]? GetOcxPictureBytes(string name, int dispid = 0)
    {
        object? value;
        try
        {
            value = GetOcxProperty(name, dispid);
        }
        catch (Exception ex) when (ex is InvalidOperationException
                                       or COMException)
        {
            return null;
        }
        if (value is not IPicture picture) return null;
        var hr = CreateStreamOnHGlobal(IntPtr.Zero, true,
            out var streamObject);
        if (hr < 0 || streamObject is null) return null;
        try
        {
            hr = picture.SaveAsFile(streamObject, true, out var size);
            if (hr < 0 || size <= 0) return null;
            streamObject.Seek(0, 0, out _);
            return StreamRead(streamObject, size);
        }
        finally
        {
            Marshal.ReleaseComObject(streamObject);
            if (Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }
    }

    /// <summary>Capture design-time state through
    /// IPersistPropertyBag when the control has no stream
    /// persistence: the (name, value) pairs it writes. The
    /// designer stores them as a VB7 property-bag .frx blob
    /// (codegen applies bag entries as typed assignments, so
    /// the state round-trips). Null when unsupported.</summary>
    public IReadOnlyList<(string Name, object? Value)>?
        TrySaveOcxPropertyBag()
    {
        var ocx = EnsureOcx();
        if (ocx is not IPersistPropertyBag persist) return null;
        var bag = new CollectingPropertyBag();
        var hr = persist.Save(bag, false, true);
        if (hr < 0)
            throw new InvalidOperationException(
                $"{DisplayName()}: IPersistPropertyBag.Save " +
                $"failed (HRESULT 0x{hr:X8}).");
        return bag.Entries;
    }

    [ComImport]
    [Guid("7BF80980-BF32-101A-8BBB-00AA00300CAB")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPicture
    {
        // Full vtable order; only SaveAsFile is called.
        [PreserveSig] int GetHandle(out IntPtr handle);
        [PreserveSig] int GetHPal(out IntPtr palette);
        [PreserveSig] int GetType(out short type);
        [PreserveSig] int GetWidth(out int width);
        [PreserveSig] int GetHeight(out int height);
        [PreserveSig] int Render(IntPtr dc, int x, int y,
            int cx, int cy, int xSrc, int ySrc, int cxSrc,
            int cySrc, IntPtr rect);
        [PreserveSig] int SetHPal(IntPtr palette);
        [PreserveSig] int GetCurDC(out IntPtr dc);
        [PreserveSig] int SelectPicture(IntPtr dcIn,
            out IntPtr dcOut, out IntPtr bitmap);
        [PreserveSig] int GetKeepOriginalFormat(
            [MarshalAs(UnmanagedType.Bool)] out bool keep);
        [PreserveSig] int SetKeepOriginalFormat(
            [MarshalAs(UnmanagedType.Bool)] bool keep);
        [PreserveSig] int PictureChanged();
        [PreserveSig] int SaveAsFile(
            [MarshalAs(UnmanagedType.Interface)] IStream stream,
            [MarshalAs(UnmanagedType.Bool)] bool saveMemCopy,
            out int size);
        [PreserveSig] int GetAttributes(out int attributes);
    }

    [ComImport]
    [Guid("2240B3B0-91F9-11CE-9E35-00AA004BB851")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPersistPropertyBag
    {
        [PreserveSig] int InitNew();
        [PreserveSig] int Load(
            [MarshalAs(UnmanagedType.Interface)]
            IPropertyBag propertyBag,
            [MarshalAs(UnmanagedType.Interface)]
            object? errorLog);
        [PreserveSig] int Save(
            [MarshalAs(UnmanagedType.Interface)]
            IPropertyBag propertyBag,
            [MarshalAs(UnmanagedType.Bool)] bool clearDirty,
            [MarshalAs(UnmanagedType.Bool)] bool saveAllProperties);
    }

    [ComImport]
    [Guid("55272A00-42CB-11CE-8135-00AA004BB851")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPropertyBag
    {
        [PreserveSig] int Read(
            [MarshalAs(UnmanagedType.LPWStr)] string propertyName,
            [MarshalAs(UnmanagedType.Struct)] ref object? value,
            [MarshalAs(UnmanagedType.Interface)]
            object? errorLog);
        [PreserveSig] int Write(
            [MarshalAs(UnmanagedType.LPWStr)] string propertyName,
            [MarshalAs(UnmanagedType.Struct)] ref object? value);
    }

    /// <summary>IPropertyBag sink for IPersistPropertyBag.Save:
    /// collects every (name, VARIANT) the control writes. Read
    /// answers from the same store (controls probe defaults).</summary>
    [ComVisible(true)]
    private sealed class CollectingPropertyBag : IPropertyBag
    {
        public List<(string Name, object? Value)> Entries { get; } =
            new();

        public int Read(string propertyName, ref object? value,
            object? errorLog)
        {
            foreach (var (name, stored) in Entries)
                if (name.Equals(propertyName,
                        StringComparison.OrdinalIgnoreCase))
                {
                    value = stored;
                    return 0;
                }
            return unchecked((int)0x80070057); // E_INVALIDARG
        }

        public int Write(string propertyName, ref object? value)
        {
            Entries.RemoveAll(e => e.Name.Equals(propertyName,
                StringComparison.OrdinalIgnoreCase));
            Entries.Add((propertyName, value));
            return 0;
        }
    }

    /// <summary>Read back the OCX Font property as StdFont values;
    /// null when the control has no Font property.</summary>
    public VbAxFontInfo? GetOcxFont() => GetOcxFont("Font", 0);

    /// <summary>Read back any Font-typed property (HeaderFont,
    /// TitleFont, ...) as StdFont values by name/dispid.</summary>
    public VbAxFontInfo? GetOcxFont(string name, int dispid)
    {
        object? font;
        try
        {
            font = GetOcxProperty(name, dispid);
        }
        catch (Exception ex) when (ex is InvalidOperationException
                                       or COMException)
        {
            return null;
        }
        if (font is not IDispatch dispatch) return null;
        object? Get(string name)
        {
            if (TryResolveDispId(dispatch, name, out var id) < 0)
                return null;
            return InvokeDispatchCore(dispatch, "StdFont", name,
                id, DispatchFlags.PropertyGet,
                Array.Empty<object?>(), null);
        }
        return new VbAxFontInfo(
            VbAxConvert.ToStringValue(Get("Name")),
            VbAxConvert.ToDouble(Get("Size")),
            VbAxConvert.ToBoolean(Get("Bold")),
            VbAxConvert.ToBoolean(Get("Italic")),
            VbAxConvert.ToBoolean(Get("Underline")),
            VbAxConvert.ToBoolean(Get("Strikethrough")),
            VbAxConvert.ToInt32(Get("Weight")),
            VbAxConvert.ToInt32(Get("Charset")));
    }

    /// <summary>Apply a VB6 BeginProperty Font block: create a
    /// StdFont, set its properties late-bound, and put it into the
    /// control's Font property. No-op when the control has no Font
    /// property.</summary>
    public void SetOcxFont(string name, double size, bool bold,
        bool italic, bool underline, bool strikethrough) =>
        SetOcxFontProperty("Font", name, size, bold, italic,
            underline, strikethrough);

    /// <summary>Apply a BeginProperty Font block to any
    /// Font-typed property (HeaderFont, TitleFont, ...).</summary>
    public void SetOcxFontProperty(string propertyName, string name,
        double size, bool bold, bool italic, bool underline,
        bool strikethrough)
    {
        if (!_ocxCreated)
        {
            _queue.Add(new QueuedOcxAction("font", propertyName,
                0, null, 0, null, Strict: false,
                Font: (name, size, bold, italic, underline,
                       strikethrough)));
            return;
        }
        var dispatch = Dispatch;
        if (TryResolveDispId(dispatch, propertyName, out var id) < 0)
            return;
        var stdFontType = Type.GetTypeFromCLSID(
            new Guid("0BE35203-8F91-11CE-9DE3-00AA004BB851"));
        if (stdFontType is null ||
            Activator.CreateInstance(stdFontType) is not { } font)
            throw new InvalidOperationException(
                $"{DisplayName()}: cannot create StdFont for the " +
                "design-time Font property.");
        try
        {
            var fontDispatch = (IDispatch)font;
            SetDispatchProperty(fontDispatch, "Name", name, VtBstr);
            SetDispatchProperty(fontDispatch, "Size", size, 5);
            SetDispatchProperty(fontDispatch, "Bold", bold, 11);
            SetDispatchProperty(fontDispatch, "Italic", italic, 11);
            SetDispatchProperty(fontDispatch, "Underline", underline, 11);
            SetDispatchProperty(fontDispatch, "Strikethrough",
                strikethrough, 11);
            SetOcxPropertyRef(propertyName, id, font, 9);
        }
        finally
        {
            Marshal.ReleaseComObject(font);
        }
    }

    private void SetDispatchProperty(IDispatch dispatch, string name,
        object value, int vtHint)
    {
        if (TryResolveDispId(dispatch, name, out var id) < 0)
            return;
        var variant = Variant.FromObject(value, vtHint, false, out _);
        var argsPtr = Marshal.AllocHGlobal(Marshal.SizeOf<Variant>());
        var namedPtr = Marshal.AllocHGlobal(sizeof(int));
        try
        {
            Marshal.StructureToPtr(variant, argsPtr, fDeleteOld: false);
            Marshal.WriteInt32(namedPtr, DispIdPropertyPut);
            var parameters = new DispParams
            {
                Args = argsPtr,
                NamedArgs = namedPtr,
                ArgCount = 1,
                NamedArgCount = 1,
            };
            var result = new Variant();
            var exception = new ExcepInfo();
            dispatch.Invoke(id, Guid.Empty, 0,
                (ushort)DispatchFlags.PropertyPut, ref parameters,
                ref result, ref exception, out _);
            Variant.Clear(ref result);
            FreeExcepInfo(ref exception);
        }
        finally
        {
            var stored = Marshal.PtrToStructure<Variant>(argsPtr);
            Variant.Clear(ref stored);
            Marshal.FreeHGlobal(argsPtr);
            Marshal.FreeHGlobal(namedPtr);
        }
    }

    // ---- event sink --------------------------------------------------------

    /// <summary>Typed-event dispatch point for generated wrappers.
    /// Return the (possibly ByRef-modified) argument array, or null
    /// when the dispid was not handled.</summary>
    protected virtual object?[]? OnOcxEvent(int dispid, object?[] args) =>
        null;

    internal object?[]? RaiseOcxEvent(int dispid, object?[] args)
    {
        var handled = OnOcxEvent(dispid, args);
        OcxEventReceived?.Invoke(dispid, args);
        return handled;
    }

    protected override void CreateSink()
    {
        base.CreateSink();
        AttachSink();
    }

    protected override void DetachSink()
    {
        DetachPropertyNotify();
        DetachAdviseSink();
        DetachEventSink();
        base.DetachSink();
    }

    private void AttachSink()
    {
        if (_sinkAttached) return;
        object? ocx;
        try { ocx = GetOcx(); }
        catch { return; } // creation failure surfaces via EnsureOcx
        if (ocx is not IConnectionPointContainer container) return;
        // Advise EVERY event connection point, not just the
        // default source interface: controls with secondary
        // source interfaces fire those events too, and VB6 sinks
        // the default one — advising all exposes strictly more,
        // dispatched by dispid. EXCEPT IPropertyNotifySink: it
        // is not a dispinterface, and AxEventSink answers every
        // IID with IDispatch, so advising it here would hand the
        // control an IDispatch vtable to call OnChanged(dispid)
        // through (slot 3 = GetTypeInfoCount writing through a
        // dispid-as-pointer). That point gets our real
        // PropertyNotifySink in AttachPropertyNotify instead.
        var points = EnumConnectionPoints(container)
            .Where(point =>
            {
                var isNotify = point.GetConnectionInterface(
                        out var iid) >= 0 &&
                    iid == typeof(IPropertyNotifySink).GUID;
                if (isNotify) Marshal.ReleaseComObject(point);
                return !isNotify;
            })
            .ToList();
        if (points.Count == 0 && _eventInterfaceId is not null &&
            Guid.TryParse(_eventInterfaceId, out var eventIid) &&
            container.FindConnectionPoint(ref eventIid,
                out var found) >= 0 && found is not null)
            points.Add(found);
        if (points.Count == 0) return;
        _sink = new AxEventSink(RaiseOcxEvent, DisplayName);
        var sinkPtr = Marshal.GetComInterfaceForObject(_sink,
            typeof(IDispatch));
        try
        {
            foreach (var point in points)
            {
                if (point.Advise(sinkPtr, out var cookie) >= 0)
                    _connections.Add((point, cookie));
                else
                    Marshal.ReleaseComObject(point);
            }
        }
        finally
        {
            Marshal.Release(sinkPtr);
        }
        _sinkAttached = _connections.Count > 0;
        if (!_sinkAttached) _sink = null;
    }

    private void DetachEventSink()
    {
        if (!_sinkAttached) return;
        _sinkAttached = false;
        foreach (var (point, cookie) in _connections)
        {
            try { point.Unadvise(cookie); }
            catch (COMException) { /* control already gone */ }
            Marshal.ReleaseComObject(point);
        }
        _connections.Clear();
        _sink = null;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            DetachPropertyNotify();
            DetachAdviseSink();
            DetachEventSink();
            if (_ambientParent is not null)
                SubscribeAmbientParent(_ambientParent,
                    subscribe: false);
            _ambientParent = null;
        }
        base.Dispose(disposing);
    }

    // ---- COM interop ---------------------------------------------------------

    [Flags]
    internal enum DispatchFlags : ushort
    {
        Method = 1,
        PropertyGet = 2,
        PropertyPut = 4,
        PropertyPutRef = 8,
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct DispParams
    {
        public IntPtr Args;
        public IntPtr NamedArgs;
        public uint ArgCount;
        public uint NamedArgCount;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct ExcepInfo
    {
        public ushort Code;
        public ushort Reserved;
        public IntPtr SourcePtr;
        public IntPtr DescriptionPtr;
        public IntPtr HelpFilePtr;
        public uint HelpContext;
        public IntPtr ReservedPtr;
        public IntPtr DeferredFillIn;
        public int SCode;
    }

    /// <summary>VARIANT (16 bytes): vt + reserved + 8-byte union.</summary>
    [StructLayout(LayoutKind.Explicit, Size = 16)]
    internal struct Variant
    {
        public const int ByRefFlag = 0x4000;
        public const int ArrayFlag = 0x2000;

        /// <summary>A generated non-control wrapper (VbComObject)
        /// or host passed where the OCX expects the object itself:
        /// hand over the underlying COM object.</summary>
        internal static object UnwrapDispatch(object value) =>
            value is VbComObject com ? com.DispatchObject : value;

        private static Variant DecimalVariant(decimal number) =>
            NativeVariant(number);

        /// <summary>CLR object -> native VARIANT via the runtime
        /// marshaler (SAFEARRAYs, VT_DECIMAL). Payload ownership
        /// moves to the returned variant (VariantClear frees).</summary>
        internal static Variant NativeVariant(object value)
        {
            var ptr = Marshal.AllocHGlobal(Marshal.SizeOf<Variant>());
            try
            {
                Marshal.StructureToPtr(new Variant(), ptr,
                    fDeleteOld: false);
                Marshal.GetNativeVariantForObject(value, ptr);
                return Marshal.PtrToStructure<Variant>(ptr);
            }
            finally { Marshal.FreeHGlobal(ptr); }
        }

        [FieldOffset(0)] public ushort VarType;
        [FieldOffset(8)] public short ShortValue;
        [FieldOffset(8)] public int LongValue;
        [FieldOffset(8)] public long Int64Value;
        [FieldOffset(8)] public float SingleValue;
        [FieldOffset(8)] public double DoubleValue;
        [FieldOffset(8)] public byte ByteValue;
        [FieldOffset(8)] public IntPtr Pointer;

        public static Variant FromObject(object? value, int vtHint,
            bool byRef, out IntPtr byRefInner)
        {
            byRefInner = IntPtr.Zero;
            var variant = FromObjectCore(value, vtHint & ~ByRefFlag);
            if (!byRef) return variant;
            byRefInner = Marshal.AllocHGlobal(Marshal.SizeOf<Variant>());
            Marshal.StructureToPtr(variant, byRefInner, fDeleteOld: false);
            return new Variant
            {
                VarType = (ushort)(variant.VarType | ByRefFlag),
                Pointer = byRefInner,
            };
        }

        private static Variant FromObjectCore(object? value, int vtHint)
        {
            // Omitted optional argument: VT_ERROR with
            // DISP_E_PARAMNOTFOUND, exactly Type.Missing.
            if (VbAxMissing.IsMissing(value))
                return new Variant
                {
                    VarType = 10, // VT_ERROR
                    LongValue = unchecked((int)0x80020004),
                };
            // SAFEARRAY slot (hint carries VT_ARRAY) or any CLR
            // array value: Marshal builds the SAFEARRAY with the
            // element VARTYPE from the array type; VariantClear
            // frees it. A null array is an empty SAFEARRAY, not
            // VT_NULL (controls index it).
            if ((vtHint & ArrayFlag) != 0 || value is Array)
            {
                var array = value as Array ??
                    Array.Empty<object>();
                return NativeVariant(array);
            }
            if (value is Enum enumValue)
                value = Convert.ToInt32(enumValue,
                    System.Globalization.CultureInfo.InvariantCulture);
            // Coerce to the type-library VARTYPE when known: many
            // controls check the VARIANT type strictly.
            switch (vtHint)
            {
                case 2: return new Variant { VarType = 2,
                    ShortValue = (short)VbAxConvert.ToInt32(value) };
                case 3 or 22: return new Variant { VarType = 3,
                    LongValue = VbAxConvert.ToInt32(value) };
                case 4: return new Variant { VarType = 4,
                    SingleValue = (float)VbAxConvert.ToDouble(value) };
                case 5: return new Variant { VarType = 5,
                    DoubleValue = VbAxConvert.ToDouble(value) };
                case 6: return new Variant { VarType = 6,
                    Int64Value = (long)Math.Round(
                        VbAxConvert.ToDecimal(value) * 10000m) };
                case 7: return new Variant { VarType = 7,
                    DoubleValue = VbAxConvert.ToDateTime(value)
                        .ToOADate() };
                case 8: return new Variant { VarType = 8,
                    Pointer = Marshal.StringToBSTR(
                        VbAxConvert.ToStringValue(value)) };
                case 11: return new Variant { VarType = 11,
                    ShortValue = VbAxConvert.ToBoolean(value)
                        ? (short)-1 : (short)0 };
                case 17: return new Variant { VarType = 17,
                    ByteValue = (byte)VbAxConvert.ToInt32(value) };
                case 18: return new Variant { VarType = 18,
                    ShortValue = (short)VbAxConvert.ToInt32(value) };
                case 19 or 23: return new Variant { VarType = 19,
                    LongValue = VbAxConvert.ToInt32(value) };
                case 20: return new Variant { VarType = 20,
                    Int64Value = VbAxConvert.ToInt64(value) };
                case 21: return new Variant { VarType = 21,
                    Int64Value = VbAxConvert.ToInt64(value) };
                case 9 or 13:
                    return value is null
                        ? new Variant { VarType = (ushort)vtHint }
                        : new Variant { VarType = (ushort)vtHint,
                            Pointer = vtHint == 9
                                ? Marshal.GetIDispatchForObject(
                                    UnwrapDispatch(value))
                                : Marshal.GetIUnknownForObject(
                                    UnwrapDispatch(value)) };
                case 10: // VT_ERROR
                    return new Variant { VarType = 10,
                        LongValue = VbAxConvert.ToInt32(value) };
                case 12: // VT_VARIANT: keep the value's own type
                    break;
                case 14: // VT_DECIMAL (16-byte inline layout)
                    return NativeVariant(
                        VbAxConvert.ToDecimal(value));
            }
            return value switch
            {
                null => new Variant { VarType = 1 }, // VT_NULL
                DBNull => new Variant { VarType = 1 },
                VB7.VB.VBEmpty => new Variant { VarType = 0 },
                bool flag => new Variant { VarType = 11,
                    ShortValue = flag ? (short)-1 : (short)0 },
                short number => new Variant { VarType = 2,
                    ShortValue = number },
                int number => new Variant { VarType = 3,
                    LongValue = number },
                long number => new Variant { VarType = 20,
                    Int64Value = number },
                float number => new Variant { VarType = 4,
                    SingleValue = number },
                double number => new Variant { VarType = 5,
                    DoubleValue = number },
                decimal number => new Variant { VarType = 6,
                    Int64Value = (long)Math.Round(number * 10000m) },
                DateTime date => new Variant { VarType = 7,
                    DoubleValue = date.ToOADate() },
                string text => new Variant { VarType = 8,
                    Pointer = Marshal.StringToBSTR(text) },
                byte number => new Variant { VarType = 17,
                    ByteValue = number },
                ushort number => new Variant { VarType = 18,
                    ShortValue = unchecked((short)number) },
                uint number => new Variant { VarType = 19,
                    LongValue = unchecked((int)number) },
                ulong number => new Variant { VarType = 21,
                    Int64Value = unchecked((long)number) },
                char ch => new Variant { VarType = 8,
                    Pointer = Marshal.StringToBSTR(ch.ToString()) },
                _ => new Variant { VarType = 9,
                    Pointer = Marshal.GetIDispatchForObject(
                        UnwrapDispatch(value)) },
            };
        }

        public object? ToObject()
        {
            if ((VarType & ByRefFlag) != 0 && Pointer != IntPtr.Zero)
                return Marshal.PtrToStructure<Variant>(Pointer)
                    .ToObject();
            if ((VarType & ArrayFlag) != 0)
            {
                // SAFEARRAY -> CLR array (typed by element VARTYPE,
                // object[] for VT_VARIANT). Copy through unmanaged
                // memory; ownership stays with this variant
                // (VariantClear frees the SAFEARRAY).
                if (Pointer == IntPtr.Zero) return Array.Empty<object>();
                var copy = this;
                var ptr = Marshal.AllocHGlobal(
                    Marshal.SizeOf<Variant>());
                try
                {
                    Marshal.StructureToPtr(copy, ptr,
                        fDeleteOld: false);
                    return Marshal.GetObjectForNativeVariant(ptr);
                }
                finally { Marshal.FreeHGlobal(ptr); }
            }
            return VarType switch
            {
                0 => VB7.VB.Empty,
                1 => null,
                2 => (int)ShortValue,
                3 or 22 => LongValue,
                4 => (double)SingleValue,
                5 => DoubleValue,
                6 => Int64Value / 10000m,
                7 => VbAxConvert.ToDateTime(DoubleValue),
                8 => Pointer == IntPtr.Zero
                    ? "" : Marshal.PtrToStringBSTR(Pointer) ?? "",
                9 or 13 => Pointer == IntPtr.Zero
                    ? null
                    : Marshal.GetObjectForIUnknown(Pointer),
                11 => ShortValue != 0,
                17 => (int)ByteValue,
                18 => (int)(ushort)ShortValue,
                19 or 23 => LongValue,
                20 or 21 => Int64Value,
                12 => Pointer == IntPtr.Zero
                    ? null
                    : Marshal.PtrToStructure<Variant>(Pointer)
                        .ToObject(),
                10 => LongValue, // VT_ERROR code
                14 => DecimalFromVariant(),
                _ => null,
            };
        }

        private object DecimalFromVariant()
        {
            var copy = this;
            var ptr = Marshal.AllocHGlobal(Marshal.SizeOf<Variant>());
            try
            {
                Marshal.StructureToPtr(copy, ptr, fDeleteOld: false);
                return Marshal.GetObjectForNativeVariant(ptr) ?? 0m;
            }
            finally { Marshal.FreeHGlobal(ptr); }
        }

        public static void Clear(ref Variant variant)
        {
            // VariantClear frees BSTR/interface/array payloads; the
            // ByRef outer variant owns nothing (caller frees inner).
            if ((variant.VarType & ByRefFlag) == 0)
                VariantClear(ref variant);
            variant = new Variant();
        }

        [DllImport("oleaut32.dll")]
        private static extern int VariantClear(ref Variant variant);
    }

    [ComImport]
    [Guid("00020400-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IDispatch
    {
        [PreserveSig] int GetTypeInfoCount(out int count);
        [PreserveSig] int GetTypeInfo(int index, int lcid,
            out IntPtr typeInfo);
        // rgNames is LPOLESTR* and rgDispId is DISPID*: caller-
        // allocated C arrays, NOT SAFEARRAYs. Array parameters
        // here ([Out] int[] especially) route through
        // MngdSafeArrayMarshaler and crash the process with
        // Internal CLR error 0x80131506 (Farpoint fpSpread in the
        // x86 IDE designer, 2026-12-13). Bare IntPtr buffers via
        // ComBuffers only; see TryResolveDispId.
        [PreserveSig] int GetIDsOfNames(
            [MarshalAs(UnmanagedType.LPStruct)] Guid iid,
            IntPtr names, int count, int lcid, IntPtr dispIds);
        [PreserveSig] int Invoke(int dispId,
            [MarshalAs(UnmanagedType.LPStruct)] Guid iid, int lcid,
            ushort flags, ref DispParams parameters,
            ref Variant result, ref ExcepInfo exception,
            out uint argError);
    }

    [ComImport]
    [Guid("B196B284-BAB4-101A-B69C-00AA00341D07")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IConnectionPointContainer
    {
        [PreserveSig] int EnumConnectionPoints(
            [MarshalAs(UnmanagedType.Interface)]
            out IEnumConnectionPoints? enumerator);
        [PreserveSig] int FindConnectionPoint(ref Guid iid,
            [MarshalAs(UnmanagedType.Interface)]
            out IConnectionPoint? point);
    }

    [ComImport]
    [Guid("B196B286-BAB4-101A-B69C-00AA00341D07")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IConnectionPoint
    {
        [PreserveSig] int GetConnectionInterface(out Guid iid);
        [PreserveSig] int GetConnectionPointContainer(
            [MarshalAs(UnmanagedType.Interface)]
            out IConnectionPointContainer? container);
        [PreserveSig] int Advise(IntPtr sink, out int cookie);
        [PreserveSig] int Unadvise(int cookie);
        [PreserveSig] int EnumConnections(out IntPtr enumerator);
    }

    [ComImport]
    [Guid("B196B285-BAB4-101A-B69C-00AA00341D07")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IEnumConnectionPoints
    {
        // rgp is IConnectionPoint**: caller-allocated C array of
        // interface pointers, not a SAFEARRAY (see GetIDsOfNames).
        [PreserveSig] int Next(int count, IntPtr points,
            out int fetched);
        [PreserveSig] int Skip(int count);
        [PreserveSig] int Reset();
        [PreserveSig] int Clone(
            [MarshalAs(UnmanagedType.Interface)]
            out IEnumConnectionPoints? clone);
    }

    [ComImport]
    [Guid("0000010A-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IPersist
    {
        [PreserveSig] int GetClassID(out Guid clsid);
    }

    [ComImport]
    [Guid("00000109-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IPersistStream : IPersist
    {
        // GetClassID inherited (vtable order matters).
        [PreserveSig] int IsDirty();
        [PreserveSig] int Load(
            [MarshalAs(UnmanagedType.Interface)] IStream stream);
        [PreserveSig] int Save(
            [MarshalAs(UnmanagedType.Interface)] IStream stream,
            [MarshalAs(UnmanagedType.Bool)] bool clearDirty);
        [PreserveSig] int GetSizeMax(out long size);
    }

    [ComImport]
    [Guid("7FD52380-4E07-101B-AE2D-08002B2EC713")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IPersistStreamInit : IPersist
    {
        [PreserveSig] int IsDirty();
        [PreserveSig] int Load(
            [MarshalAs(UnmanagedType.Interface)] IStream stream);
        [PreserveSig] int Save(
            [MarshalAs(UnmanagedType.Interface)] IStream stream,
            [MarshalAs(UnmanagedType.Bool)] bool clearDirty);
        [PreserveSig] int GetSizeMax(out long size);
        [PreserveSig] int InitNew();
    }

    [ComImport]
    [Guid("0000000C-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IStream
    {
        // pv is void*: caller-allocated byte buffer, not a
        // SAFEARRAY (see GetIDsOfNames).
        [PreserveSig] int Read(IntPtr buffer, int count,
            ref int read);
        [PreserveSig] int Write(IntPtr buffer, int count,
            ref int written);
        [PreserveSig] int Seek(long offset, int origin,
            out long newPosition);
        [PreserveSig] int SetSize(long size);
        [PreserveSig] int CopyTo(
            [MarshalAs(UnmanagedType.Interface)] IStream destination,
            long count, IntPtr read, IntPtr written);
        [PreserveSig] int Commit(int flags);
        [PreserveSig] int Revert();
        [PreserveSig] int LockRegion(long offset, long count, int type);
        [PreserveSig] int UnlockRegion(long offset, long count,
            int type);
        [PreserveSig] int Stat(IntPtr stat, int flags);
        [PreserveSig] int Clone(
            [MarshalAs(UnmanagedType.Interface)] out IStream? clone);
    }

    [DllImport("ole32.dll")]
    private static extern int CreateStreamOnHGlobal(IntPtr global,
        [MarshalAs(UnmanagedType.Bool)] bool deleteOnRelease,
        [MarshalAs(UnmanagedType.Interface)] out IStream? stream);

    /// <summary>Generic dispinterface event sink. The control asks
    /// for its event interface IID; ICustomQueryInterface answers
    /// with IDispatch, so events arrive as IDispatch::Invoke(dispid)
    /// — the same shape VB6's sink has, without a generated sink
    /// class per control.</summary>
    [ComVisible(true)]
    internal sealed class AxEventSink : IDispatch, ICustomQueryInterface
    {
        private readonly Func<int, object?[], object?[]?> _raise;
        private readonly Func<string> _displayName;

        public AxEventSink(Func<int, object?[], object?[]?> raise,
            Func<string> displayName)
        {
            _raise = raise;
            _displayName = displayName;
        }

        public CustomQueryInterfaceResult GetInterface(
            ref Guid iid, out IntPtr ppv)
        {
            // Answer every IID (the event interface included) with
            // IDispatch; IUnknown/IDispatch themselves go through
            // the normal CCW path.
            if (iid == typeof(IDispatch).GUID ||
                iid == Guid.Empty)
            {
                ppv = IntPtr.Zero;
                return CustomQueryInterfaceResult.NotHandled;
            }
            ppv = Marshal.GetComInterfaceForObject(this,
                typeof(IDispatch));
            return CustomQueryInterfaceResult.Handled;
        }

        int IDispatch.GetTypeInfoCount(out int count)
        {
            count = 0;
            return 0;
        }

        int IDispatch.GetTypeInfo(int index, int lcid,
            out IntPtr typeInfo)
        {
            typeInfo = IntPtr.Zero;
            return unchecked((int)0x80004001); // E_NOTIMPL
        }

        int IDispatch.GetIDsOfNames(Guid iid, IntPtr names,
            int count, int lcid, IntPtr dispIds) =>
            unchecked((int)0x80020006); // DISP_E_UNKNOWNNAME

        int IDispatch.Invoke(int dispId, Guid iid, int lcid,
            ushort flags, ref DispParams parameters,
            ref Variant result, ref ExcepInfo exception,
            out uint argError)
        {
            argError = 0xFFFFFFFF;
            var count = (int)parameters.ArgCount;
            var args = new object?[count];
            var variants = new Variant[count];
            for (var i = 0; i < count; i++)
            {
                // rgvarg is reverse order; present in VB6 order.
                variants[i] = Marshal.PtrToStructure<Variant>(
                    parameters.Args +
                    (count - 1 - i) * Marshal.SizeOf<Variant>());
                args[i] = variants[i].ToObject();
            }
            object?[]? modified;
            try
            {
                modified = _raise(dispId, args);
            }
            catch (Exception ex)
            {
                // An exception in a VB6 event handler must not unwind
                // into the OCX; report it as a dispatch exception.
                exception.Code = 1001;
                exception.SourcePtr = Marshal.StringToBSTR(
                    _displayName());
                exception.DescriptionPtr = Marshal.StringToBSTR(
                    ex.Message);
                return unchecked((int)0x80020009); // DISP_E_EXCEPTION
            }
            if (modified is not null)
            {
                for (var i = 0; i < count && i < modified.Length; i++)
                {
                    var variant = variants[i];
                    if ((variant.VarType & Variant.ByRefFlag) == 0 ||
                        variant.Pointer == IntPtr.Zero)
                        continue;
                    var inner = Marshal.PtrToStructure<Variant>(
                        variant.Pointer);
                    var updated = Variant.FromObject(modified[i],
                        inner.VarType, false, out _);
                    Variant.Clear(ref inner);
                    Marshal.StructureToPtr(updated, variant.Pointer,
                        fDeleteOld: false);
                }
            }
            result = new Variant { VarType = 0 };
            return 0;
        }
    }
}

/// <summary>Invoke kind for VbAxHost.InvokeMember /
/// VbComObject.InvokeMember (DISPATCH_* flags).</summary>
public enum VbAxInvokeKind
{
    Method,
    PropertyGet,
    PropertyPut,
    PropertyPutRef,
}

/// <summary>IEnumVARIANT adapter for VB6 For Each over an OCX
/// collection (_NewEnum, DISPID -4).</summary>
public static class VbAxEnumerator
{
    [ComImport]
    [Guid("00020404-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IEnumVariant
    {
        // rgVar is VARIANT*: caller-allocated C array, not a
        // SAFEARRAY (see VbAxHost IDispatch.GetIDsOfNames).
        [PreserveSig] int Next(uint count, IntPtr items,
            out uint fetched);
        [PreserveSig] int Skip(uint count);
        [PreserveSig] int Reset();
        [PreserveSig] int Clone(
            [MarshalAs(UnmanagedType.Interface)]
            out IEnumVariant? clone);
    }

    /// <summary>Wrap a _NewEnum result (IEnumVARIANT dispatch, a
    /// CLR enumerable, or a SAFEARRAY) as an IEnumerator.</summary>
    public static System.Collections.IEnumerator FromObject(
        object? value, string displayName)
    {
        switch (value)
        {
            case null:
                throw new InvalidOperationException(
                    $"{displayName} is not enumerable " +
                    "(_NewEnum returned Nothing).");
            case System.Collections.IEnumerable enumerable:
                return enumerable.GetEnumerator();
            case System.Collections.IEnumerator enumerator:
                return enumerator;
        }
        // COM object: QueryInterface for IEnumVARIANT through the
        // RCW (Marshal.GetTypedObjectForIUnknown does the QI).
        var unknown = Marshal.GetIUnknownForObject(value);
        try
        {
            var typed = Marshal.GetTypedObjectForIUnknown(unknown,
                typeof(IEnumVariant));
            if (typed is IEnumVariant enumVariant)
                return new Enumerator(enumVariant);
        }
        catch (COMException) { /* fall through to clear error */ }
        finally { Marshal.Release(unknown); }
        throw new InvalidOperationException(
            $"{displayName} is not enumerable (_NewEnum result " +
            "does not implement IEnumVARIANT).");
    }

    private sealed class Enumerator : System.Collections.IEnumerator
    {
        private readonly IEnumVariant _enum;
        public Enumerator(IEnumVariant enumVariant) =>
            _enum = enumVariant;
        public object? Current { get; private set; }

        public bool MoveNext()
        {
            var buffer = ComBuffers.AllocZeroed(
                Marshal.SizeOf<VbAxHost.Variant>());
            try
            {
                var hr = _enum.Next(1, buffer, out var fetched);
                if (hr != 0 || fetched == 0)
                {
                    Current = null;
                    return false;
                }
                var item = Marshal.PtrToStructure<VbAxHost.Variant>(
                    buffer);
                Current = item.ToObject();
                VbAxHost.Variant.Clear(ref item);
                return true;
            }
            finally { Marshal.FreeHGlobal(buffer); }
        }

        public void Reset()
        {
            _enum.Reset();
            Current = null;
        }
    }
}

/// <summary>Base for generated wrappers over non-control coclasses
/// (helper objects: Dim x As New Lib.Class). Late-bound IDispatch
/// over a COM object created by CLSID — or wrapping an existing
/// dispatch handed back by another member — with the same member
/// API as VbAxHost and event sinking on every connection point.
/// Generated subclasses add the typed facade; this base is also
/// directly usable for fully late-bound access.</summary>
public class VbComObject : IDisposable
{
    private object? _dispatchObject;
    private VbAxHost.AxEventSink? _sink;
    private readonly List<(VbAxHost.IConnectionPoint Point,
        int Cookie)> _connections = new();
    private bool _disposed;

    /// <summary>Create by CLSID ("{...}"). Creation is lazy:
    /// first member access creates, so a missing/wrong-bitness
    /// server fails with a clear message at use, like VB6.</summary>
    public VbComObject(string clsid, string typeName = "",
        string? eventInterfaceId = null)
    {
        Clsid = clsid;
        TypeName = typeName;
        EventInterfaceId = eventInterfaceId;
    }

    /// <summary>Wrap an existing COM dispatch object (returned by
    /// another member). Takes ownership of the reference.</summary>
    public VbComObject(object dispatchObject, string typeName = "",
        string? eventInterfaceId = null)
    {
        _dispatchObject = dispatchObject;
        Clsid = "";
        TypeName = typeName;
        EventInterfaceId = eventInterfaceId;
        AttachEvents();
    }

    public string Clsid { get; }
    public string TypeName { get; }
    public string? EventInterfaceId { get; }

    /// <summary>Generic event notification (dispid + boxed args);
    /// generated wrappers override OnComEvent for typed events.</summary>
    public event Action<int, object?[]>? ComEventReceived;

    protected virtual object?[]? OnComEvent(int dispid,
        object?[] args) => null;

    internal object?[]? RaiseComEvent(int dispid, object?[] args)
    {
        var handled = OnComEvent(dispid, args);
        ComEventReceived?.Invoke(dispid, args);
        return handled;
    }

    private string DisplayName() =>
        TypeName.Length > 0 ? TypeName : "COM object " + Clsid;

    /// <summary>The underlying COM object, created on demand.
    /// Throws InvalidOperationException naming the CLSID and the
    /// likely cause (not registered / wrong bitness).</summary>
    public object DispatchObject
    {
        get
        {
            if (_dispatchObject is not null) return _dispatchObject;
            object? created = null;
            try
            {
                if (Guid.TryParse(Clsid, out var clsid))
                {
                    var type = Type.GetTypeFromCLSID(clsid);
                    if (type is not null)
                        created = Activator.CreateInstance(type);
                }
                else if (Type.GetTypeFromProgID(Clsid) is { } progType)
                {
                    created = Activator.CreateInstance(progType);
                }
            }
            catch (Exception ex) when (ex is COMException or
                System.Reflection.TargetInvocationException)
            {
                throw CreationFailure(ex);
            }
            _dispatchObject = created ?? throw CreationFailure(null);
            AttachEvents();
            return _dispatchObject;
        }
    }

    private InvalidOperationException CreationFailure(
        Exception? inner) =>
        new(AxActivation.ComposeCreationFailure(
                DisplayName(), Clsid, PeBitness.CurrentProcess,
                Clsid.Length > 0
                    ? VbAxHost.RegisteredServer(Clsid) : null,
                AxActivation.ExtractHResult(inner),
                inner?.Message, kind: "COM object"),
            inner);

    private VbAxHost.IDispatch Dispatch =>
        (VbAxHost.IDispatch)DispatchObject;

    private int ResolveDispId(string name, int dispid)
    {
        if (dispid != 0) return dispid;
        var hr = VbAxHost.TryResolveDispId(Dispatch, name,
            out var id);
        if (hr < 0)
            throw new InvalidOperationException(
                $"{DisplayName()} has no member '{name}' " +
                $"(GetIDsOfNames HRESULT 0x{hr:X8}; VB6 error 438).");
        return id;
    }

    public int GetDispId(string name) => ResolveDispId(name, 0);

    public bool HasMember(string name)
    {
        try { GetDispId(name); return true; }
        catch (InvalidOperationException) { return false; }
    }

    public object? GetMember(string name,
        params object?[] indexArgs) =>
        InvokeMember(name, 0, VbAxInvokeKind.PropertyGet, indexArgs);

    public object? GetMemberByDispId(int dispid,
        params object?[] indexArgs) =>
        InvokeMember("", dispid, VbAxInvokeKind.PropertyGet,
            indexArgs);

    public void SetMember(string name, object? value,
        int vtHint = 0) =>
        InvokeMember(name, 0, VbAxInvokeKind.PropertyPut,
            new object?[] { value }, new[] { vtHint });

    public void SetMember(string name, object?[] indexArgs,
        object? value, int vtHint = 0)
    {
        var args = new List<object?>(indexArgs) { value };
        var hints = new int[args.Count];
        hints[^1] = vtHint;
        InvokeMember(name, 0, VbAxInvokeKind.PropertyPut,
            args.ToArray(), hints);
    }

    public void SetMemberRef(string name, object? value,
        int vtHint = 0) =>
        InvokeMember(name, 0, VbAxInvokeKind.PropertyPutRef,
            new object?[] { value }, new[] { vtHint });

    public object? CallMember(string name, object?[] args,
        int[]? vtHints = null) =>
        InvokeMember(name, 0, VbAxInvokeKind.Method, args, vtHints);

    public object? CallMember(string name,
        params object?[] args) => CallMember(name, args, null);

    public object? CallMemberByDispId(int dispid, object?[] args,
        int[]? vtHints = null) =>
        InvokeMember("", dispid, VbAxInvokeKind.Method, args,
            vtHints);

    /// <summary>Full-control invoke by name or dispid; args
    /// mutated for ByRef hints (hint | 0x4000).</summary>
    public object? InvokeMember(string name, int dispid,
        VbAxInvokeKind kind, object?[] args, int[]? vtHints = null) =>
        VbAxHost.InvokeDispatchCore(Dispatch, DisplayName(),
            name.Length > 0 ? name : "dispid " + dispid,
            ResolveDispId(name, dispid), kind switch
            {
                VbAxInvokeKind.PropertyGet =>
                    VbAxHost.DispatchFlags.PropertyGet,
                VbAxInvokeKind.PropertyPut =>
                    VbAxHost.DispatchFlags.PropertyPut,
                VbAxInvokeKind.PropertyPutRef =>
                    VbAxHost.DispatchFlags.PropertyPutRef,
                _ => VbAxHost.DispatchFlags.Method,
            }, args, vtHints);

    /// <summary>_NewEnum enumerator for For Each.</summary>
    public System.Collections.IEnumerator GetComEnumerator() =>
        VbAxEnumerator.FromObject(
            CallMemberByDispId(-4, Array.Empty<object?>()),
            DisplayName());

    private void AttachEvents()
    {
        if (_dispatchObject is not
                VbAxHost.IConnectionPointContainer container)
            return;
        var points = VbAxHost.EnumConnectionPoints(container);
        if (points.Count == 0 && EventInterfaceId is not null &&
            Guid.TryParse(EventInterfaceId, out var iid) &&
            container.FindConnectionPoint(ref iid, out var found) >= 0 &&
            found is not null)
            points.Add(found);
        if (points.Count == 0) return;
        _sink = new VbAxHost.AxEventSink(RaiseComEvent, DisplayName);
        var sinkPtr = Marshal.GetComInterfaceForObject(_sink,
            typeof(VbAxHost.IDispatch));
        try
        {
            foreach (var point in points)
            {
                if (point.Advise(sinkPtr, out var cookie) >= 0)
                    _connections.Add((point, cookie));
                else
                    Marshal.ReleaseComObject(point);
            }
        }
        finally { Marshal.Release(sinkPtr); }
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;
        foreach (var (point, cookie) in _connections)
        {
            try { point.Unadvise(cookie); }
            catch (COMException) { /* server already gone */ }
            Marshal.ReleaseComObject(point);
        }
        _connections.Clear();
        _sink = null;
        if (_dispatchObject is not null &&
            Marshal.IsComObject(_dispatchObject))
            Marshal.ReleaseComObject(_dispatchObject);
        _dispatchObject = null;
        GC.SuppressFinalize(this);
    }
}
