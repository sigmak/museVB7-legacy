using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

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
}

/// <summary>AxHost-based ActiveX host with VB6 extender semantics and
/// late-bound IDispatch access. Generated wrappers derive from this;
/// the designer instantiates it directly when the type library is
/// known and the process bitness matches.</summary>
public class VbAxHost : AxHost, IVbControl
{
    private readonly string _clsid;
    private readonly string? _eventInterfaceId;
    private AxEventSink? _sink;
    private IConnectionPoint? _connectionPoint;
    private int _connectionCookie;
    private bool _sinkAttached;
    // Design-time property sets (InitializeComponent) arrive before
    // the OCX is sited/activated; like AxHost BeginInit/EndInit they
    // are queued and applied when the OCX is created, instead of
    // forcing in-place activation without a parent. Method calls
    // and property reads force creation (VB6 Load semantics).
    private bool _ocxCreated;
    private bool _flushingQueue;
    private readonly List<QueuedOcxAction> _queue = new();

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
        FlushQueue();
    }

    protected override void OnHandleCreated(EventArgs e)
    {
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
                        case "blob":
                            LoadOcxBlob(action.Blob!);
                            break;
                        case "font":
                            var font = action.Font!.Value;
                            SetOcxFont(font.Name, font.Size, font.Bold,
                                font.Italic, font.Underline,
                                font.Strikethrough);
                            break;
                    }
                }
                catch (Exception ex) when (!action.Strict &&
                    ex is InvalidOperationException or COMException)
                {
                    // Extender no-op semantics for queued Try sets.
                }
            }
        }
        finally
        {
            _flushingQueue = false;
        }
    }

    private InvalidOperationException CreationFailure(Exception? inner)
    {
        var name = OcxTypeName.Length > 0 ? OcxTypeName : "ActiveX control";
        var process = Environment.Is64BitProcess ? "64-bit" : "32-bit";
        var registered = IsRegistered(_clsid);
        var cause = registered
            ? $"it is registered, but this process is {process} and " +
              "an in-process OCX must match the host bitness (most " +
              "legacy OCXs are 32-bit: the made program must target " +
              "win-x86, and the IDE must run as win-x86 to design " +
              "with the real control)"
            : "it is not registered on this machine; register it " +
              "with regsvr32 (32-bit OCX: " +
              @"C:\Windows\SysWOW64\regsvr32.exe) or install the " +
              "product that ships it";
        return new InvalidOperationException(
            $"Cannot create ActiveX control {name} (CLSID {_clsid}): " +
            cause + ".",
            inner);
    }

    /// <summary>True when the CLSID has an InprocServer32 registered
    /// (either registry view). Designer placeholder decision.</summary>
    public static bool IsRegistered(string clsid) =>
        RegisteredServerPath(clsid) is not null;

    /// <summary>Registered in-process server path for a CLSID, from
    /// the 64-bit or 32-bit (WOW6432Node) registry view.</summary>
    public static string? RegisteredServerPath(string clsid)
    {
        foreach (var view in new[]
                 {
                     RegistryView.Registry64, RegistryView.Registry32,
                 })
        {
            try
            {
                using var root = RegistryKey.OpenBaseKey(
                    RegistryHive.ClassesRoot, view);
                using var key = root.OpenSubKey(
                    $@"CLSID\{clsid}\InprocServer32");
                if (key?.GetValue(null) is string path &&
                    path.Length > 0)
                    return path;
            }
            catch (Exception ex) when (ex is System.Security.SecurityException
                                           or UnauthorizedAccessException
                                           or IOException)
            {
                // Registry view unavailable: treat as unregistered.
            }
        }
        return null;
    }

    // ---- late-bound IDispatch -------------------------------------------

    private const int VtI4 = 3;
    private const int VtBstr = 8;
    private const int VtUInt32 = 19;
    private const int DispIdPropertyPut = -3;

    private IDispatch Dispatch =>
        (IDispatch)EnsureOcx();

    private int ResolveDispId(IDispatch dispatch, string name, int dispid)
    {
        if (dispid != 0) return dispid;
        var names = new[] { name };
        var ids = new int[1];
        var hr = dispatch.GetIDsOfNames(Guid.Empty, names, 1, 0, ids);
        if (hr < 0)
            throw new InvalidOperationException(
                $"{DisplayName()} has no member '{name}' " +
                $"(GetIDsOfNames HRESULT 0x{hr:X8}; VB6 error 438).");
        return ids[0];
    }

    private string DisplayName() =>
        OcxTypeName.Length > 0 ? OcxTypeName : "ActiveX control " + _clsid;

    /// <summary>Property get by dispid (0 = resolve by name), with
    /// optional index arguments for indexed properties.</summary>
    public object? GetOcxProperty(string name, int dispid = 0,
        object?[]? indexArgs = null)
    {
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
        if (!_ocxCreated)
        {
            _queue.Add(new QueuedOcxAction("tryput", name, 0, value,
                vtHint, null, Strict: false));
            return;
        }
        var dispatch = Dispatch; // throws the clear creation error
        var names = new[] { name };
        var ids = new int[1];
        if (dispatch.GetIDsOfNames(Guid.Empty, names, 1, 0, ids) < 0)
            return; // control has no such property: extender no-op
        SetOcxProperty(name, ids[0], value, vtHint);
    }

    private object? InvokeDispatch(string name, int dispid,
        DispatchFlags flags, object?[] args, int[]? vtHints)
    {
        var dispatch = Dispatch;
        var id = ResolveDispId(dispatch, name, dispid);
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
                    $"{DisplayName()}.{name} failed " +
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

    private static void FreeExcepInfo(ref ExcepInfo exception)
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
            var written = 0;
            var hr = streamObject.Write(blob, blob.Length, ref written);
            if (hr < 0)
                throw new InvalidOperationException(
                    $"{DisplayName()}: writing the .frx OleObjectBlob " +
                    $"to a stream failed (HRESULT 0x{hr:X8}).");
            streamObject.Seek(0, 0, IntPtr.Zero);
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

    /// <summary>Apply a VB6 BeginProperty Font block: create a
    /// StdFont, set its properties late-bound, and put it into the
    /// control's Font property. No-op when the control has no Font
    /// property.</summary>
    public void SetOcxFont(string name, double size, bool bold,
        bool italic, bool underline, bool strikethrough)
    {
        if (!_ocxCreated)
        {
            _queue.Add(new QueuedOcxAction("font", "", 0, null, 0,
                null, Strict: false,
                Font: (name, size, bold, italic, underline,
                       strikethrough)));
            return;
        }
        var dispatch = Dispatch;
        var ids = new int[1];
        if (dispatch.GetIDsOfNames(Guid.Empty, new[] { "Font" }, 1, 0,
                ids) < 0)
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
            SetOcxPropertyRef("Font", ids[0], font, 9);
        }
        finally
        {
            Marshal.ReleaseComObject(font);
        }
    }

    private void SetDispatchProperty(IDispatch dispatch, string name,
        object value, int vtHint)
    {
        var ids = new int[1];
        if (dispatch.GetIDsOfNames(Guid.Empty, new[] { name }, 1, 0,
                ids) < 0)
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
            dispatch.Invoke(ids[0], Guid.Empty, 0,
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
        IConnectionPoint? point = null;
        if (_eventInterfaceId is not null &&
            Guid.TryParse(_eventInterfaceId, out var eventIid))
        {
            container.FindConnectionPoint(ref eventIid, out point);
        }
        if (point is null)
        {
            // No known event IID (designer direct host): advise the
            // first connection point the control offers.
            if (container.EnumConnectionPoints(out var enumerator) >= 0 &&
                enumerator is not null)
            {
                var points = new IConnectionPoint?[1];
                if (enumerator.Next(1, points, out var fetched) >= 0 &&
                    fetched == 1)
                    point = points[0];
                Marshal.ReleaseComObject(enumerator);
            }
        }
        if (point is null) return;
        _sink = new AxEventSink(this);
        var sinkPtr = Marshal.GetComInterfaceForObject(_sink,
            typeof(IDispatch));
        try
        {
            var hr = point.Advise(sinkPtr, out _connectionCookie);
            if (hr < 0)
            {
                Marshal.ReleaseComObject(point);
                _sink = null;
                return;
            }
        }
        finally
        {
            Marshal.Release(sinkPtr);
        }
        _connectionPoint = point;
        _sinkAttached = true;
    }

    private void DetachEventSink()
    {
        if (!_sinkAttached) return;
        _sinkAttached = false;
        try
        {
            _connectionPoint?.Unadvise(_connectionCookie);
        }
        catch (COMException) { /* control already gone */ }
        if (_connectionPoint is not null)
            Marshal.ReleaseComObject(_connectionPoint);
        _connectionPoint = null;
        _sink = null;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) DetachEventSink();
        base.Dispose(disposing);
    }

    // ---- COM interop ---------------------------------------------------------

    [Flags]
    private enum DispatchFlags : ushort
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
                                ? Marshal.GetIDispatchForObject(value)
                                : Marshal.GetIUnknownForObject(value) };
            }
            return value switch
            {
                null => new Variant { VarType = 1 }, // VT_NULL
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
                _ => new Variant { VarType = 9,
                    Pointer = Marshal.GetIDispatchForObject(value) },
            };
        }

        public object? ToObject()
        {
            if ((VarType & ByRefFlag) != 0 && Pointer != IntPtr.Zero)
                return Marshal.PtrToStructure<Variant>(Pointer)
                    .ToObject();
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
                _ => null,
            };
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
        [PreserveSig] int GetIDsOfNames(
            [MarshalAs(UnmanagedType.LPStruct)] Guid iid,
            [MarshalAs(UnmanagedType.LPArray,
                ArraySubType = UnmanagedType.LPWStr)] string[] names,
            int count, int lcid, [Out] int[] dispIds);
        [PreserveSig] int Invoke(int dispId,
            [MarshalAs(UnmanagedType.LPStruct)] Guid iid, int lcid,
            ushort flags, ref DispParams parameters,
            ref Variant result, ref ExcepInfo exception,
            out uint argError);
    }

    [ComImport]
    [Guid("B196B284-BAB4-101A-B69C-00AA00341D07")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IConnectionPointContainer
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
    private interface IConnectionPoint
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
    private interface IEnumConnectionPoints
    {
        [PreserveSig] int Next(int count,
            [Out, MarshalAs(UnmanagedType.LPArray,
                ArraySubType = UnmanagedType.Interface)]
            IConnectionPoint?[] points, out int fetched);
        [PreserveSig] int Skip(int count);
        [PreserveSig] int Reset();
        [PreserveSig] int Clone(
            [MarshalAs(UnmanagedType.Interface)]
            out IEnumConnectionPoints? clone);
    }

    [ComImport]
    [Guid("0000010A-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPersist
    {
        [PreserveSig] int GetClassID(out Guid clsid);
    }

    [ComImport]
    [Guid("00000109-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPersistStream : IPersist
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
    private interface IPersistStreamInit : IPersist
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
    private interface IStream
    {
        [PreserveSig] int Read(IntPtr buffer, int count,
            IntPtr read);
        [PreserveSig] int Write(
            [MarshalAs(UnmanagedType.LPArray)] byte[] buffer,
            int count, ref int written);
        [PreserveSig] int Seek(long offset, int origin,
            IntPtr newPosition);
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
    private sealed class AxEventSink : IDispatch, ICustomQueryInterface
    {
        private readonly VbAxHost _host;

        public AxEventSink(VbAxHost host) => _host = host;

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

        int IDispatch.GetIDsOfNames(Guid iid, string[] names,
            int count, int lcid, int[] dispIds) =>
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
                modified = _host.RaiseOcxEvent(dispId, args);
            }
            catch (Exception ex)
            {
                // An exception in a VB6 event handler must not unwind
                // into the OCX; report it as a dispatch exception.
                exception.Code = 1001;
                exception.SourcePtr = Marshal.StringToBSTR(
                    _host.DisplayName());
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
