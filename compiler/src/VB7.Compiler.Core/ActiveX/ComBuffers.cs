using System.Runtime.InteropServices;

namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// Manual unmanaged buffers for COM interop array parameters.
//
// COM interface array parameters marshal as SAFEARRAY by default in
// .NET — even [Out] int[] with no MarshalAs, and LPArray attributes
// do not save every shape (an [Out] DISPID array still went through
// MngdSafeArrayMarshaler). The native signatures we call take plain
// C arrays (LPOLESTR* rgNames, DISPID* rgDispId, IConnectionPoint**
// rgp, void* pv, VARIANT* rgVar): the callee writes raw elements
// into caller-allocated memory. Handing it a SAFEARRAY descriptor
// corrupts memory and the process dies with an unrecoverable
// Internal CLR error (0x80131506) — Farpoint Spread FPSPRU80 in
// the type-library helper (ITypeInfo::GetNames, 2026-12-13) and
// again in the x86 IDE designer (IDispatch::GetIDsOfNames via
// VbAxHost.FlushQueue, same day).
//
// Rule for this codebase: NO array parameters on COM interfaces or
// P/Invokes, ever. Allocate the buffer here, pass a bare IntPtr,
// read elements back manually, free what we allocated. The IdeCheck
// marshaling scan enforces this over every COM declaration in
// Compiler.Core and VB7.WinForms.
//
// This file is linked into VB7.WinForms (internal there) so the
// runtime host shares the exact buffer logic the headless checks
// drive; made programs must not drag in the compiler.
// ---------------------------------------------------------------------

#if VB7_LINKED_INTERNAL
internal
#else
public
#endif
static class ComBuffers
{
    /// <summary>Zero-initialized unmanaged buffer of at least one
    /// byte (a zero-length request still gets a valid pointer, so
    /// callers never pass IntPtr.Zero where the callee may write).
    /// Free with Marshal.FreeHGlobal.</summary>
    public static IntPtr AllocZeroed(int bytes)
    {
        var size = Math.Max(1, bytes);
        var buffer = Marshal.AllocHGlobal(size);
        for (var i = 0; i < size; i++)
            Marshal.WriteByte(buffer, i, 0);
        return buffer;
    }

    /// <summary>LPOLESTR* name array for
    /// IDispatch::GetIDsOfNames: a buffer of LPWSTR pointers, each
    /// a NUL-terminated UTF-16 string we own (the callee only
    /// reads). Free with FreeNameArray.</summary>
    public static IntPtr AllocNameArray(
        IReadOnlyList<string> names, out IntPtr[] strings)
    {
        strings = new IntPtr[names.Count];
        var buffer = AllocZeroed(
            Math.Max(1, names.Count) * IntPtr.Size);
        try
        {
            for (var i = 0; i < names.Count; i++)
            {
                strings[i] = Marshal.StringToHGlobalUni(names[i]);
                Marshal.WriteIntPtr(buffer, i * IntPtr.Size,
                    strings[i]);
            }
        }
        catch
        {
            FreeNameArray(buffer, strings);
            throw;
        }
        return buffer;
    }

    public static void FreeNameArray(IntPtr buffer,
        IntPtr[] strings)
    {
        foreach (var text in strings)
            if (text != IntPtr.Zero)
                Marshal.FreeHGlobal(text);
        if (buffer != IntPtr.Zero)
            Marshal.FreeHGlobal(buffer);
    }

    /// <summary>Read the LPWSTR pointers back out of a name array
    /// (verification/diagnostics; the strings are still ours).</summary>
    public static string[] ReadNameArray(IntPtr buffer, int count)
    {
        var names = new string[Math.Max(0, count)];
        for (var i = 0; i < names.Length; i++)
        {
            var text = Marshal.ReadIntPtr(
                buffer, i * IntPtr.Size);
            names[i] = text == IntPtr.Zero
                ? "" : Marshal.PtrToStringUni(text) ?? "";
        }
        return names;
    }

    /// <summary>DISPID* out-buffer for GetIDsOfNames, zero-filled
    /// so a callee that fills fewer slots leaves readable zeros,
    /// never garbage. Free with Marshal.FreeHGlobal.</summary>
    public static IntPtr AllocInt32Buffer(int count) =>
        AllocZeroed(Math.Max(1, count) * sizeof(int));

    public static int[] ReadInt32Buffer(IntPtr buffer, int count)
    {
        var values = new int[Math.Max(0, count)];
        for (var i = 0; i < values.Length; i++)
            values[i] = Marshal.ReadInt32(
                buffer, i * sizeof(int));
        return values;
    }

    /// <summary>Pointer-array out-buffer (IConnectionPoint**,
    /// VARIANT* element storage is sized by the caller through
    /// AllocZeroed). Zero-filled: slots the callee did not fill
    /// stay IntPtr.Zero. Free with Marshal.FreeHGlobal.</summary>
    public static IntPtr AllocPointerBuffer(int count) =>
        AllocZeroed(Math.Max(1, count) * IntPtr.Size);

    /// <summary>Read up to <paramref name="count"/> pointers,
    /// clamped to the allocated <paramref name="capacity"/>: a
    /// bogus fetched count from a broken server must not walk off
    /// the buffer.</summary>
    public static IntPtr[] ReadPointerBuffer(IntPtr buffer,
        int count, int capacity)
    {
        var take = Math.Clamp(count, 0, Math.Max(0, capacity));
        var pointers = new IntPtr[take];
        for (var i = 0; i < take; i++)
            pointers[i] = Marshal.ReadIntPtr(
                buffer, i * IntPtr.Size);
        return pointers;
    }

    /// <summary>Copy managed bytes into a fresh unmanaged buffer
    /// (IStream::Write pv). Free with Marshal.FreeHGlobal.</summary>
    public static IntPtr AllocByteBuffer(byte[] bytes)
    {
        var buffer = AllocZeroed(bytes.Length);
        if (bytes.Length > 0)
            Marshal.Copy(bytes, 0, buffer, bytes.Length);
        return buffer;
    }

    /// <summary>Copy bytes out of an unmanaged buffer
    /// (IStream::Read pv); a negative/bogus count reads nothing.</summary>
    public static byte[] ReadByteBuffer(IntPtr buffer, int count)
    {
        var bytes = new byte[Math.Max(0, count)];
        if (bytes.Length > 0)
            Marshal.Copy(buffer, bytes, 0, bytes.Length);
        return bytes;
    }
}
