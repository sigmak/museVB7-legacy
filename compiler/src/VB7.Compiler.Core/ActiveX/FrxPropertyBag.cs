using System.Globalization;
using System.Text;

namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// .frx binary property bag (real OCX hosting, 2026-12-13).
//
// What VB6 does: simple OCX properties are text lines in the .frm
// (Rows = 5); anything binary/large becomes a reference into the
// sibling .frx file, `"Form1.frx":0000` (hex offset), most notably
// OleObjectBlob — the control's own persisted state. The .frx file
// has no directory: blobs are concatenated and the .frm offsets are
// the only index, and the blob formats are per-control and
// undocumented (picture blobs carry a 12-byte header: total-4,
// 'lt', data size, then the image bytes).
//
// What VB7 does, honestly:
//   * FrxFile reads/writes blobs by offset (slice to the next known
//     offset / EOF), preserving opaque VB6 blobs byte-for-byte. An
//     opaque OleObjectBlob is handed to the hosted control at run
//     time via IPersistStreamInit/IPersistStream (VbAxHost), which is
//     the interface VB6's blob was produced through.
//   * FrxPropertyBag is VB7's documented typed bag (magic "VB7PB1")
//     for the common types — integers, bool, string, float/double,
//     color, date, currency — with font/picture as opaque bytes.
//     It round-trips losslessly and is what VB7 writes when it saves
//     OCX properties into a .frx; it is NOT claimed byte-compatible
//     with VB6's undocumented per-control blobs.
//   * The bridge (ApplyToControl / FromControl) moves values between
//     a FrmControl's property lines and a bag, so .frm OCX properties
//     load/save through the bag where a .frx is present and stay
//     extension text lines otherwise.
// ---------------------------------------------------------------------

/// <summary>One typed property-bag value.</summary>
public sealed record FrxValue(AxVarType Kind, object? Value)
{
    public static FrxValue OfBool(bool v) => new(AxVarType.Boolean, v);
    public static FrxValue OfShort(short v) => new(AxVarType.Short, v);
    public static FrxValue OfLong(int v) => new(AxVarType.Long, v);
    public static FrxValue OfByte(byte v) => new(AxVarType.Byte, v);
    public static FrxValue OfSingle(float v) => new(AxVarType.Single, v);
    public static FrxValue OfDouble(double v) => new(AxVarType.Double, v);
    public static FrxValue OfString(string v) => new(AxVarType.String, v);
    public static FrxValue OfDate(DateTime v) => new(AxVarType.Date, v);
    public static FrxValue OfCurrency(decimal v) =>
        new(AxVarType.Currency, v);
    /// <summary>OLE color (&amp;H00BBGGRR / &amp;H800000xx system).</summary>
    public static FrxValue OfColor(int ole) => new(AxVarType.UInt32, ole);
    /// <summary>Font/picture/anything VB7 does not interpret: kept
    /// byte-for-byte (documented limit).</summary>
    public static FrxValue OfOpaque(byte[] bytes) =>
        new(AxVarType.Unknown, bytes);
}

/// <summary>Ordered name -> typed value bag with a documented binary
/// form: "VB7PB1" magic, u16 count, then per entry u16 name length +
/// UTF-8 name, u16 VARTYPE, value in VARIANT layout (BSTR as u32
/// char count + UTF-16LE, opaque as u32 length + bytes).</summary>
public sealed class FrxPropertyBag
{
    private static readonly byte[] Magic =
        Encoding.ASCII.GetBytes("VB7PB1");

    private readonly List<(string Name, FrxValue Value)> _entries = new();

    public IReadOnlyList<(string Name, FrxValue Value)> Entries => _entries;

    public FrxValue? Find(string name) => _entries
        .FirstOrDefault(e => e.Name.Equals(name,
            StringComparison.OrdinalIgnoreCase)).Value;

    public void Set(string name, FrxValue value)
    {
        var index = _entries.FindIndex(e => e.Name.Equals(name,
            StringComparison.OrdinalIgnoreCase));
        if (index >= 0) _entries[index] = (name, value);
        else _entries.Add((name, value));
    }

    public byte[] ToBytes()
    {
        using var stream = new MemoryStream();
        using var writer = new BinaryWriter(stream);
        writer.Write(Magic);
        writer.Write((ushort)_entries.Count);
        foreach (var (name, value) in _entries)
        {
            var nameBytes = Encoding.UTF8.GetBytes(name);
            writer.Write((ushort)nameBytes.Length);
            writer.Write(nameBytes);
            writer.Write((ushort)value.Kind);
            WriteValue(writer, value);
        }
        writer.Flush();
        return stream.ToArray();
    }

    private static void WriteValue(BinaryWriter writer, FrxValue value)
    {
        switch (value.Kind)
        {
            case AxVarType.Boolean:
                writer.Write((short)((bool)value.Value! ? -1 : 0));
                break;
            case AxVarType.Short:
                writer.Write((short)value.Value!);
                break;
            case AxVarType.Long or AxVarType.Int or AxVarType.Error:
                writer.Write((int)value.Value!);
                break;
            case AxVarType.UInt32 or AxVarType.UInt:
                writer.Write(unchecked((uint)(int)value.Value!));
                break;
            case AxVarType.UInt16:
                writer.Write((ushort)value.Value!);
                break;
            case AxVarType.Byte:
                writer.Write((byte)value.Value!);
                break;
            case AxVarType.Single:
                writer.Write((float)value.Value!);
                break;
            case AxVarType.Double:
                writer.Write((double)value.Value!);
                break;
            case AxVarType.Date:
                writer.Write(((DateTime)value.Value!).ToOADate());
                break;
            case AxVarType.Currency:
                writer.Write((long)Math.Round(
                    (decimal)value.Value! * 10000m));
                break;
            case AxVarType.Int64:
                writer.Write((long)value.Value!);
                break;
            case AxVarType.UInt64:
                writer.Write((ulong)value.Value!);
                break;
            case AxVarType.String:
            {
                var text = (string)value.Value!;
                writer.Write((uint)text.Length);
                writer.Write(Encoding.Unicode.GetBytes(text));
                break;
            }
            case AxVarType.Empty:
            case AxVarType.Null:
                break;
            default: // opaque (font/picture/dispatch/unknown)
            {
                var bytes = value.Value as byte[] ?? Array.Empty<byte>();
                writer.Write((uint)bytes.Length);
                writer.Write(bytes);
                break;
            }
        }
    }

    /// <summary>Parse a bag; null when the bytes are not a VB7 bag
    /// (e.g. a genuine VB6 opaque OleObjectBlob — preserved as-is by
    /// the caller, never misinterpreted).</summary>
    public static FrxPropertyBag? TryParse(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length < Magic.Length + 2 ||
            !bytes[..Magic.Length].SequenceEqual(Magic))
            return null;
        try
        {
            var bag = new FrxPropertyBag();
            var pos = Magic.Length;
            var count = BitConverter.ToUInt16(bytes[pos..]);
            pos += 2;
            for (var i = 0; i < count; i++)
            {
                var nameLength = BitConverter.ToUInt16(bytes[pos..]);
                pos += 2;
                var name = Encoding.UTF8.GetString(
                    bytes.Slice(pos, nameLength));
                pos += nameLength;
                var kind = (AxVarType)BitConverter.ToUInt16(bytes[pos..]);
                pos += 2;
                bag._entries.Add((name, ReadValue(bytes, ref pos, kind)));
            }
            return bag;
        }
        catch (Exception ex) when (ex is ArgumentOutOfRangeException or
                                       IndexOutOfRangeException)
        {
            return null; // truncated/corrupt: opaque, not a crash
        }
    }

    private static FrxValue ReadValue(
        ReadOnlySpan<byte> bytes, ref int pos, AxVarType kind)
    {
        switch (kind)
        {
            case AxVarType.Boolean:
                var b = BitConverter.ToInt16(bytes[pos..]) != 0;
                pos += 2;
                return FrxValue.OfBool(b);
            case AxVarType.Short:
                var s = BitConverter.ToInt16(bytes[pos..]);
                pos += 2;
                return FrxValue.OfShort(s);
            case AxVarType.Long or AxVarType.Int or AxVarType.Error:
                var l = BitConverter.ToInt32(bytes[pos..]);
                pos += 4;
                return new FrxValue(kind, l);
            case AxVarType.UInt32 or AxVarType.UInt:
                var u = unchecked((int)BitConverter.ToUInt32(bytes[pos..]));
                pos += 4;
                return new FrxValue(kind, u);
            case AxVarType.UInt16:
                var u16 = BitConverter.ToUInt16(bytes[pos..]);
                pos += 2;
                return new FrxValue(kind, u16);
            case AxVarType.Byte:
                return FrxValue.OfByte(bytes[pos++]);
            case AxVarType.Single:
                var f = BitConverter.ToSingle(bytes[pos..]);
                pos += 4;
                return FrxValue.OfSingle(f);
            case AxVarType.Double:
                var d = BitConverter.ToDouble(bytes[pos..]);
                pos += 8;
                return FrxValue.OfDouble(d);
            case AxVarType.Date:
                var date = DateTime.FromOADate(
                    BitConverter.ToDouble(bytes[pos..]));
                pos += 8;
                return FrxValue.OfDate(date);
            case AxVarType.Currency:
                var cy = BitConverter.ToInt64(bytes[pos..]);
                pos += 8;
                return FrxValue.OfCurrency(cy / 10000m);
            case AxVarType.Int64:
                var i64 = BitConverter.ToInt64(bytes[pos..]);
                pos += 8;
                return new FrxValue(kind, i64);
            case AxVarType.UInt64:
                var u64 = BitConverter.ToUInt64(bytes[pos..]);
                pos += 8;
                return new FrxValue(kind, u64);
            case AxVarType.String:
            {
                var chars = (int)BitConverter.ToUInt32(bytes[pos..]);
                pos += 4;
                var text = Encoding.Unicode.GetString(
                    bytes.Slice(pos, chars * 2));
                pos += chars * 2;
                return FrxValue.OfString(text);
            }
            case AxVarType.Empty:
            case AxVarType.Null:
                return new FrxValue(kind, null);
            default:
            {
                var length = (int)BitConverter.ToUInt32(bytes[pos..]);
                pos += 4;
                var opaque = bytes.Slice(pos, length).ToArray();
                pos += length;
                return new FrxValue(kind, opaque);
            }
        }
    }

    // ---- .frm bridge ---------------------------------------------------

    /// <summary>Bag from a control's .frm property lines (scalar
    /// values only; BeginProperty blocks and .frx references are the
    /// caller's separate concern). Property types come from the type
    /// library model when available, else inferred from the value.</summary>
    public static FrxPropertyBag FromControl(
        FrmControl control, AxCoClass? coclass = null)
    {
        var bag = new FrxPropertyBag();
        foreach (var property in control.Properties)
        {
            if (property.IsBlock ||
                property.Value is FrmValue.FrxReference)
                continue;
            var model = coclass?.FindProperty(property.Name);
            var value = property.Value switch
            {
                FrmValue.String text => FrxValue.OfString(text.Value),
                FrmValue.Number number => model?.Type.Kind switch
                {
                    AxVarType.Boolean =>
                        FrxValue.OfBool(number.Value != 0),
                    AxVarType.Short =>
                        FrxValue.OfShort((short)number.Value),
                    AxVarType.Byte =>
                        FrxValue.OfByte((byte)number.Value),
                    AxVarType.Single =>
                        FrxValue.OfSingle((float)number.Value),
                    AxVarType.Double =>
                        FrxValue.OfDouble(number.Value),
                    AxVarType.UInt32 when model.Type.IsColor =>
                        FrxValue.OfColor((int)number.Value),
                    _ => number.Value == Math.Truncate(number.Value)
                        ? FrxValue.OfLong((int)number.Value)
                        : FrxValue.OfDouble(number.Value),
                },
                _ => null,
            };
            if (value is not null) bag.Set(property.Name, value);
        }
        return bag;
    }

    /// <summary>Apply bag values back onto a control's property lines
    /// (existing lines keep their position; new ones append). Opaque
    /// entries (font/picture) are skipped: they have no text form.</summary>
    public void ApplyToControl(FrmControl control)
    {
        foreach (var (name, value) in _entries)
        {
            FrmValue? frmValue = value.Kind switch
            {
                AxVarType.String =>
                    new FrmValue.String((string)value.Value!),
                AxVarType.Boolean =>
                    FrmValue.Number.OfBool((bool)value.Value!),
                AxVarType.Short or AxVarType.Long or AxVarType.Int or
                AxVarType.Byte or AxVarType.UInt16 or AxVarType.Error =>
                    FrmValue.Number.Of(
                        Convert.ToDouble(value.Value,
                            CultureInfo.InvariantCulture)),
                AxVarType.UInt32 or AxVarType.UInt =>
                    new FrmValue.Number((int)value.Value!,
                        "&H" + unchecked((uint)(int)value.Value!)
                            .ToString("X8", CultureInfo.InvariantCulture) +
                        "&"),
                AxVarType.Single or AxVarType.Double =>
                    FrmValue.Number.Of(
                        Convert.ToDouble(value.Value,
                            CultureInfo.InvariantCulture)),
                _ => null,
            };
            if (frmValue is not null)
                control.SetProperty(name, frmValue);
        }
    }
}

/// <summary>.frx blob storage: concatenated blobs addressed by the
/// hex offsets in .frm `"Form1.frx":0000` references. There is no
/// directory, so a blob's length is "to the next known offset or
/// EOF" — exactly how VB6 itself finds them.</summary>
public static class FrxFile
{
    /// <summary>Parse the hex offset of a .frx reference ("0000",
    /// "08CA"). Null when unparseable.</summary>
    public static int? ParseOffset(string offset) =>
        int.TryParse(offset.Trim(),
            NumberStyles.HexNumber, CultureInfo.InvariantCulture,
            out var value) ? value : null;

    public static string FormatOffset(int offset) =>
        offset.ToString("X4", CultureInfo.InvariantCulture);

    /// <summary>All .frx offsets referenced by a form document
    /// (sorted), for blob slicing.</summary>
    public static IReadOnlyList<int> ReferencedOffsets(FrmDocument doc)
    {
        var offsets = new SortedSet<int>();
        void Visit(FrmControl control)
        {
            foreach (var property in control.Properties)
            {
                if (property.Value is FrmValue.FrxReference reference &&
                    ParseOffset(reference.Offset) is { } offset)
                    offsets.Add(offset);
                if (property.SubProperties is not null)
                    foreach (var sub in property.SubProperties)
                        if (sub.Value is FrmValue.FrxReference subRef &&
                            ParseOffset(subRef.Offset) is { } subOffset)
                            offsets.Add(subOffset);
            }
            foreach (var child in control.Children) Visit(child);
        }
        Visit(doc.Root);
        return offsets.ToList();
    }

    /// <summary>The blob at <paramref name="offset"/>: bytes up to
    /// the next known offset or EOF. Null when out of range.</summary>
    public static byte[]? ReadBlob(
        byte[] frxBytes, int offset,
        IReadOnlyList<int>? knownOffsets = null)
    {
        if (offset < 0 || offset >= frxBytes.Length) return null;
        var end = frxBytes.Length;
        if (knownOffsets is not null)
            foreach (var known in knownOffsets)
                if (known > offset && known < end) end = known;
        return frxBytes[offset..end];
    }

    /// <summary>Append a blob, returning its offset (existing blobs
    /// are never moved: .frm offsets into them stay valid).</summary>
    public static (byte[] Bytes, int Offset) AppendBlob(
        byte[] frxBytes, byte[] blob)
    {
        var result = new byte[frxBytes.Length + blob.Length];
        frxBytes.CopyTo(result, 0);
        blob.CopyTo(result, frxBytes.Length);
        return (result, frxBytes.Length);
    }
}
