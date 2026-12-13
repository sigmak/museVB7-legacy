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
//   * FrxPropertyBag is VB7's documented typed bag (magic "VB7PB2";
//     "VB7PB1" bags still parse) for EVERY Variant type a design-
//     time property can hold — all integer widths, bool, string,
//     float/double, color, date, currency, decimal, enum (value +
//     enum type name), SAFEARRAYs of scalars/strings, Empty/Null,
//     font BeginProperty blocks (nested bag), and font/picture/
//     OleObjectBlob as opaque bytes with a type tag. It round-trips
//     losslessly and is what VB7 writes when it saves OCX
//     properties into a .frx; it is NOT claimed byte-compatible
//     with VB6's undocumented per-control blobs.
//   * The bridge (ApplyToControl / FromControl) moves values between
//     a FrmControl's property lines and a bag, so .frm OCX properties
//     load/save through the bag where a .frx is present and stay
//     extension text lines otherwise.
// ---------------------------------------------------------------------

/// <summary>One typed property-bag value. TypeName tags enum
/// values ("ScrollBarsSettings"), font/picture blobs ("Font",
/// "Picture"), nested BeginProperty blocks ("Font" block), and
/// raw .frm text ("Raw"). IsArray values hold object?[] of
/// element values with ElementKind describing the elements.</summary>
public sealed record FrxValue(
    AxVarType Kind, object? Value,
    string? TypeName = null,
    bool IsArray = false,
    AxVarType ElementKind = AxVarType.Variant)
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
    public static FrxValue OfOpaque(byte[] bytes,
        string? typeName = null) =>
        new(AxVarType.Unknown, bytes, typeName);
    public static FrxValue OfDecimal(decimal v) =>
        new(AxVarType.Decimal, v);
    public static FrxValue OfEnum(int v, string enumName) =>
        new(AxVarType.Long, v, enumName);
    public static FrxValue OfInt64(long v) =>
        new(AxVarType.Int64, v);
    public static FrxValue OfUInt32(uint v) =>
        new(AxVarType.UInt32, unchecked((int)v));
    public static FrxValue OfEmpty() => new(AxVarType.Empty, null);
    public static FrxValue OfNull() => new(AxVarType.Null, null);
    /// <summary>SAFEARRAY value: elements boxed, element kind kept.</summary>
    public static FrxValue OfArray(AxVarType elementKind,
        IEnumerable<object?> elements) =>
        new(elementKind, elements.ToArray(), null,
            IsArray: true, ElementKind: elementKind);
    /// <summary>BeginProperty block (Font etc.) as a nested bag.</summary>
    public static FrxValue OfBlock(string blockName,
        FrxPropertyBag block) =>
        new(AxVarType.Dispatch, block.ToBytes(), blockName);
}

/// <summary>Ordered name -> typed value bag with a documented binary
/// form: "VB7PB2" magic, u32 count, then per entry u16 name length +
/// UTF-8 name, u16 VARTYPE (VT_ARRAY flag for arrays), u16 element
/// VARTYPE, u16 type-name length + UTF-8 type name, value in
/// VARIANT layout (BSTR as u32 char count + UTF-16LE, opaque as u32
/// length + bytes, array as u32 count + element values).
/// "VB7PB1" (u16 count, no element/type-name) still parses.</summary>
public sealed class FrxPropertyBag
{
    private static readonly byte[] Magic =
        Encoding.ASCII.GetBytes("VB7PB2");
    private static readonly byte[] MagicV1 =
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
        writer.Write((uint)_entries.Count);
        foreach (var (name, value) in _entries)
        {
            var nameBytes = Encoding.UTF8.GetBytes(name);
            writer.Write((ushort)nameBytes.Length);
            writer.Write(nameBytes);
            writer.Write((ushort)((int)value.Kind |
                (value.IsArray ? 0x2000 : 0)));
            writer.Write((ushort)value.ElementKind);
            var typeBytes = value.TypeName is null
                ? Array.Empty<byte>()
                : Encoding.UTF8.GetBytes(value.TypeName);
            writer.Write((ushort)typeBytes.Length);
            writer.Write(typeBytes);
            WriteValue(writer, value);
        }
        writer.Flush();
        return stream.ToArray();
    }

    private static void WriteValue(BinaryWriter writer, FrxValue value)
    {
        if (value.IsArray)
        {
            var elements = value.Value as object?[] ??
                Array.Empty<object?>();
            writer.Write((uint)elements.Length);
            foreach (var element in elements)
                WriteValue(writer, new FrxValue(
                    value.ElementKind, element));
            return;
        }
        switch (value.Kind)
        {
            case AxVarType.Boolean:
                writer.Write((short)((bool)value.Value! ? -1 : 0));
                break;
            case AxVarType.Short:
                writer.Write(Convert.ToInt16(value.Value, CultureInfo.InvariantCulture));
                break;
            case AxVarType.Long or AxVarType.Int or AxVarType.Error:
                writer.Write(Convert.ToInt32(value.Value, CultureInfo.InvariantCulture));
                break;
            case AxVarType.UInt32 or AxVarType.UInt:
                writer.Write(unchecked((uint)Convert.ToInt32(value.Value, CultureInfo.InvariantCulture)));
                break;
            case AxVarType.UInt16:
                writer.Write(Convert.ToUInt16(value.Value, CultureInfo.InvariantCulture));
                break;
            case AxVarType.Byte:
                writer.Write(Convert.ToByte(value.Value, CultureInfo.InvariantCulture));
                break;
            case AxVarType.Single:
                writer.Write(Convert.ToSingle(value.Value, CultureInfo.InvariantCulture));
                break;
            case AxVarType.Double:
                writer.Write(Convert.ToDouble(value.Value, CultureInfo.InvariantCulture));
                break;
            case AxVarType.Date:
                writer.Write(((DateTime)value.Value!).ToOADate());
                break;
            case AxVarType.Currency:
                writer.Write((long)Math.Round(
                    Convert.ToDecimal(value.Value,
                        CultureInfo.InvariantCulture) * 10000m));
                break;
            case AxVarType.Decimal:
                foreach (var part in decimal.GetBits(
                             Convert.ToDecimal(value.Value,
                                 CultureInfo.InvariantCulture)))
                    writer.Write(part);
                break;
            case AxVarType.Int64:
                writer.Write(Convert.ToInt64(value.Value, CultureInfo.InvariantCulture));
                break;
            case AxVarType.UInt64:
                writer.Write(Convert.ToUInt64(value.Value, CultureInfo.InvariantCulture));
                break;
            case AxVarType.String:
            {
                var text = value.Value?.ToString() ?? "";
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
        if (bytes.Length < Magic.Length + 2)
            return null;
        var isV2 = bytes[..Magic.Length].SequenceEqual(Magic);
        var isV1 = bytes[..Magic.Length].SequenceEqual(MagicV1);
        if (!isV2 && !isV1) return null;
        try
        {
            var bag = new FrxPropertyBag();
            var pos = Magic.Length;
            var count = isV2
                ? (int)BitConverter.ToUInt32(bytes[pos..])
                : BitConverter.ToUInt16(bytes[pos..]);
            pos += isV2 ? 4 : 2;
            if (count < 0 || count > 1_000_000) return null;
            for (var i = 0; i < count; i++)
            {
                var nameLength = BitConverter.ToUInt16(bytes[pos..]);
                pos += 2;
                var name = Encoding.UTF8.GetString(
                    bytes.Slice(pos, nameLength));
                pos += nameLength;
                var rawKind = BitConverter.ToUInt16(bytes[pos..]);
                pos += 2;
                var isArray = (rawKind & 0x2000) != 0;
                var kind = (AxVarType)(rawKind & ~0x2000);
                var elementKind = AxVarType.Variant;
                string? typeName = null;
                if (isV2)
                {
                    elementKind = (AxVarType)BitConverter
                        .ToUInt16(bytes[pos..]);
                    pos += 2;
                    var typeLength = BitConverter
                        .ToUInt16(bytes[pos..]);
                    pos += 2;
                    if (typeLength > 0)
                    {
                        typeName = Encoding.UTF8.GetString(
                            bytes.Slice(pos, typeLength));
                        pos += typeLength;
                    }
                }
                bag._entries.Add((name, ReadValue(bytes, ref pos,
                    kind, isArray, elementKind, typeName)));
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
        ReadOnlySpan<byte> bytes, ref int pos, AxVarType kind,
        bool isArray = false,
        AxVarType elementKind = AxVarType.Variant,
        string? typeName = null)
    {
        if (isArray)
        {
            var count = (int)BitConverter.ToUInt32(bytes[pos..]);
            pos += 4;
            if (count < 0 || count > 10_000_000)
                throw new ArgumentOutOfRangeException(nameof(count));
            var elements = new object?[count];
            for (var i = 0; i < count; i++)
                elements[i] = ReadValue(bytes, ref pos,
                    elementKind).Value;
            return new FrxValue(kind, elements, typeName,
                IsArray: true, ElementKind: elementKind);
        }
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
                return new FrxValue(kind, l, typeName);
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
            case AxVarType.Decimal:
            {
                var bits = new int[4];
                for (var i = 0; i < 4; i++)
                {
                    bits[i] = BitConverter.ToInt32(bytes[pos..]);
                    pos += 4;
                }
                return FrxValue.OfDecimal(new decimal(bits));
            }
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
                return new FrxValue(kind, opaque, typeName);
            }
        }
    }

    // ---- .frm bridge ---------------------------------------------------

    /// <summary>Bag from a control's .frm properties: scalars typed
    /// by the type-library model when available (enum values keep
    /// their enum name, colors/dates/currency keep their kind),
    /// BeginProperty blocks (Font) as nested bags, Raw text kept
    /// verbatim, and .frx references resolved to opaque blobs when
    /// a resolver is supplied (picture/OleObjectBlob bytes survive
    /// the round trip instead of being dropped).</summary>
    public static FrxPropertyBag FromControl(
        FrmControl control, AxCoClass? coclass = null,
        Func<FrmValue.FrxReference, byte[]?>? frxResolver = null)
    {
        var bag = new FrxPropertyBag();
        foreach (var property in control.Properties)
        {
            if (property.IsBlock)
            {
                var blockControl = new FrmControl("", property.Name);
                foreach (var sub in property.SubProperties!)
                    blockControl.Properties.Add(sub);
                bag.Set(property.Name, FrxValue.OfBlock(
                    property.Name,
                    FromControl(blockControl, null, frxResolver)));
                continue;
            }
            if (property.Value is FrmValue.FrxReference reference)
            {
                if (frxResolver?.Invoke(reference) is { } blob)
                    bag.Set(property.Name, FrxValue.OfOpaque(blob,
                        property.Name));
                continue;
            }
            var model = coclass?.FindProperty(property.Name);
            var value = property.Value switch
            {
                FrmValue.String text => model?.Type.Kind ==
                        AxVarType.Date &&
                    DateTime.TryParse(text.Value,
                        CultureInfo.InvariantCulture,
                        DateTimeStyles.None, out var date)
                    ? FrxValue.OfDate(date)
                    : FrxValue.OfString(text.Value),
                FrmValue.Number number => NumberToFrx(number, model),
                FrmValue.Raw raw => new FrxValue(
                    AxVarType.String, raw.Text, "Raw"),
                _ => null,
            };
            if (value is not null) bag.Set(property.Name, value);
        }
        return bag;
    }

    private static FrxValue NumberToFrx(FrmValue.Number number,
        AxProperty? model)
    {
        var n = number.Value;
        if (model?.Type.EnumName is { } enumName)
            return FrxValue.OfEnum((int)n, enumName);
        return model?.Type.Kind switch
        {
            AxVarType.Boolean => FrxValue.OfBool(n != 0),
            AxVarType.Short => FrxValue.OfShort((short)n),
            AxVarType.Byte => FrxValue.OfByte((byte)n),
            AxVarType.UInt16 => new FrxValue(AxVarType.UInt16,
                (ushort)n),
            AxVarType.Single => FrxValue.OfSingle((float)n),
            AxVarType.Double => FrxValue.OfDouble(n),
            AxVarType.Currency => FrxValue.OfCurrency((decimal)n),
            AxVarType.Decimal => FrxValue.OfDecimal((decimal)n),
            AxVarType.Date => FrxValue.OfDate(
                DateTime.FromOADate(n)),
            AxVarType.Int64 => FrxValue.OfInt64((long)n),
            AxVarType.UInt32 when model!.Type.IsColor =>
                FrxValue.OfColor((int)n),
            AxVarType.UInt32 => FrxValue.OfUInt32(
                unchecked((uint)(int)n)),
            _ => n == Math.Truncate(n)
                ? FrxValue.OfLong((int)n)
                : FrxValue.OfDouble(n),
        };
    }

    /// <summary>Apply bag values back onto a control's property
    /// lines (existing lines keep their position; new ones
    /// append). BeginProperty blocks restore as blocks; dates,
    /// currency, decimal and enum values get their .frm text
    /// forms. Opaque blobs (picture/OleObjectBlob) and arrays
    /// have no text form and stay in the bag for the caller
    /// (LoadOcxBlob/SetOcxPicture) — never silently converted.</summary>
    public void ApplyToControl(FrmControl control)
    {
        foreach (var (name, value) in _entries)
        {
            if (value.IsArray) continue;
            if (value.Kind == AxVarType.Dispatch &&
                value.Value is byte[] blockBytes &&
                TryParse(blockBytes) is { } block)
            {
                var holder = new FrmControl("", name);
                block.ApplyToControl(holder);
                var existing = control.GetProperty(name);
                if (existing is not null)
                {
                    existing.Value = null;
                    existing.SubProperties = holder.Properties;
                }
                else
                {
                    control.Properties.Add(new FrmProperty(name)
                    {
                        SubProperties = holder.Properties,
                    });
                }
                continue;
            }
            FrmValue? frmValue = value.Kind switch
            {
                AxVarType.String when value.TypeName == "Raw" =>
                    new FrmValue.Raw((string)value.Value!),
                AxVarType.String =>
                    new FrmValue.String(value.Value?.ToString() ?? ""),
                AxVarType.Boolean =>
                    FrmValue.Number.OfBool(
                        Convert.ToBoolean(value.Value,
                            CultureInfo.InvariantCulture)),
                AxVarType.Short or AxVarType.Long or AxVarType.Int or
                AxVarType.Byte or AxVarType.UInt16 or AxVarType.Error
                or AxVarType.Int64 or AxVarType.UInt64 =>
                    FrmValue.Number.Of(
                        Convert.ToDouble(value.Value,
                            CultureInfo.InvariantCulture)),
                AxVarType.UInt32 or AxVarType.UInt =>
                    new FrmValue.Number(
                        Convert.ToInt32(value.Value,
                            CultureInfo.InvariantCulture),
                        "&H" + unchecked((uint)Convert.ToInt32(
                                value.Value,
                                CultureInfo.InvariantCulture))
                            .ToString("X8", CultureInfo.InvariantCulture) +
                        "&"),
                AxVarType.Single or AxVarType.Double =>
                    FrmValue.Number.Of(
                        Convert.ToDouble(value.Value,
                            CultureInfo.InvariantCulture)),
                AxVarType.Currency or AxVarType.Decimal =>
                    FrmValue.Number.Of(Convert.ToDouble(
                        Convert.ToDecimal(value.Value,
                            CultureInfo.InvariantCulture),
                        CultureInfo.InvariantCulture)),
                AxVarType.Date => new FrmValue.Raw(
                    "#" + ((DateTime)value.Value!).ToString(
                        "yyyy-MM-dd HH:mm:ss",
                        CultureInfo.InvariantCulture) + "#"),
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
