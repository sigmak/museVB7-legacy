using System.Globalization;

namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// OCX property-page / verb read-back sync (2026-12-14 user feedback:
// property pages that change the live control but never reach the
// .frm/.frx are a half feature).
//
// After the control's own property pages (ISpecifyPropertyPages) or a
// verb (IOleObject::DoVerb — About, a custom designer) closes, the
// designer reads back every type-library property through IDispatch
// and syncs the changed values into the designer model, exactly like
// VB6/VS: simple values become .frm text lines, Font becomes a
// BeginProperty block, Picture/array/complex values and the
// OleObjectBlob (IPersistStream/IPersistPropertyBag state) become
// .frx blobs referenced from the .frm. The values then survive
// save/reopen and Make (WinFormsCodeGen applies .frm lines, the
// Font block, bag blobs and the OleObjectBlob at run time).
//
// This file is the pure planning half: given the model, a live-value
// getter and the existing .frx blob reader, it computes the exact
// model edits (changed only) with per-property isolation — one
// failing get is a diagnostic, never a lost sync. DesignerSession
// applies the plan as one undo step; DesignCanvas supplies the live
// getter from VbAxHost. Headless-tested with a fake property source.
// ---------------------------------------------------------------------

/// <summary>StdFont values read back from a live OCX Font property
/// (IFontDisp). The designer stores them as a BeginProperty block,
/// the VB6 .frm form.</summary>
public sealed record AxFontValue(
    string Name, double Size, bool Bold, bool Italic,
    bool Underline, bool Strikethrough, int Weight = 0,
    int Charset = 0);

/// <summary>What one planned model edit does.</summary>
public enum OcxSyncAction
{
    /// <summary>Set a scalar .frm line (Value + optional Comment).</summary>
    SetValue,
    /// <summary>Set a BeginProperty Font block (Font).</summary>
    SetFont,
    /// <summary>Store Blob in the .frx and reference it from the
    /// .frm line (Picture bytes, VB7 property-bag bytes for arrays,
    /// the OleObjectBlob).</summary>
    SetBlob,
    /// <summary>Live value is Empty/Null: remove the stored line
    /// (back to the control default).</summary>
    Remove,
}

/// <summary>One planned edit to a FrmControl property.</summary>
public sealed record OcxSyncEdit(
    string Name, OcxSyncAction Action,
    FrmValue? Value = null, string? Comment = null,
    AxFontValue? Font = null, byte[]? Blob = null);

/// <summary>Outcome of one read-back sync: what changed, what was
/// already in sync, what was skipped (with the reason), and
/// per-property diagnostics. Nothing is silently dropped.</summary>
public sealed record OcxSyncResult(
    IReadOnlyList<string> Changed,
    int Unchanged,
    IReadOnlyList<(string Name, string Reason)> Skipped,
    IReadOnlyList<string> Diagnostics,
    bool BlobChanged)
{
    public bool AnyChange => Changed.Count > 0;
}

public static class OcxPropertySync
{
    /// <summary>Plan the model edits that bring
    /// <paramref name="control"/> in sync with the live OCX.
    /// <paramref name="getter"/> reads one property from the live
    /// control (IDispatch get; may throw per property — isolated).
    /// Font-typed properties should return <see cref="AxFontValue"/>,
    /// Picture-typed ones the image bytes (byte[]), arrays an
    /// Array/object?[]; any other object (dispatch/unknown) is
    /// skipped with a diagnostic and covered by the blob.
    /// <paramref name="blobGetter"/> captures the persisted state
    /// (IPersistStream/IPersistPropertyBag); null result = the
    /// control has no persistence, existing blob left alone.
    /// <paramref name="existingBlob"/> resolves a stored .frx
    /// reference to its bytes for change comparison.</summary>
    public static (IReadOnlyList<OcxSyncEdit> Edits,
        OcxSyncResult Result) Plan(
        FrmControl control,
        AxTypeLibrary? library,
        AxCoClass coclass,
        Func<AxProperty, object?> getter,
        Func<byte[]?>? blobGetter = null,
        Func<FrmProperty, byte[]?>? existingBlob = null)
    {
        var edits = new List<OcxSyncEdit>();
        var changed = new List<string>();
        var skipped = new List<(string, string)>();
        var diagnostics = new List<string>();
        var unchanged = 0;

        foreach (var property in coclass.Props)
        {
            var name = property.Name;
            // Extender properties belong to the container; the
            // model already holds them (bounds/Visible/TabIndex).
            // Host-forward stock properties (BackColor/ForeColor/
            // MousePointer/Caption) DO read back: property pages
            // edit them on the control itself.
            if (AxExtender.IsHostOnly(name) ||
                AxExtender.IsPersistenceKey(name))
            {
                skipped.Add((name, "extender (container) property"));
                continue;
            }
            if (property.IsIndexed)
            {
                skipped.Add((name, "indexed property (code-only)"));
                continue;
            }
            if (!property.CanGet)
            {
                skipped.Add((name, "write-only property"));
                continue;
            }
            if (!property.CanPut && !property.CanPutRef)
            {
                skipped.Add((name, "read-only property"));
                continue;
            }

            object? live;
            try
            {
                live = getter(property);
            }
            catch (Exception ex)
            {
                // Per-property isolation: a failing get (the
                // control refuses at design time, a member the
                // model over-declares) never loses the rest.
                diagnostics.Add(
                    $"{control.Name}.{name}: read-back failed: " +
                    ex.Message.Split('\n')[0]);
                skipped.Add((name, "read-back failed"));
                continue;
            }

            var edit = Convert(control, library, property, live,
                existingBlob, out var skipReason);
            if (skipReason is not null)
            {
                skipped.Add((name, skipReason));
                continue;
            }
            if (edit is null)
            {
                unchanged++;
                continue;
            }
            edits.Add(edit);
            changed.Add(name);
        }

        // Persisted state (OleObjectBlob): complex OCX state that
        // has no property-line form (Spread sheet layout, grid
        // column state, ...). Captured after the property reads
        // so it reflects the same post-dialog state.
        var blobChanged = false;
        if (blobGetter is not null)
        {
            try
            {
                if (blobGetter() is { Length: > 0 } blob)
                {
                    var existing = control.GetProperty("OleObjectBlob");
                    var existingBytes = existing is not null
                        ? existingBlob?.Invoke(existing)
                        : null;
                    if (existingBytes is null ||
                        !existingBytes.AsSpan().SequenceEqual(blob))
                    {
                        edits.Add(new OcxSyncEdit("OleObjectBlob",
                            OcxSyncAction.SetBlob, Blob: blob));
                        changed.Add("OleObjectBlob");
                        blobChanged = true;
                    }
                    else unchanged++;
                }
                else
                {
                    skipped.Add(("OleObjectBlob",
                        "control has no IPersistStream/" +
                        "IPersistPropertyBag state"));
                }
            }
            catch (Exception ex)
            {
                diagnostics.Add(
                    $"{control.Name}.OleObjectBlob: capture " +
                    $"failed: {ex.Message.Split('\n')[0]}");
                skipped.Add(("OleObjectBlob", "capture failed"));
            }
        }

        return (edits, new OcxSyncResult(changed, unchanged,
            skipped, diagnostics, blobChanged));
    }

    /// <summary>Convert one live value to a planned edit, or null
    /// when the model already holds the same value.
    /// <paramref name="skipReason"/> set = value kind has no
    /// design-time storage form (covered by the blob).</summary>
    private static OcxSyncEdit? Convert(
        FrmControl control, AxTypeLibrary? library,
        AxProperty property, object? live,
        Func<FrmProperty, byte[]?>? existingBlob,
        out string? skipReason)
    {
        skipReason = null;
        var name = property.Name;
        var existing = control.GetProperty(name);

        if (live is null)
        {
            // Empty/Null read-back: back to default. Only an edit
            // when a value was stored.
            return existing is null
                ? null
                : new OcxSyncEdit(name, OcxSyncAction.Remove);
        }

        if (live is AxFontValue font)
        {
            if (existing is { IsBlock: true } &&
                FontEquals(existing, font))
                return null;
            return new OcxSyncEdit(name, OcxSyncAction.SetFont,
                Font: font);
        }

        if (live is byte[] bytes)
        {
            // Picture (or other opaque bytes): .frx blob.
            var existingBytes = existing is not null
                ? existingBlob?.Invoke(existing)
                : null;
            if (existingBytes is not null &&
                existingBytes.AsSpan().SequenceEqual(bytes))
                return null;
            return new OcxSyncEdit(name, OcxSyncAction.SetBlob,
                Blob: bytes);
        }

        if (live is Array array)
        {
            // SAFEARRAY property: VB7 property-bag blob (the
            // codegen applies bag entries as typed assignments).
            var bag = new FrxPropertyBag();
            bag.Set(name, ArrayToFrx(property, array));
            var blob = bag.ToBytes();
            var existingBytes = existing is not null
                ? existingBlob?.Invoke(existing)
                : null;
            if (existingBytes is not null &&
                existingBytes.AsSpan().SequenceEqual(blob))
                return null;
            return new OcxSyncEdit(name, OcxSyncAction.SetBlob,
                Blob: blob);
        }

        var (value, comment) = ScalarToFrm(library, property, live);
        if (value is null)
        {
            skipReason =
                $"object value ({live.GetType().Name}) has no " +
                ".frm form; persisted via OleObjectBlob";
            return null;
        }
        if (existing is { IsBlock: false } &&
            FrmValuesEqual(existing.Value, value))
            return null;
        return new OcxSyncEdit(name, OcxSyncAction.SetValue,
            value, comment);
    }

    private static (FrmValue? Value, string? Comment) ScalarToFrm(
        AxTypeLibrary? library, AxProperty property, object live)
    {
        switch (live)
        {
            case bool flag:
                return (FrmValue.Number.OfBool(flag),
                    flag ? "True" : "False");
            case string text:
                return (new FrmValue.String(text), null);
            case DateTime date:
                // VB6 .frm date form; the bag bridge reads the
                // same shape back.
                return (new FrmValue.Raw("#" + date.ToString(
                    "yyyy-MM-dd HH:mm:ss",
                    CultureInfo.InvariantCulture) + "#"), null);
            case float single:
                return (FrmValue.Number.Of(single), null);
            case double dbl:
                return (FrmValue.Number.Of(dbl), null);
            case decimal dec:
                // Exact source text; Value is the double the
                // rest of the pipeline carries.
                return (new FrmValue.Number((double)dec,
                    dec.ToString(CultureInfo.InvariantCulture)),
                    null);
            case sbyte or byte or short or ushort or int or uint
                or long or ulong:
            {
                var number = System.Convert.ToInt64(live,
                    CultureInfo.InvariantCulture);
                if (property.Type.IsColor)
                    return (new FrmValue.Number(
                        unchecked((int)number),
                        "&H" + unchecked((uint)number).ToString(
                            "X8", CultureInfo.InvariantCulture) +
                        "&"), null);
                string? comment = null;
                if (library?.FindEnum(property.Type.EnumName)
                        is { } enumDef)
                    comment = enumDef.MemberList
                        .FirstOrDefault(m => m.Value == number)
                        ?.Name;
                return (FrmValue.Number.Of(number), comment);
            }
            default:
                return (null, null);
        }
    }

    private static FrxValue ArrayToFrx(AxProperty property,
        Array array)
    {
        var elements = new object?[array.Length];
        for (var i = 0; i < array.Length; i++)
            elements[i] = array.GetValue(i);
        var elementKind = property.Type.ElementType?.Kind ??
            (elements.FirstOrDefault(e => e is not null) switch
            {
                string => AxVarType.String,
                bool => AxVarType.Boolean,
                double or float => AxVarType.Double,
                _ => AxVarType.Long,
            });
        // Normalize element boxes to the element kind so the bag
        // writer's conversions cannot throw on a mixed SAFEARRAY.
        for (var i = 0; i < elements.Length; i++)
        {
            if (elements[i] is null) continue;
            try
            {
                elements[i] = elementKind switch
                {
                    AxVarType.String => elements[i]!.ToString(),
                    AxVarType.Boolean => System.Convert.ToBoolean(
                        elements[i], CultureInfo.InvariantCulture),
                    AxVarType.Double or AxVarType.Single =>
                        System.Convert.ToDouble(elements[i],
                            CultureInfo.InvariantCulture),
                    AxVarType.Short => System.Convert.ToInt16(
                        elements[i], CultureInfo.InvariantCulture),
                    _ => System.Convert.ToInt32(elements[i],
                        CultureInfo.InvariantCulture),
                };
            }
            catch (Exception ex) when (ex is FormatException or
                                           OverflowException or
                                           InvalidCastException)
            {
                elements[i] = 0;
            }
        }
        return FrxValue.OfArray(elementKind, elements);
    }

    private static bool FontEquals(FrmProperty block, AxFontValue font)
    {
        var name = block.GetSubString("Name") ?? "";
        var size = block.GetSubNumber("Size") ?? 0;
        var bold = (block.GetSubNumber("Bold") ??
                    ((block.GetSubNumber("Weight") ?? 400) >= 700
                        ? -1 : 0)) != 0;
        var italic = (block.GetSubNumber("Italic") ?? 0) != 0;
        var underline = (block.GetSubNumber("Underline") ?? 0) != 0;
        var strike = (block.GetSubNumber("Strikethrough") ?? 0) != 0;
        return name.Equals(font.Name,
                   StringComparison.OrdinalIgnoreCase) &&
               Math.Abs(size - font.Size) < 0.001 &&
               bold == font.Bold && italic == font.Italic &&
               underline == font.Underline &&
               strike == font.Strikethrough;
    }

    /// <summary>VB7 property-bag bytes from IPersistPropertyBag
    /// (name, VARIANT) pairs — the OleObjectBlob form for
    /// controls with property-bag persistence only. Codegen
    /// applies bag entries as typed assignments, so the state
    /// round-trips through Make; the designer applies them on
    /// reopen. Object/array values keep their bag forms;
    /// unrepresentable objects are named in
    /// <paramref name="diagnostics"/>, never silently dropped.</summary>
    public static byte[] BagBytesFromEntries(
        IEnumerable<(string Name, object? Value)> entries,
        List<string>? diagnostics = null)
    {
        var bag = new FrxPropertyBag();
        foreach (var (name, value) in entries)
        {
            switch (value)
            {
                case null:
                    bag.Set(name, FrxValue.OfEmpty());
                    break;
                case bool flag:
                    bag.Set(name, FrxValue.OfBool(flag));
                    break;
                case string text:
                    bag.Set(name, FrxValue.OfString(text));
                    break;
                case DateTime date:
                    bag.Set(name, FrxValue.OfDate(date));
                    break;
                case float single:
                    bag.Set(name, FrxValue.OfSingle(single));
                    break;
                case double dbl:
                    bag.Set(name, FrxValue.OfDouble(dbl));
                    break;
                case decimal dec:
                    bag.Set(name, FrxValue.OfDecimal(dec));
                    break;
                case byte[] bytes:
                    bag.Set(name, FrxValue.OfOpaque(bytes, name));
                    break;
                case Array array:
                    bag.Set(name, ArrayToFrx(
                        new AxProperty(name, 0, AxType.Variant),
                        array));
                    break;
                case sbyte or byte or short or ushort or int
                    or uint or long or ulong:
                    bag.Set(name, FrxValue.OfLong(
                        System.Convert.ToInt32(value,
                            CultureInfo.InvariantCulture)));
                    break;
                default:
                    diagnostics?.Add(
                        $"{name}: object value " +
                        $"({value.GetType().Name}) cannot be " +
                        "stored in the property bag");
                    break;
            }
        }
        return bag.ToBytes();
    }

    /// <summary>Semantic .frm value equality: numbers by value
    /// (3000 vs 3000.0 vs &amp;HBB8&amp; are the same stored
    /// value), strings ordinal, raw text trimmed.</summary>
    public static bool FrmValuesEqual(FrmValue? a, FrmValue? b)
    {
        return (a, b) switch
        {
            (null, null) => true,
            (FrmValue.Number x, FrmValue.Number y) =>
                x.Value.Equals(y.Value),
            (FrmValue.String x, FrmValue.String y) =>
                x.Value == y.Value,
            (FrmValue.Raw x, FrmValue.Raw y) =>
                x.Text.Trim().Equals(y.Text.Trim(),
                    StringComparison.OrdinalIgnoreCase),
            (FrmValue.FrxReference x, FrmValue.FrxReference y) =>
                x.File.Equals(y.File,
                    StringComparison.OrdinalIgnoreCase) &&
                x.Offset.Equals(y.Offset,
                    StringComparison.OrdinalIgnoreCase),
            _ => false,
        };
    }
}
