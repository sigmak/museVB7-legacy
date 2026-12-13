using System.Text;

namespace VB7.Compiler;

// ---------------------------------------------------------------------
// Source-file encoding + line-ending handling (2026-12-13).
//
// Legacy VB6 projects from Korean Windows are CP949 (ANSI) with CRLF;
// VB7-written files are UTF-8. The IDE status bar shows the current
// document's encoding and line endings (VS Code style), and saving
// preserves both — opening a CP949 .frm and pressing Save must not
// silently convert it to UTF-8, and a CRLF file must stay CRLF.
//
// Model: in-memory text is always normalized to "\n". A SourceFormat
// travels with each document; Decode detects it from the raw bytes,
// Encode re-applies it. Conversion is explicit (status-bar menus),
// never a side effect of saving.
//
// Detection order: BOMs first (UTF-8 / UTF-16 LE / UTF-16 BE), then
// strict UTF-8 validity, else CP949. Pure ASCII therefore reads as
// UTF-8, which is byte-identical either way. CP949 uses the embedded
// table in Cp949Table.cs (no Encoding.CodePages dependency).
// ---------------------------------------------------------------------

public enum SourceEncodingKind
{
    Utf8,
    Utf8Bom,
    Cp949,
    Utf16Le,
    Utf16Be,
}

public enum LineEndingKind
{
    Crlf,
    Lf,
}

/// <summary>How a source document is stored on disk.</summary>
public readonly record struct SourceFormat(
    SourceEncodingKind Encoding, LineEndingKind LineEnding)
{
    /// <summary>New VB7 files: UTF-8 (no BOM), CRLF like VB6/Windows
    /// source. Existing files keep whatever they were detected as.</summary>
    public static SourceFormat Default =>
        new(SourceEncodingKind.Utf8, LineEndingKind.Crlf);

    public string EncodingLabel => SourceText.EncodingLabel(Encoding);
    public string LineEndingLabel =>
        LineEnding == LineEndingKind.Crlf ? "CRLF" : "LF";
}

public static class SourceText
{
    private static readonly Encoding StrictUtf8 =
        new UTF8Encoding(false, throwOnInvalidBytes: true);
    private static readonly Encoding PlainUtf8 = new UTF8Encoding(false);

    public static string EncodingLabel(SourceEncodingKind kind) =>
        kind switch
        {
            SourceEncodingKind.Utf8 => "UTF-8",
            SourceEncodingKind.Utf8Bom => "UTF-8 BOM",
            SourceEncodingKind.Cp949 => "ANSI (CP949)",
            SourceEncodingKind.Utf16Le => "UTF-16 LE",
            SourceEncodingKind.Utf16Be => "UTF-16 BE",
            _ => kind.ToString(),
        };

    /// <summary>Decode raw file bytes. Returned text is normalized
    /// to "\n" line endings; the format records how to write it
    /// back byte-faithfully.</summary>
    public static (string Text, SourceFormat Format) Decode(byte[] bytes)
    {
        string text;
        SourceEncodingKind encoding;
        if (bytes.Length >= 3 &&
            bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
        {
            encoding = SourceEncodingKind.Utf8Bom;
            text = PlainUtf8.GetString(bytes, 3, bytes.Length - 3);
        }
        else if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
        {
            encoding = SourceEncodingKind.Utf16Le;
            text = Encoding.Unicode.GetString(bytes, 2, bytes.Length - 2);
        }
        else if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
        {
            encoding = SourceEncodingKind.Utf16Be;
            text = Encoding.BigEndianUnicode.GetString(
                bytes, 2, bytes.Length - 2);
        }
        else
        {
            try
            {
                text = StrictUtf8.GetString(bytes);
                encoding = SourceEncodingKind.Utf8;
            }
            catch (DecoderFallbackException)
            {
                text = Cp949Decode(bytes);
                encoding = SourceEncodingKind.Cp949;
            }
        }
        var lineEnding = DetectLineEnding(text);
        return (Normalize(text), new SourceFormat(encoding, lineEnding));
    }

    /// <summary>Encode "\n"-normalized text back to disk bytes in
    /// the given format (line endings re-applied). Characters CP949
    /// cannot represent become '?' — callers converting to CP949
    /// should check <see cref="UnmappableInCp949"/> first and ask,
    /// never lose text silently.</summary>
    public static byte[] Encode(string text, SourceFormat format)
    {
        var normalized = Normalize(text);
        var withEndings = format.LineEnding == LineEndingKind.Crlf
            ? normalized.Replace("\n", "\r\n")
            : normalized;
        return format.Encoding switch
        {
            SourceEncodingKind.Utf8 => PlainUtf8.GetBytes(withEndings),
            SourceEncodingKind.Utf8Bom => Concat(
                new byte[] { 0xEF, 0xBB, 0xBF },
                PlainUtf8.GetBytes(withEndings)),
            SourceEncodingKind.Utf16Le => Concat(
                new byte[] { 0xFF, 0xFE },
                Encoding.Unicode.GetBytes(withEndings)),
            SourceEncodingKind.Utf16Be => Concat(
                new byte[] { 0xFE, 0xFF },
                Encoding.BigEndianUnicode.GetBytes(withEndings)),
            _ => Cp949Encode(withEndings),
        };
    }

    public static (string Text, SourceFormat Format) ReadFile(string path) =>
        Decode(File.ReadAllBytes(path));

    public static void WriteFile(
        string path, string text, SourceFormat format) =>
        File.WriteAllBytes(path, Encode(text, format));

    /// <summary>Dominant line ending: CRLF wins ties (VB6 files are
    /// CRLF; a file with no line breaks at all defaults to CRLF).
    /// A mixed file is normalized to its dominant ending on save —
    /// the status bar shows that dominant ending.</summary>
    public static LineEndingKind DetectLineEnding(string text)
    {
        var crlf = 0;
        var lf = 0;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] != '\n') continue;
            if (i > 0 && text[i - 1] == '\r') crlf++;
            else lf++;
        }
        return lf > crlf ? LineEndingKind.Lf : LineEndingKind.Crlf;
    }

    public static string Normalize(string text) =>
        text.Replace("\r\n", "\n").Replace('\r', '\n');

    // ---- CP949 ---------------------------------------------------------

    /// <summary>Distinct characters in text that CP949 cannot
    /// represent (empty when conversion is lossless).</summary>
    public static IReadOnlyList<char> UnmappableInCp949(string text)
    {
        var map = Cp949EncodeMap.Value;
        var bad = new List<char>();
        foreach (var ch in text)
        {
            if (ch < 0x80) continue;
            if (!map.ContainsKey(ch) && !bad.Contains(ch))
                bad.Add(ch);
        }
        return bad;
    }

    private static string Cp949Decode(byte[] bytes)
    {
        var table = Cp949Table.Decode;
        var builder = new StringBuilder(bytes.Length);
        for (var i = 0; i < bytes.Length; i++)
        {
            var b = bytes[i];
            if (b < 0x80)
            {
                builder.Append((char)b);
                continue;
            }
            if (b >= 0x81 && b <= 0xFE && i + 1 < bytes.Length)
            {
                var code = table[(b - 0x81) * 256 + bytes[i + 1]];
                if (code != 0)
                {
                    builder.Append((char)code);
                    i++;
                    continue;
                }
            }
            builder.Append('\uFFFD');
        }
        return builder.ToString();
    }

    private static readonly Lazy<Dictionary<char, ushort>>
        Cp949EncodeMap = new(() =>
        {
            var table = Cp949Table.Decode;
            var map = new Dictionary<char, ushort>(table.Length / 2);
            for (var lead = 0x81; lead <= 0xFE; lead++)
            {
                for (var trail = 0; trail < 256; trail++)
                {
                    var code = table[(lead - 0x81) * 256 + trail];
                    // No duplicate characters exist in CP949, so
                    // first-wins never actually arbitrates.
                    if (code != 0)
                        map.TryAdd((char)code,
                            (ushort)((lead << 8) | trail));
                }
            }
            return map;
        });

    private static byte[] Cp949Encode(string text)
    {
        var map = Cp949EncodeMap.Value;
        var bytes = new List<byte>(text.Length);
        foreach (var ch in text)
        {
            if (ch < 0x80)
            {
                bytes.Add((byte)ch);
            }
            else if (map.TryGetValue(ch, out var pair))
            {
                bytes.Add((byte)(pair >> 8));
                bytes.Add((byte)pair);
            }
            else
            {
                bytes.Add((byte)'?');
            }
        }
        return bytes.ToArray();
    }

    private static byte[] Concat(byte[] head, byte[] body)
    {
        var result = new byte[head.Length + body.Length];
        head.CopyTo(result, 0);
        body.CopyTo(result, head.Length);
        return result;
    }
}
