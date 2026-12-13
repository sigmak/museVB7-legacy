using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace VB7.Compiler;

// --------------------------------------------------------------------
// Win32 VERSIONINFO + icon resource stamping for the produced exe
// (and dll). Icon stamping (2026-12-13) reuses the same tree
// rebuild: RT_ICON entries + one RT_GROUP_ICON replace any existing
// icon while version/manifest resources are preserved.
//
// Why this exists: the framework-mode exe is a copy of the generic
// .NET apphost template, which has no resource directory at all, and
// Roslyn's Emit does not synthesize a version resource from assembly
// attributes either — so Explorer's file-properties sheet for
// Project1.exe (the file the user right-clicks) showed none of the
// version information entered in Project Properties. The SDK
// publish path (single-file/self-contained) does stamp the apphost,
// but with InternalName/OriginalFilename = "<name>.dll".
//
// Approach: a small managed rcedit. Build a VS_VERSIONINFO blob from
// the project VersionInfo, rebuild the PE resource tree preserving
// every existing non-version resource (manifest, icons, ...), and
// either overwrite the existing .rsrc section in place when the new
// tree fits (publish output; the single-file bundle overlay after
// the sections is never moved) or append a new .rsrc section at EOF
// (framework apphost, which has header room for one more section
// header). Appending after a single-file bundle is safe: the bundle
// header offset is embedded in the host and does not move. This
// keeps framework Make SDK-free and fast — no publish step, no
// external rcedit binary.
//
// An Authenticode signature, if present, is removed (stamping
// invalidates it anyway); VB7-produced exes are unsigned.
// --------------------------------------------------------------------

/// <summary>Version information read back from a PE file's
/// RT_VERSION resource (Explorer file-properties data).</summary>
public sealed record PeVersionInfo(
    IReadOnlyDictionary<string, string> Strings,
    string FixedFileVersion,
    string FixedProductVersion,
    IReadOnlyList<int> ResourceTypes,
    IReadOnlyList<string> Sections,
    uint EntryPointRva,
    ushort Subsystem);

/// <summary>Icon resources read back from a PE file (the exe icon
/// Explorer/taskbar show). Sizes come from the RT_GROUP_ICON
/// directory; ImageCount is the number of RT_ICON entries.</summary>
public sealed record PeIconInfo(
    IReadOnlyList<string> Sizes,
    int ImageCount,
    IReadOnlyList<int> ResourceTypes,
    IReadOnlyList<string> Sections,
    uint EntryPointRva,
    ushort Subsystem);

public static class PeVersionResource
{
    private const int RtBitmap = 2;
    private const int RtIcon = 3;
    private const int RtGroupIcon = 14;
    private const int RtVersion = 16;

    /// <summary>Return a copy of <paramref name="pe"/> whose
    /// VERSIONINFO resource carries <paramref name="version"/>
    /// and, when <paramref name="icon"/> (.ico bytes) is given,
    /// whose RT_ICON/RT_GROUP_ICON resources carry that icon
    /// (replacing any existing icon, e.g. the SDK publish
    /// default). <paramref name="fileName"/> is the final exe/dll
    /// file name (InternalName/OriginalFilename — for Make this
    /// is the ExeName the IDE renames to, not necessarily the
    /// name vb7c writes). Other resources (manifest, …) are
    /// preserved.</summary>
    public static byte[] Stamp(byte[] pe, VersionInfo version,
        string fileName, string assemblyName, byte[]? icon = null)
    {
        var image = PeImage.Parse(pe);
        var entries = image.ReadResources()
            .Where(e => e.TypeId != RtVersion &&
                        (icon is null ||
                         e.TypeId is not (RtIcon or RtGroupIcon)))
            .ToList();
        entries.Add(new ResourceEntry(
            TypeName: null, TypeId: RtVersion,
            Name: null, Id: 1, Lang: 0, CodePage: 0,
            Data: BuildVersionBlob(version, fileName, assemblyName)));
        if (icon is not null)
        {
            var ico = IcoFile.Parse(icon, "exe icon");
            for (var i = 0; i < ico.Entries.Count; i++)
                entries.Add(new ResourceEntry(
                    TypeName: null, TypeId: RtIcon,
                    Name: null, Id: i + 1, Lang: 0, CodePage: 0,
                    Data: ico.Entries[i].Data));
            entries.Add(new ResourceEntry(
                TypeName: null, TypeId: RtGroupIcon,
                Name: null, Id: 1, Lang: 0, CodePage: 0,
                Data: ico.GroupIconData()));
        }

        var bytes = image.WithoutCertificateTable(pe);
        var treeLength = ResourceTree.Length(entries,
            referenceExisting: false);

        // In place when the existing resource section holds nothing
        // but the resource tree and the new tree fits its raw size:
        // file length and any appended bundle overlay stay put.
        var existing = image.ResourceSection;
        if (existing is not null &&
            image.ResourceDirectoryRva == existing.VirtualAddress &&
            existing.VirtualSize <= image.ResourceDirectorySize &&
            treeLength <= existing.RawSize)
        {
            var blob = ResourceTree.Build(entries, existing.VirtualAddress,
                referenceExisting: false);
            Array.Clear(bytes, (int)existing.RawPointer,
                (int)existing.RawSize);
            blob.CopyTo(bytes, (int)existing.RawPointer);
            image.WriteSectionVirtualSize(bytes, existing, (uint)blob.Length);
            image.WriteResourceDirectory(bytes,
                existing.VirtualAddress, (uint)blob.Length);
        }
        else
        {
            // Append path: existing resource data stays where it
            // is (data entries keep pointing at its RVA); only the
            // directory tree + new version/icon blobs are written.
            // Materializing everything would duplicate a publish
            // exe's whole .rsrc (1.3 MB in self-contained output).
            bytes = image.AppendResourceSection(bytes, entries,
                ResourceTree.Length(entries, referenceExisting: true));
        }
        image.ClearSecurityDirectory(bytes);
        image.WriteChecksum(bytes);
        return bytes;
    }

    /// <summary>Stamp a PE file on disk in place.</summary>
    public static void StampFile(string path, VersionInfo version,
        string fileName, string assemblyName, byte[]? icon = null) =>
        File.WriteAllBytes(path,
            Stamp(File.ReadAllBytes(path), version, fileName,
                assemblyName, icon));

    /// <summary>Read the icon resources back, or null when the PE
    /// has no RT_GROUP_ICON. Used by the checks to verify the
    /// stamped exe icon headlessly (Explorer/taskbar rendering
    /// itself needs Windows).</summary>
    public static PeIconInfo? TryReadIcon(byte[] pe)
    {
        PeImage image;
        List<ResourceEntry> entries;
        try
        {
            image = PeImage.Parse(pe);
            entries = image.ReadResources();
        }
        catch (CompileException)
        {
            return null;
        }
        var group = entries.FirstOrDefault(e => e.TypeId == RtGroupIcon);
        if (group is null) return null;
        var sizes = new List<string>();
        if (group.Data.Length >= 6)
        {
            var count = BitConverter.ToUInt16(group.Data, 4);
            for (var i = 0; i < count &&
                 6 + i * 14 + 2 <= group.Data.Length; i++)
            {
                var o = 6 + i * 14;
                var w = group.Data[o] == 0 ? 256 : group.Data[o];
                var h = group.Data[o + 1] == 0 ? 256 : group.Data[o + 1];
                sizes.Add($"{w}x{h}");
            }
        }
        return new PeIconInfo(
            sizes,
            entries.Count(e => e.TypeId == RtIcon),
            entries.Select(e => e.TypeId).Distinct().OrderBy(t => t).ToList(),
            image.Sections.Select(s => s.Name).ToList(),
            image.EntryPointRva, image.Subsystem);
    }

    /// <summary>Reconstruct an .ico file from the PE's
    /// RT_GROUP_ICON + RT_ICON resources (the OCX toolbox icon),
    /// or null when the PE has no icon resources. The first icon
    /// group wins; a group-less set of RT_ICON entries is wrapped
    /// with sizes read from the image data itself.</summary>
    public static byte[]? TryExtractIconIco(byte[] pe)
    {
        List<ResourceEntry> entries;
        try
        {
            entries = PeImage.Parse(pe).ReadResources();
        }
        catch (CompileException)
        {
            return null;
        }
        var icons = entries.Where(e => e.TypeId == RtIcon).ToList();
        if (icons.Count == 0) return null;
        var group = entries.FirstOrDefault(
            e => e.TypeId == RtGroupIcon);

        // (width, height, colorCount, planes, bitCount, image)
        var images = new List<(byte, byte, byte, ushort, ushort,
            byte[])>();
        if (group is not null && group.Data.Length >= 6)
        {
            var count = BitConverter.ToUInt16(group.Data, 4);
            for (var i = 0; i < count; i++)
            {
                var o = 6 + i * 14;
                if (o + 14 > group.Data.Length) break;
                var id = BitConverter.ToUInt16(group.Data, o + 12);
                var icon = icons.FirstOrDefault(e => e.Id == id);
                if (icon is null) continue;
                images.Add((group.Data[o], group.Data[o + 1],
                    group.Data[o + 2],
                    BitConverter.ToUInt16(group.Data, o + 4),
                    BitConverter.ToUInt16(group.Data, o + 6),
                    icon.Data));
            }
        }
        if (images.Count == 0)
        {
            foreach (var icon in icons)
            {
                var (width, height, bitCount) =
                    IconImageSize(icon.Data);
                images.Add(((byte)(width >= 256 ? 0 : width),
                    (byte)(height >= 256 ? 0 : height), 0, 1,
                    (ushort)bitCount, icon.Data));
            }
        }
        if (images.Count == 0) return null;

        using var stream = new MemoryStream();
        void U16(int v) =>
            stream.Write(BitConverter.GetBytes((ushort)v));
        void U32(uint v) => stream.Write(BitConverter.GetBytes(v));
        U16(0); U16(1); U16(images.Count);
        var offset = 6 + images.Count * 16;
        foreach (var (width, height, colors, planes, bitCount,
                     data) in images)
        {
            stream.WriteByte(width);
            stream.WriteByte(height);
            stream.WriteByte(colors);
            stream.WriteByte(0);
            U16(planes);
            U16(bitCount);
            U32((uint)data.Length);
            U32((uint)offset);
            offset += data.Length;
        }
        foreach (var image in images) stream.Write(image.Item6);
        return stream.ToArray();
    }

    /// <summary>Width/height/bit depth of one RT_ICON image (PNG
    /// IHDR or BMP/DIB header; DIB height counts the mask too).</summary>
    private static (int Width, int Height, int BitCount)
        IconImageSize(byte[] data)
    {
        if (data.Length >= 24 && data[0] == 0x89 &&
            data[1] == (byte)'P')
        {
            static int Be32(byte[] b, int o) =>
                b[o] << 24 | b[o + 1] << 16 | b[o + 2] << 8 | b[o + 3];
            return (Be32(data, 16), Be32(data, 20),
                data[24] * (data[25] switch
                {
                    2 => 3, 6 => 4, 4 => 2, _ => 1,
                }));
        }
        if (data.Length >= 16)
            return (BitConverter.ToInt32(data, 4),
                BitConverter.ToInt32(data, 8) / 2,
                BitConverter.ToUInt16(data, 14));
        return (16, 16, 32);
    }

    /// <summary>Extract the RT_BITMAP closest to toolbox size
    /// (16x16) as a .bmp file (BITMAPFILEHEADER prepended to the
    /// stored DIB), or null when the PE has no bitmap resources.
    /// Many OCXs carry their toolbox bitmap this way.</summary>
    public static byte[]? TryExtractBitmapBmp(byte[] pe)
    {
        List<ResourceEntry> entries;
        try
        {
            entries = PeImage.Parse(pe).ReadResources();
        }
        catch (CompileException)
        {
            return null;
        }
        ResourceEntry? best = null;
        var bestScore = int.MaxValue;
        foreach (var entry in entries.Where(
                     e => e.TypeId == RtBitmap))
        {
            if (entry.Data.Length < 40) continue;
            var width = Math.Abs(BitConverter.ToInt32(entry.Data, 4));
            var height = Math.Abs(BitConverter.ToInt32(entry.Data, 8));
            var score = Math.Abs(width - 16) + Math.Abs(height - 16);
            if (score < bestScore)
            {
                bestScore = score;
                best = entry;
            }
        }
        if (best is null) return null;
        var dib = best.Data;
        var headerSize = BitConverter.ToInt32(dib, 0);
        var bitCount = BitConverter.ToUInt16(dib, 14);
        var compression = BitConverter.ToInt32(dib, 16);
        var colorsUsed = BitConverter.ToInt32(dib, 32);
        var colorEntries = colorsUsed > 0 ? colorsUsed
            : bitCount <= 8 ? 1 << bitCount : 0;
        var pixelOffset = 14 + headerSize + colorEntries * 4 +
                          (compression == 3 ? 12 : 0); // BI_BITFIELDS
        using var stream = new MemoryStream();
        stream.WriteByte((byte)'B');
        stream.WriteByte((byte)'M');
        stream.Write(BitConverter.GetBytes(14 + dib.Length));
        stream.Write(BitConverter.GetBytes(0));
        stream.Write(BitConverter.GetBytes(pixelOffset));
        stream.Write(dib);
        return stream.ToArray();
    }

    /// <summary>Read the VERSIONINFO resource back, or null when the
    /// PE has none. Used by the checks to verify stamped output
    /// headlessly (the Explorer sheet itself needs Windows).</summary>
    public static PeVersionInfo? TryRead(byte[] pe)
    {
        PeImage image;
        List<ResourceEntry> entries;
        try
        {
            image = PeImage.Parse(pe);
            entries = image.ReadResources();
        }
        catch (CompileException)
        {
            return null;
        }
        var versionEntry = entries.FirstOrDefault(e => e.TypeId == RtVersion);
        if (versionEntry is null) return null;

        var strings = new Dictionary<string, string>(
            StringComparer.OrdinalIgnoreCase);
        ParseVersionNode(versionEntry.Data, 0, versionEntry.Data.Length,
            parentKey: null, strings);
        var (fixedFile, fixedProduct) = ReadFixedVersions(versionEntry.Data);
        return new PeVersionInfo(
            strings, fixedFile, fixedProduct,
            entries.Select(e => e.TypeId).Distinct().OrderBy(t => t).ToList(),
            image.Sections.Select(s => s.Name).ToList(),
            image.EntryPointRva, image.Subsystem);
    }

    // ---- VS_VERSIONINFO blob -------------------------------------------

    internal static byte[] BuildVersionBlob(VersionInfo version,
        string fileName, string assemblyName)
    {
        var product = ParseNumericVersion(version.EffectiveProductVersion)
                      ?? (version.Major, version.Minor, version.Revision, 0);
        var fixedInfo = new byte[52];
        void Dword(int index, uint value) =>
            BitConverter.GetBytes(value).CopyTo(fixedInfo, index * 4);
        Dword(0, 0xFEEF04BD);                       // dwSignature
        Dword(1, 0x00010000);                       // dwStrucVersion
        Dword(2, VersionMs(version.Major, version.Minor));
        Dword(3, VersionLs(version.Revision, 0));
        Dword(4, VersionMs(product.Item1, product.Item2));
        Dword(5, VersionLs(product.Item3, product.Item4));
        Dword(6, 0x3F);                             // dwFileFlagsMask
        Dword(7, 0);                                // dwFileFlags
        Dword(8, 0x00040004);                       // dwFileOS: NT/Win32
        Dword(9, fileName.EndsWith(".dll",
            StringComparison.OrdinalIgnoreCase) ? 2u : 1u); // dwFileType
        Dword(10, 0);                               // dwFileSubtype
        Dword(11, 0);                               // dwFileDateMS
        Dword(12, 0);                               // dwFileDateLS

        var strings = new List<(string Key, string Value)>
        {
            ("Comments", version.Comments ?? ""),
            ("CompanyName", version.Company ?? ""),
            ("FileDescription",
                version.FileDescription ?? version.ProductName ?? assemblyName),
            ("FileVersion", version.FourPartVersion),
            ("InternalName", fileName),
            ("LegalCopyright", version.Copyright ?? ""),
            ("LegalTrademarks", version.Trademark ?? ""),
            ("OriginalFilename", fileName),
            ("ProductName", version.ProductName ?? assemblyName),
            ("ProductVersion", version.EffectiveProductVersion),
        };
        var stringTable = Node("000004b0", type: 1, value: null,
            valueLength: 0,
            strings.Where(s => s.Value.Length > 0)
                .Select(s => Node(s.Key, type: 1,
                    value: Encoding.Unicode.GetBytes(s.Value + "\0"),
                    valueLength: s.Value.Length + 1))
                .ToArray());
        var stringFileInfo = Node("StringFileInfo", type: 1, value: null,
            valueLength: 0, stringTable);
        // Translation: language-neutral (0x0000), Unicode (0x04B0),
        // matching the 000004b0 string table above.
        var translation = Node("Translation", type: 0,
            value: new byte[] { 0x00, 0x00, 0xB0, 0x04 }, valueLength: 4);
        var varFileInfo = Node("VarFileInfo", type: 1, value: null,
            valueLength: 0, translation);
        return Node("VS_VERSION_INFO", type: 0, value: fixedInfo,
            valueLength: fixedInfo.Length, stringFileInfo, varFileInfo);
    }

    private static uint VersionMs(int major, int minor) =>
        ((uint)(major & 0xFFFF) << 16) | (uint)(minor & 0xFFFF);

    private static uint VersionLs(int build, int revision) =>
        ((uint)(build & 0xFFFF) << 16) | (uint)(revision & 0xFFFF);

    /// <summary>Leading numeric parts of "2.3.4-beta" etc., for the
    /// fixed product version. Null when nothing numeric leads.</summary>
    private static (int, int, int, int)? ParseNumericVersion(string text)
    {
        var parts = text.Split('.');
        var numbers = new int[4];
        var any = false;
        for (var i = 0; i < Math.Min(parts.Length, 4); i++)
        {
            var digits = new string(parts[i].Trim()
                .TakeWhile(char.IsDigit).ToArray());
            if (digits.Length == 0 || !int.TryParse(digits, out var value))
                break;
            numbers[i] = value;
            any = true;
        }
        return any ? (numbers[0], numbers[1], numbers[2], numbers[3]) : null;
    }

    /// <summary>One VERSIONINFO node: length/value-length/type,
    /// UTF-16 key, DWORD padding, value, padding, children.</summary>
    private static byte[] Node(string key, ushort type, byte[]? value,
        int valueLength, params byte[][] children)
    {
        using var stream = new MemoryStream();
        void U16(int v) => stream.Write(BitConverter.GetBytes((ushort)v));
        void Pad4()
        {
            while (stream.Length % 4 != 0) stream.WriteByte(0);
        }
        U16(0); // wLength, patched below
        U16(valueLength);
        U16(type);
        var keyBytes = Encoding.Unicode.GetBytes(key + "\0");
        stream.Write(keyBytes, 0, keyBytes.Length);
        Pad4();
        if (value is not null) stream.Write(value, 0, value.Length);
        foreach (var child in children)
        {
            Pad4();
            stream.Write(child, 0, child.Length);
        }
        var bytes = stream.ToArray();
        BitConverter.GetBytes((ushort)bytes.Length).CopyTo(bytes, 0);
        return bytes;
    }

    private static void ParseVersionNode(byte[] data, int offset, int end,
        string? parentKey, Dictionary<string, string> strings)
    {
        if (offset + 6 > end) return;
        var length = BitConverter.ToUInt16(data, offset);
        var valueLength = BitConverter.ToUInt16(data, offset + 2);
        var nodeEnd = Math.Min(end, offset + length);
        var keyStart = offset + 6;
        var keyEnd = keyStart;
        while (keyEnd + 1 < nodeEnd &&
               BitConverter.ToUInt16(data, keyEnd) != 0)
            keyEnd += 2;
        var key = Encoding.Unicode.GetString(
            data, keyStart, Math.Max(0, keyEnd - keyStart));
        var valueStart = Align4(keyEnd + 2);
        // String values are counted in WCHARs; the root fixed info
        // and Var values in bytes; containers have no value.
        var valueBytes = key == "VS_VERSION_INFO" || key == "Translation"
            ? valueLength
            : valueLength * 2;
        if (parentKey is not null && valueLength > 0 &&
            key != "Translation" && valueStart + valueBytes <= nodeEnd)
        {
            strings[key] = Encoding.Unicode
                .GetString(data, valueStart, valueBytes)
                .TrimEnd('\0');
        }
        var child = Align4(valueStart + valueBytes);
        while (child + 6 <= nodeEnd)
        {
            var childLength = BitConverter.ToUInt16(data, child);
            if (childLength < 6) break;
            ParseVersionNode(data, child, nodeEnd, key, strings);
            child += Align4(childLength);
        }
    }

    private static (string File, string Product) ReadFixedVersions(byte[] data)
    {
        for (var i = 0; i + 52 <= data.Length; i += 4)
        {
            if (BitConverter.ToUInt32(data, i) != 0xFEEF04BD) continue;
            string Format(int msIndex, int lsIndex)
            {
                var ms = BitConverter.ToUInt32(data, i + msIndex * 4);
                var ls = BitConverter.ToUInt32(data, i + lsIndex * 4);
                return $"{ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}";
            }
            return (Format(2, 3), Format(4, 5));
        }
        return ("", "");
    }

    private static int Align4(int value) => (value + 3) & ~3;

    // ---- resource tree ---------------------------------------------------

    internal sealed record ResourceEntry(
        string? TypeName, int TypeId, string? Name, int Id,
        int Lang, uint CodePage, byte[] Data,
        // RVA of the data in the source PE (0 for new entries).
        // The append path references existing data in place
        // instead of copying it into the new section.
        uint ExistingRva = 0);

    private static class ResourceTree
    {
        // Layout: directories (root, per-type, per-id), data
        // entries, name strings, then the data blobs (DWORD-aligned).
        // Length does not depend on the section VA, so placement can
        // be decided before building.

        private sealed record Group(
            string? TypeName, int TypeId,
            List<(string? Name, int Id, List<ResourceEntry> Leaves)> Ids);

        private static List<Group> GroupEntries(
            IReadOnlyList<ResourceEntry> entries) =>
            entries
                .GroupBy(e => (e.TypeName, e.TypeId))
                .OrderBy(g => g.Key.TypeName is null ? 1 : 0)
                .ThenBy(g => g.Key.TypeName, StringComparer.Ordinal)
                .ThenBy(g => g.Key.TypeId)
                .Select(g => new Group(g.Key.TypeName, g.Key.TypeId,
                    g.GroupBy(e => (e.Name, e.Id))
                        .OrderBy(h => h.Key.Name is null ? 1 : 0)
                        .ThenBy(h => h.Key.Name, StringComparer.Ordinal)
                        .ThenBy(h => h.Key.Id)
                        .Select(h => (h.Key.Name, h.Key.Id,
                            h.OrderBy(e => e.Lang).ToList()))
                        .ToList()))
                .ToList();

        public static int Length(IReadOnlyList<ResourceEntry> entries,
            bool referenceExisting) =>
            Layout(entries, referenceExisting).TotalLength;

        public static byte[] Build(IReadOnlyList<ResourceEntry> entries,
            uint sectionVirtualAddress, bool referenceExisting)
        {
            var layout = Layout(entries, referenceExisting);
            var bytes = new byte[layout.TotalLength];
            void U16(int offset, int value) =>
                BitConverter.GetBytes((ushort)value).CopyTo(bytes, offset);
            void U32(int offset, uint value) =>
                BitConverter.GetBytes(value).CopyTo(bytes, offset);

            void Directory(int offset, List<(uint NameField, uint Target)> rows)
            {
                var named = rows.Count(r => (r.NameField & 0x80000000) != 0);
                U16(offset + 12, named);
                U16(offset + 14, rows.Count - named);
                for (var i = 0; i < rows.Count; i++)
                {
                    U32(offset + 16 + i * 8, rows[i].NameField);
                    U32(offset + 16 + i * 8 + 4, rows[i].Target);
                }
            }

            uint NameField(string? name, int id) => name is null
                ? (uint)id
                : 0x80000000u | (uint)layout.NameOffsets[name];

            var groups = layout.Groups;
            Directory(0, groups.Select((g, i) => (
                NameField(g.TypeName, g.TypeId),
                0x80000000u | (uint)layout.TypeDirOffsets[i])).ToList());
            for (var i = 0; i < groups.Count; i++)
            {
                Directory(layout.TypeDirOffsets[i],
                    groups[i].Ids.Select((idGroup, j) => (
                        NameField(idGroup.Name, idGroup.Id),
                        0x80000000u |
                        (uint)layout.IdDirOffsets[(i, j)])).ToList());
                for (var j = 0; j < groups[i].Ids.Count; j++)
                {
                    Directory(layout.IdDirOffsets[(i, j)],
                        groups[i].Ids[j].Leaves.Select(leaf => (
                            (uint)leaf.Lang,
                            (uint)layout.DataEntryOffsets[leaf])).ToList());
                }
            }
            foreach (var (name, offset) in layout.NameOffsets)
            {
                U16(offset, name.Length);
                Encoding.Unicode.GetBytes(name).CopyTo(bytes, offset + 2);
            }
            foreach (var entry in entries)
            {
                var dataEntry = layout.DataEntryOffsets[entry];
                U32(dataEntry + 4, (uint)entry.Data.Length);
                U32(dataEntry + 8, entry.CodePage);
                if (referenceExisting && entry.ExistingRva != 0)
                {
                    U32(dataEntry, entry.ExistingRva);
                }
                else
                {
                    var dataOffset = layout.DataOffsets[entry];
                    U32(dataEntry,
                        sectionVirtualAddress + (uint)dataOffset);
                    entry.Data.CopyTo(bytes, dataOffset);
                }
            }
            return bytes;
        }

        private sealed record LayoutResult(
            List<Group> Groups,
            List<int> TypeDirOffsets,
            Dictionary<(int, int), int> IdDirOffsets,
            Dictionary<ResourceEntry, int> DataEntryOffsets,
            Dictionary<ResourceEntry, int> DataOffsets,
            Dictionary<string, int> NameOffsets,
            int TotalLength);

        private static LayoutResult Layout(
            IReadOnlyList<ResourceEntry> entries, bool referenceExisting)
        {
            var groups = GroupEntries(entries);
            var offset = 16 + 8 * groups.Count;
            var typeDirOffsets = new List<int>();
            foreach (var group in groups)
            {
                typeDirOffsets.Add(offset);
                offset += 16 + 8 * group.Ids.Count;
            }
            var idDirOffsets = new Dictionary<(int, int), int>();
            for (var i = 0; i < groups.Count; i++)
                for (var j = 0; j < groups[i].Ids.Count; j++)
                {
                    idDirOffsets[(i, j)] = offset;
                    offset += 16 + 8 * groups[i].Ids[j].Leaves.Count;
                }
            var dataEntryOffsets = new Dictionary<ResourceEntry, int>();
            foreach (var entry in entries)
            {
                dataEntryOffsets[entry] = offset;
                offset += 16;
            }
            var nameOffsets = new Dictionary<string, int>();
            foreach (var name in entries
                         .SelectMany(e => new[] { e.TypeName, e.Name })
                         .Where(n => n is not null).Cast<string>()
                         .Distinct())
            {
                offset = Align4(offset);
                nameOffsets[name] = offset;
                offset += 2 + name.Length * 2;
            }
            var dataOffsets = new Dictionary<ResourceEntry, int>();
            foreach (var entry in entries)
            {
                if (referenceExisting && entry.ExistingRva != 0)
                    continue; // data stays in its original section
                offset = Align4(offset);
                dataOffsets[entry] = offset;
                offset += entry.Data.Length;
            }
            return new LayoutResult(groups, typeDirOffsets, idDirOffsets,
                dataEntryOffsets, dataOffsets, nameOffsets, offset);
        }
    }

    // ---- PE image --------------------------------------------------------

    private sealed class PeImage
    {
        private readonly byte[] _bytes;

        public sealed record Section(
            string Name, uint VirtualSize, uint VirtualAddress,
            uint RawSize, uint RawPointer, int HeaderOffset);

        private readonly int _peOffset;
        private readonly int _optionalHeaderOffset;
        private readonly int _sectionTableOffset;
        private readonly bool _pe32Plus;
        private readonly uint _sectionAlignment;
        private readonly uint _fileAlignment;
        private readonly uint _sizeOfImage;
        private readonly uint _sizeOfHeaders;

        public List<Section> Sections { get; }
        public uint ResourceDirectoryRva { get; }
        public uint ResourceDirectorySize { get; }
        public uint EntryPointRva { get; }
        public ushort Subsystem { get; }

        private int DataDirectoryOffset(int index) =>
            _optionalHeaderOffset + (_pe32Plus ? 112 : 96) + index * 8;

        private PeImage(byte[] pe, int peOffset, int optionalHeaderOffset,
            int sectionTableOffset, bool pe32Plus, List<Section> sections)
        {
            _bytes = pe;
            _peOffset = peOffset;
            _optionalHeaderOffset = optionalHeaderOffset;
            _sectionTableOffset = sectionTableOffset;
            _pe32Plus = pe32Plus;
            Sections = sections;
            _sectionAlignment = BitConverter.ToUInt32(
                pe, optionalHeaderOffset + 32);
            _fileAlignment = BitConverter.ToUInt32(
                pe, optionalHeaderOffset + 36);
            _sizeOfImage = BitConverter.ToUInt32(
                pe, optionalHeaderOffset + 56);
            _sizeOfHeaders = BitConverter.ToUInt32(
                pe, optionalHeaderOffset + 60);
            EntryPointRva = BitConverter.ToUInt32(
                pe, optionalHeaderOffset + 16);
            Subsystem = BitConverter.ToUInt16(pe, optionalHeaderOffset + 68);
            ResourceDirectoryRva = BitConverter.ToUInt32(
                pe, DataDirectoryOffset(2));
            ResourceDirectorySize = BitConverter.ToUInt32(
                pe, DataDirectoryOffset(2) + 4);
        }

        public static PeImage Parse(byte[] pe)
        {
            CompileException Bad(string why) =>
                new($"Cannot stamp version info: {why}.");
            if (pe.Length < 0x40 || pe[0] != (byte)'M' || pe[1] != (byte)'Z')
                throw Bad("not a PE file (no MZ header)");
            var peOffset = BitConverter.ToInt32(pe, 0x3C);
            if (peOffset < 0 || peOffset + 24 > pe.Length ||
                pe[peOffset] != (byte)'P' || pe[peOffset + 1] != (byte)'E')
                throw Bad("not a PE file (no PE signature)");
            var sectionCount = BitConverter.ToUInt16(pe, peOffset + 6);
            var optionalSize = BitConverter.ToUInt16(pe, peOffset + 20);
            var optionalOffset = peOffset + 24;
            if (optionalOffset + optionalSize > pe.Length)
                throw Bad("truncated optional header");
            var magic = BitConverter.ToUInt16(pe, optionalOffset);
            var pe32Plus = magic switch
            {
                0x20B => true,
                0x10B => false,
                _ => throw Bad($"unknown optional-header magic 0x{magic:X}"),
            };
            var sectionTable = optionalOffset + optionalSize;
            if (sectionTable + sectionCount * 40 > pe.Length)
                throw Bad("truncated section table");
            var sections = new List<Section>();
            for (var i = 0; i < sectionCount; i++)
            {
                var o = sectionTable + i * 40;
                var name = Encoding.ASCII.GetString(pe, o, 8)
                    .TrimEnd('\0');
                sections.Add(new Section(
                    name,
                    BitConverter.ToUInt32(pe, o + 8),
                    BitConverter.ToUInt32(pe, o + 12),
                    BitConverter.ToUInt32(pe, o + 16),
                    BitConverter.ToUInt32(pe, o + 20),
                    o));
            }
            return new PeImage(pe, peOffset, optionalOffset, sectionTable,
                pe32Plus, sections);
        }

        public Section? ResourceSection => ResourceDirectoryRva == 0
            ? null
            : Sections.FirstOrDefault(s =>
                ResourceDirectoryRva >= s.VirtualAddress &&
                ResourceDirectoryRva <
                s.VirtualAddress + Math.Max(s.VirtualSize, s.RawSize));

        private int RvaToOffset(byte[] pe, uint rva)
        {
            foreach (var section in Sections)
            {
                var span = Math.Max(section.VirtualSize, section.RawSize);
                if (rva >= section.VirtualAddress &&
                    rva < section.VirtualAddress + span)
                {
                    var offset = (long)section.RawPointer +
                                 (rva - section.VirtualAddress);
                    if (offset >= 0 && offset < pe.Length)
                        return (int)offset;
                }
            }
            throw new CompileException(
                $"Cannot stamp version info: RVA 0x{rva:X} is not in " +
                "any section.");
        }

        public List<ResourceEntry> ReadResources()
        {
            var pe = _bytes;
            var entries = new List<ResourceEntry>();
            if (ResourceDirectoryRva == 0) return entries;
            var baseOffset = RvaToOffset(pe, ResourceDirectoryRva);

            string ReadName(uint nameField)
            {
                var offset = baseOffset + (int)(nameField & 0x7FFFFFFF);
                var length = BitConverter.ToUInt16(pe, offset);
                return Encoding.Unicode.GetString(
                    pe, offset + 2, length * 2);
            }

            void Walk(int dirOffset, int depth,
                string? typeName, int typeId, string? name, int id)
            {
                if (dirOffset + 16 > pe.Length)
                    throw new CompileException(
                        "Cannot stamp version info: truncated " +
                        "resource directory.");
                var named = BitConverter.ToUInt16(pe, dirOffset + 12);
                var byId = BitConverter.ToUInt16(pe, dirOffset + 14);
                for (var i = 0; i < named + byId; i++)
                {
                    var entryOffset = dirOffset + 16 + i * 8;
                    var nameField = BitConverter.ToUInt32(pe, entryOffset);
                    var target = BitConverter.ToUInt32(pe, entryOffset + 4);
                    var isName = (nameField & 0x80000000) != 0;
                    var entryName = isName ? ReadName(nameField) : null;
                    var entryId = isName ? -1 : (int)(nameField & 0xFFFF);
                    if ((target & 0x80000000) != 0)
                    {
                        var subDir = baseOffset + (int)(target & 0x7FFFFFFF);
                        if (depth == 0)
                            Walk(subDir, 1, entryName, entryId, null, -1);
                        else if (depth == 1)
                            Walk(subDir, 2, typeName, typeId,
                                entryName, entryId);
                        else
                            throw new CompileException(
                                "Cannot stamp version info: resource " +
                                "tree deeper than type/id/language.");
                    }
                    else
                    {
                        var dataEntry = baseOffset + (int)target;
                        var dataRva = BitConverter.ToUInt32(pe, dataEntry);
                        var dataSize = BitConverter.ToUInt32(pe, dataEntry + 4);
                        var codePage = BitConverter.ToUInt32(pe, dataEntry + 8);
                        var dataOffset = RvaToOffset(pe, dataRva);
                        if (dataOffset + dataSize > pe.Length)
                            throw new CompileException(
                                "Cannot stamp version info: truncated " +
                                "resource data.");
                        var data = new byte[dataSize];
                        Array.Copy(pe, dataOffset, data, 0, (int)dataSize);
                        entries.Add(new ResourceEntry(
                            typeName, typeId, name, id,
                            entryId, codePage, data, dataRva));
                    }
                }
            }

            Walk(baseOffset, 0, null, -1, null, -1);
            return entries;
        }

        /// <summary>Copy of the image with any Authenticode
        /// certificate table removed (stamping invalidates it).</summary>
        public byte[] WithoutCertificateTable(byte[] pe)
        {
            var securityOffset = DataDirectoryOffset(4);
            var certOffset = BitConverter.ToUInt32(pe, securityOffset);
            var certSize = BitConverter.ToUInt32(pe, securityOffset + 4);
            if (certOffset == 0 || certSize == 0)
                return (byte[])pe.Clone();
            if (certOffset + certSize >= pe.Length &&
                certOffset < pe.Length)
            {
                var truncated = new byte[certOffset];
                Array.Copy(pe, truncated, (int)certOffset);
                return truncated;
            }
            return (byte[])pe.Clone();
        }

        public void ClearSecurityDirectory(byte[] bytes)
        {
            var securityOffset = DataDirectoryOffset(4);
            Array.Clear(bytes, securityOffset, 8);
        }

        public byte[] AppendResourceSection(byte[] bytes,
            List<ResourceEntry> entries, int treeLength)
        {
            var headerSlot = _sectionTableOffset + Sections.Count * 40;
            var firstRaw = Sections.Where(s => s.RawSize > 0)
                .Select(s => s.RawPointer)
                .DefaultIfEmpty(_sizeOfHeaders).Min();
            if (Sections.Count >= 96 ||
                headerSlot + 40 > _sizeOfHeaders ||
                headerSlot + 40 > firstRaw ||
                bytes.Skip(headerSlot).Take(40).Any(b => b != 0))
                throw new CompileException(
                    "Cannot stamp version info: no room for a .rsrc " +
                    "section header in this PE file.");
            var virtualAddress = Align(
                Math.Max(_sizeOfImage,
                    Sections.Select(s => s.VirtualAddress +
                        Align(s.VirtualSize, _sectionAlignment))
                        .DefaultIfEmpty(0u).Max()),
                _sectionAlignment);
            var rawPointer = Align((uint)bytes.Length, _fileAlignment);
            var rawSize = Align((uint)treeLength, _fileAlignment);
            var result = new byte[rawPointer + rawSize];
            bytes.CopyTo(result, 0);
            var blob = ResourceTree.Build(entries, virtualAddress,
                referenceExisting: true);
            blob.CopyTo(result, (int)rawPointer);

            Encoding.ASCII.GetBytes(".rsrc").CopyTo(result, headerSlot);
            void U32(int offset, uint value) =>
                BitConverter.GetBytes(value).CopyTo(result, offset);
            U32(headerSlot + 8, (uint)blob.Length);   // VirtualSize
            U32(headerSlot + 12, virtualAddress);     // VirtualAddress
            U32(headerSlot + 16, rawSize);            // SizeOfRawData
            U32(headerSlot + 20, rawPointer);         // PointerToRawData
            U32(headerSlot + 36, 0x40000040);         // initialized, read
            BitConverter.GetBytes((ushort)(Sections.Count + 1))
                .CopyTo(result, _peOffset + 6);
            U32(_optionalHeaderOffset + 56,
                virtualAddress + Align((uint)blob.Length, _sectionAlignment));
            // SizeOfInitializedData grows by the new section.
            U32(_optionalHeaderOffset + 8,
                BitConverter.ToUInt32(result, _optionalHeaderOffset + 8) +
                rawSize);
            WriteResourceDirectory(result, virtualAddress, (uint)blob.Length);
            return result;
        }

        public void WriteSectionVirtualSize(byte[] bytes, Section section,
            uint virtualSize) =>
            BitConverter.GetBytes(virtualSize)
                .CopyTo(bytes, section.HeaderOffset + 8);

        public void WriteResourceDirectory(byte[] bytes, uint rva, uint size)
        {
            BitConverter.GetBytes(rva)
                .CopyTo(bytes, DataDirectoryOffset(2));
            BitConverter.GetBytes(size)
                .CopyTo(bytes, DataDirectoryOffset(2) + 4);
        }

        /// <summary>Standard PE checksum (the SDK leaves it zero;
        /// a correct value is harmless and keeps tools happy).</summary>
        public void WriteChecksum(byte[] bytes)
        {
            var checksumOffset = _optionalHeaderOffset + 64;
            Array.Clear(bytes, checksumOffset, 4);
            uint sum = 0;
            for (var i = 0; i + 1 < bytes.Length; i += 2)
            {
                sum += BitConverter.ToUInt16(bytes, i);
                sum = (sum & 0xFFFF) + (sum >> 16);
            }
            if (bytes.Length % 2 != 0)
            {
                sum += bytes[^1];
                sum = (sum & 0xFFFF) + (sum >> 16);
            }
            sum = (sum & 0xFFFF) + (sum >> 16);
            BitConverter.GetBytes(sum + (uint)bytes.Length)
                .CopyTo(bytes, checksumOffset);
        }

        private static uint Align(uint value, uint alignment) =>
            alignment == 0 ? value
                : (value + alignment - 1) / alignment * alignment;
    }
}
