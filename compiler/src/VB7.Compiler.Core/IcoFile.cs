namespace VB7.Compiler;

// --------------------------------------------------------------------
// Program / form icons (2026-12-13; a resource editor is deferred).
//
// Format choices:
//   Project icon   VB7Icon=<relative path> in the .vbp (VB7
//                  extension key; absent = no key, the .vbp stays
//                  plain VB6 and the VB7 default icon is stamped).
//                  The IDE copies a chosen .ico into the project
//                  folder and records the relative path.
//   Form icon      VB7Icon = "<relative path>" property line in the
//                  form's Begin block (VB7 extension property;
//                  round-trips byte-stable like any other designer
//                  property). Unset = the program icon. The legacy
//                  VB6 `Icon = "Form1.frx":0000` line is preserved
//                  but not loaded (.frx binary data is a documented
//                  limit); setting a VB7Icon removes it.
//   Exe icon       RT_ICON + RT_GROUP_ICON resources stamped into
//                  the produced exe in every deployment mode (see
//                  PeVersionResource), from the project icon, else
//                  the startup form's icon (VB6 IconForm behavior),
//                  else the shipped VB7 default icon — never the
//                  generic apphost icon.
//   Form runtime   icon .ico bytes embedded as manifest resources
//                  (VB7.ProjectIcon.ico / VB7.FormIcon.<Form>.ico);
//                  generated InitializeComponent sets Form.Icon via
//                  VB7.WinForms.VbIcon.FromResource.
//
// A missing or invalid .ico is a clear compile error, never a
// silently wrong icon.
// --------------------------------------------------------------------

/// <summary>Manifest-resource names for embedded icons, shared by
/// the compiler (embedding) and generated code (loading).</summary>
public static class IconResources
{
    public const string ProjectIcon = "VB7.ProjectIcon.ico";
    public static string FormIcon(string formName) =>
        $"VB7.FormIcon.{formName}.ico";
}

/// <summary>One image inside an .ico file (PNG-compressed or a
/// BMP/DIB entry, exactly as stored).</summary>
public sealed record IcoEntry(
    int Width, int Height, int ColorCount, int Planes, int BitCount,
    byte[] Data, bool IsPng);

/// <summary>A parsed, validated .ico file.</summary>
public sealed class IcoFile
{
    private IcoFile(IReadOnlyList<IcoEntry> entries) => Entries = entries;

    public IReadOnlyList<IcoEntry> Entries { get; }

    /// <summary>Entry sizes, e.g. "16x16, 32x32, 256x256".</summary>
    public string SizeList => string.Join(", ",
        Entries.Select(e => $"{e.Width}x{e.Height}"));

    /// <summary>Parse and validate .ico bytes. Throws
    /// CompileException naming <paramref name="sourceName"/> when
    /// the data is not a usable icon.</summary>
    public static IcoFile Parse(byte[] bytes, string sourceName)
    {
        CompileException Bad(string why) => new(
            $"Icon '{sourceName}' is not a valid .ico file: {why}. " +
            "Choose a Windows icon file (.ico) with at least one " +
            "image (16x16 to 256x256).");
        if (bytes.Length < 6)
            throw Bad("file is too small");
        var reserved = BitConverter.ToUInt16(bytes, 0);
        var type = BitConverter.ToUInt16(bytes, 2);
        var count = BitConverter.ToUInt16(bytes, 4);
        if (reserved != 0 || type != 1)
            throw Bad(type == 2
                ? "it is a cursor (.cur), not an icon"
                : "missing ICONDIR header");
        if (count == 0)
            throw Bad("it contains no images");
        if (bytes.Length < 6 + count * 16)
            throw Bad("truncated image directory");

        var entries = new List<IcoEntry>();
        for (var i = 0; i < count; i++)
        {
            var o = 6 + i * 16;
            var width = bytes[o] == 0 ? 256 : bytes[o];
            var height = bytes[o + 1] == 0 ? 256 : bytes[o + 1];
            var colorCount = bytes[o + 2];
            var planes = BitConverter.ToUInt16(bytes, o + 4);
            var bitCount = BitConverter.ToUInt16(bytes, o + 6);
            var size = BitConverter.ToUInt32(bytes, o + 8);
            var offset = BitConverter.ToUInt32(bytes, o + 12);
            if (size == 0 || offset + size > bytes.Length)
                throw Bad($"image {i + 1} ({width}x{height}) is truncated");
            var data = new byte[size];
            Array.Copy(bytes, offset, data, 0, (int)size);
            var isPng = data.Length >= 8 &&
                data[0] == 0x89 && data[1] == (byte)'P' &&
                data[2] == (byte)'N' && data[3] == (byte)'G';
            if (!isPng)
            {
                // BMP/DIB entry: BITMAPINFOHEADER whose height is
                // doubled (XOR + AND masks).
                if (data.Length < 40 ||
                    BitConverter.ToUInt32(data, 0) < 40)
                    throw Bad($"image {i + 1} ({width}x{height}) is " +
                              "neither PNG nor BMP/DIB data");
            }
            entries.Add(new IcoEntry(width, height, colorCount,
                planes, bitCount, data, isPng));
        }
        return new IcoFile(entries);
    }

    /// <summary>Load an icon file, with a clear error naming what
    /// it is for (<paramref name="description"/>, e.g. "Project
    /// icon" / "Icon of form Form1") when it is missing/invalid.</summary>
    public static (byte[] Bytes, IcoFile Icon) Load(
        string path, string description)
    {
        if (!File.Exists(path))
            throw new CompileException(
                $"{description} not found: {path}. Restore the " +
                ".ico file, choose another icon, or clear the " +
                "icon setting.");
        var bytes = File.ReadAllBytes(path);
        return (bytes, Parse(bytes, path));
    }

    /// <summary>RT_GROUP_ICON (GRPICONDIR) data for the PE resource
    /// tree: same directory as the .ico, with resource ids
    /// (1..n, matching the RT_ICON entries) instead of offsets.</summary>
    internal byte[] GroupIconData()
    {
        using var stream = new MemoryStream();
        void U16(int v) => stream.Write(BitConverter.GetBytes((ushort)v));
        void U32(uint v) => stream.Write(BitConverter.GetBytes(v));
        U16(0); U16(1); U16(Entries.Count);
        for (var i = 0; i < Entries.Count; i++)
        {
            var e = Entries[i];
            stream.WriteByte((byte)(e.Width == 256 ? 0 : e.Width));
            stream.WriteByte((byte)(e.Height == 256 ? 0 : e.Height));
            stream.WriteByte((byte)e.ColorCount);
            stream.WriteByte(0);
            U16(e.Planes);
            U16(e.BitCount);
            U32((uint)e.Data.Length);
            U16(i + 1); // nID of the RT_ICON resource
        }
        return stream.ToArray();
    }
}

/// <summary>Copying a chosen .ico into the project/form folder
/// (the IDE records only the relative file name afterwards).</summary>
public static class IconImport
{
    /// <summary>Validate <paramref name="sourcePath"/> as an icon
    /// and copy it into <paramref name="targetDirectory"/>,
    /// returning the file name to record. A file already in the
    /// target folder is used as-is. When a different file with the
    /// same name exists there, throws IOException unless
    /// <paramref name="overwrite"/> (the shell asks first).</summary>
    public static string CopyInto(string sourcePath,
        string targetDirectory, bool overwrite = false)
    {
        var source = Path.GetFullPath(sourcePath);
        // Validate first: never copy a non-icon into the project.
        IcoFile.Load(source, "Chosen icon");
        Directory.CreateDirectory(targetDirectory);
        var fileName = Path.GetFileName(source);
        var destination = Path.GetFullPath(
            Path.Combine(targetDirectory, fileName));
        if (destination.Equals(source,
                StringComparison.OrdinalIgnoreCase))
            return fileName;
        if (File.Exists(destination))
        {
            if (File.ReadAllBytes(destination)
                    .SequenceEqual(File.ReadAllBytes(source)))
                return fileName;
            if (!overwrite)
                throw new IOException(
                    $"'{fileName}' already exists in " +
                    $"{targetDirectory} with different content. " +
                    "Overwrite it, or rename the icon file first.");
        }
        File.Copy(source, destination, overwrite: true);
        return fileName;
    }
}
