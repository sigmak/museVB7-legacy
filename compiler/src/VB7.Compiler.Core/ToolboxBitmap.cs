using System.Reflection.Metadata;
using System.Reflection.PortableExecutable;

namespace VB7.Compiler;

// ---------------------------------------------------------------------
// Toolbox icons for reference-loaded controls (2026-12-13 user
// request: every Toolbox item shows its own icon before the text,
// like VB/Delphi/C# form designers).
//
// Icon sources, in preference order:
//  - .NET custom control: the ToolboxBitmapAttribute bitmap,
//    extracted from the assembly's manifest resources by metadata
//    only (the assembly is never loaded to get its icon), or the
//    image file of the ToolboxBitmapAttribute(string) form.
//  - OCX control: the icon (RT_GROUP_ICON/RT_ICON) or bitmap
//    (RT_BITMAP) resource inside the .ocx PE file, reconstructed
//    as .ico/.bmp bytes (PeVersionResource.TryExtractIconIco /
//    TryExtractBitmapBmp).
// When neither exists the toolbox draws a generated icon
// (VB7.Designer.ToolboxIcons) — an item is never blank.
//
// Everything here is pure byte work, headless-testable on Linux;
// turning bytes into a WinForms Image is the UI layer's job.
// ---------------------------------------------------------------------

/// <summary>Image container format of extracted toolbox icon
/// bytes, sniffed from the magic bytes.</summary>
public enum ToolboxImageFormat
{
    Unknown,
    Bmp,
    Png,
    Ico,
    Gif,
    Jpeg,
}

/// <summary>Extracted toolbox icon bytes plus where they came
/// from (resource name or file), for diagnostics/cache keys.</summary>
public sealed record ToolboxImage(
    byte[] Bytes, ToolboxImageFormat Format, string Source);

public static class ToolboxBitmap
{
    /// <summary>Sniff the image format from magic bytes.</summary>
    public static ToolboxImageFormat Sniff(ReadOnlySpan<byte> bytes)
    {
        if (bytes.Length >= 2 && bytes[0] == (byte)'B' &&
            bytes[1] == (byte)'M')
            return ToolboxImageFormat.Bmp;
        if (bytes.Length >= 8 && bytes[0] == 0x89 &&
            bytes[1] == (byte)'P' && bytes[2] == (byte)'N' &&
            bytes[3] == (byte)'G')
            return ToolboxImageFormat.Png;
        if (bytes.Length >= 4 && bytes[0] == 0 && bytes[1] == 0 &&
            bytes[2] == 1 && bytes[3] == 0)
            return ToolboxImageFormat.Ico;
        if (bytes.Length >= 4 && bytes[0] == (byte)'G' &&
            bytes[1] == (byte)'I' && bytes[2] == (byte)'F')
            return ToolboxImageFormat.Gif;
        if (bytes.Length >= 3 && bytes[0] == 0xFF &&
            bytes[1] == 0xD8 && bytes[2] == 0xFF)
            return ToolboxImageFormat.Jpeg;
        return ToolboxImageFormat.Unknown;
    }

    /// <summary>Extract one manifest resource from a .NET assembly
    /// by exact name, metadata only (PEReader; the assembly is
    /// never loaded). Null when the file is not a managed assembly,
    /// has no such resource, or the resource lives in another
    /// file of a multi-file assembly.</summary>
    public static byte[]? ExtractManifestResource(
        string assemblyPath, string resourceName)
    {
        try
        {
            using var stream = File.OpenRead(assemblyPath);
            using var pe = new PEReader(stream);
            if (!pe.HasMetadata) return null;
            var reader = pe.GetMetadataReader();
            if (pe.PEHeaders.CorHeader?.ResourcesDirectory is not
                    { RelativeVirtualAddress: not 0 } resourcesDirectory)
                return null;
            foreach (var handle in reader.ManifestResources)
            {
                var resource = reader.GetManifestResource(handle);
                if (!resource.Implementation.IsNil) continue;
                if (!reader.GetString(resource.Name).Equals(
                        resourceName, StringComparison.Ordinal))
                    continue;
                var block = pe.GetSectionData(
                    resourcesDirectory.RelativeVirtualAddress);
                if (resource.Offset < 0 ||
                    resource.Offset + 4 > block.Length)
                    return null;
                var blob = block.GetReader(
                    (int)resource.Offset,
                    block.Length - (int)resource.Offset);
                var length = blob.ReadInt32();
                if (length < 0 || length > blob.RemainingBytes)
                    return null;
                return blob.ReadBytes(length);
            }
            return null;
        }
        catch (Exception ex) when (ex is IOException or
                                   UnauthorizedAccessException or
                                   BadImageFormatException or
                                   InvalidDataException)
        {
            return null;
        }
    }

    /// <summary>Toolbox bitmap of a .NET control: the first
    /// candidate resource name that exists in the assembly and
    /// holds a recognizable image. Candidate order comes from
    /// AssemblyCatalog (ToolboxBitmapAttribute conventions).</summary>
    public static ToolboxImage? FromAssembly(
        string assemblyPath,
        IEnumerable<string>? resourceNameCandidates)
    {
        if (resourceNameCandidates is null) return null;
        foreach (var name in resourceNameCandidates)
        {
            if (ExtractManifestResource(assemblyPath, name) is
                    { Length: > 0 } bytes &&
                Sniff(bytes) != ToolboxImageFormat.Unknown)
                return new ToolboxImage(bytes, Sniff(bytes), name);
        }
        return null;
    }

    /// <summary>Toolbox image from a file: an image file as-is
    /// (ToolboxBitmapAttribute(string) form), or a PE file
    /// (.ocx/.dll) whose icon/bitmap resource is extracted.
    /// Relative image paths are also tried next to
    /// <paramref name="nearDirectory"/> (the assembly folder).</summary>
    public static ToolboxImage? FromFile(
        string path, string? nearDirectory = null)
    {
        foreach (var candidate in Candidates(path, nearDirectory))
        {
            byte[] bytes;
            try
            {
                if (!File.Exists(candidate)) continue;
                bytes = File.ReadAllBytes(candidate);
            }
            catch (Exception ex) when (ex is IOException or
                                       UnauthorizedAccessException)
            {
                continue;
            }
            if (Sniff(bytes) != ToolboxImageFormat.Unknown)
                return new ToolboxImage(bytes, Sniff(bytes),
                    candidate);
            if (FromPeBytes(bytes, candidate) is { } image)
                return image;
        }
        return null;
    }

    /// <summary>Toolbox image from OCX/PE bytes: the RT_GROUP_ICON
    /// icon reconstructed as .ico, else the RT_BITMAP closest to
    /// toolbox size as .bmp. Null when the PE carries neither
    /// (the toolbox then draws a generated icon).</summary>
    public static ToolboxImage? FromPeBytes(
        byte[] pe, string source)
    {
        if (PeVersionResource.TryExtractIconIco(pe) is
                { Length: > 0 } ico)
            return new ToolboxImage(ico, ToolboxImageFormat.Ico,
                source);
        if (PeVersionResource.TryExtractBitmapBmp(pe) is
                { Length: > 0 } bmp)
            return new ToolboxImage(bmp, ToolboxImageFormat.Bmp,
                source);
        return null;
    }

    private static IEnumerable<string> Candidates(
        string path, string? nearDirectory)
    {
        yield return path;
        if (nearDirectory is { Length: > 0 } &&
            !Path.IsPathRooted(path))
            yield return Path.Combine(nearDirectory, path);
    }
}
