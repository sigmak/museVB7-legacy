namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// OCX bitness: detection + the project-level decision.
//
// A 64-bit process cannot host a 32-bit OCX in-process (and vice
// versa), and nearly every legacy OCX is 32-bit. VB7's explicit
// strategy:
//   * project uses a 32-bit OCX  -> made exe targets win-x86
//     (framework apphost template win-x86; publish modes -r win-x86;
//     deps.json runtimeTarget win-x86). The target machine needs the
//     32-bit .NET 10 Desktop Runtime.
//   * project uses only 64-bit OCX -> win-x64 (the normal default).
//   * mixed 32-bit + 64-bit OCX -> clear compile error; no single
//     process can host both.
//   * OCX bitness unknown (file missing / not a PE): assumed 32-bit,
//     the legacy default, and the decision says so — never silent.
//   * designer: the real control is hosted only when the IDE process
//     bitness matches the OCX; otherwise a labeled placeholder with
//     the reason and guidance (publish/run the IDE as win-x86 for
//     32-bit OCX work). 64-bit custom .NET controls keep working in
//     the 64-bit IDE — the IDE bitness is the user's choice, VB7 does
//     not silently flip it.
// ---------------------------------------------------------------------

/// <summary>Machine architecture of a native PE file (.ocx/.dll).</summary>
#if VB7_LINKED_INTERNAL
internal
#else
public
#endif
enum AxBitness
{
    Unknown,
    X86,    // 32-bit Intel (IMAGE_FILE_MACHINE_I386)
    X64,    // 64-bit Intel (IMAGE_FILE_MACHINE_AMD64)
    Arm64,  // IMAGE_FILE_MACHINE_ARM64
}

#if VB7_LINKED_INTERNAL
internal
#else
public
#endif
static class PeBitness
{
    /// <summary>Bitness from PE header bytes. Returns Unknown for
    /// non-PE/truncated input instead of throwing: a missing or
    /// corrupt OCX is a placeholder-with-reason, not a crash.</summary>
    public static AxBitness Read(ReadOnlySpan<byte> bytes)
    {
        // DOS header: "MZ", e_lfanew at 0x3C points at the PE header.
        if (bytes.Length < 0x40 || bytes[0] != (byte)'M' ||
            bytes[1] != (byte)'Z')
            return AxBitness.Unknown;
        var peOffset = BitConverter.ToInt32(bytes[0x3C..]);
        // PE signature "PE\0\0" + COFF header; Machine is its first
        // 2 bytes.
        if (peOffset < 0 || peOffset + 6 > bytes.Length ||
            bytes[peOffset] != (byte)'P' || bytes[peOffset + 1] != (byte)'E' ||
            bytes[peOffset + 2] != 0 || bytes[peOffset + 3] != 0)
            return AxBitness.Unknown;
        var machine = BitConverter.ToUInt16(bytes[(peOffset + 4)..]);
        return machine switch
        {
            0x014c => AxBitness.X86,
            0x8664 => AxBitness.X64,
            0xAA64 => AxBitness.Arm64,
            _ => AxBitness.Unknown,
        };
    }

    /// <summary>Bitness of a file on disk (only the header is read).
    /// Unknown when the file is missing/unreadable/not a PE.</summary>
    public static AxBitness ReadFile(string path)
    {
        try
        {
            using var stream = File.OpenRead(path);
            var buffer = new byte[4096];
            var read = stream.Read(buffer, 0, buffer.Length);
            // e_lfanew can point past 4K in theory; fall back to a
            // full read only when the header does not fit.
            if (read >= 0x40 && buffer[0] == (byte)'M' &&
                BitConverter.ToInt32(buffer, 0x3C) + 6 > read &&
                stream.Length > read)
                return Read(File.ReadAllBytes(path));
            return Read(buffer.AsSpan(0, read));
        }
        catch (IOException) { return AxBitness.Unknown; }
        catch (UnauthorizedAccessException) { return AxBitness.Unknown; }
    }

    public static string Describe(this AxBitness bitness) => bitness switch
    {
        AxBitness.X86 => "32-bit (x86)",
        AxBitness.X64 => "64-bit (x64)",
        AxBitness.Arm64 => "64-bit (ARM64)",
        _ => "unknown bitness",
    };

    /// <summary>Process bitness in the same vocabulary (for the
    /// designer hosting check).</summary>
    public static AxBitness CurrentProcess =>
        System.Runtime.InteropServices.RuntimeInformation.ProcessArchitecture switch
        {
            System.Runtime.InteropServices.Architecture.X86 => AxBitness.X86,
            System.Runtime.InteropServices.Architecture.X64 => AxBitness.X64,
            System.Runtime.InteropServices.Architecture.Arm64 => AxBitness.Arm64,
            _ => Environment.Is64BitProcess ? AxBitness.X64 : AxBitness.X86,
        };
}
