namespace VB7.Compiler.ActiveX;

/// <summary>The made-exe architecture decision for one project.</summary>
public sealed record AxBitnessDecision(
    string RuntimeId,          // "win-x64" or "win-x86"
    AxBitness Bitness,
    string Reason,
    bool AssumedLegacy32Bit = false)
{
    public static readonly AxBitnessDecision Default64 = new(
        "win-x64", AxBitness.X64, "no OCX controls; default win-x64");
}

public static class AxProjectBitness
{
    /// <summary>
    /// Decide the made-exe RID from the OCX libraries the project
    /// actually hosts (type-library models matched to form controls).
    /// Throws CompileException on a 32+64 mix. Arm64 OCX cannot be
    /// hosted by the win-x64/win-x86 exes VB7 makes: clear error.
    /// </summary>
    public static AxBitnessDecision Decide(
        IEnumerable<(string Name, AxBitness Bitness)> hostedOcx)
    {
        var list = hostedOcx.ToList();
        if (list.Count == 0) return AxBitnessDecision.Default64;

        var arm = list.Where(x => x.Bitness == AxBitness.Arm64).ToList();
        if (arm.Count > 0)
            throw new CompileException(
                "OCX " + string.Join(", ", arm.Select(x => x.Name)) +
                " is ARM64; VB7 makes win-x64/win-x86 programs and " +
                "cannot host an ARM64 ActiveX control in-process.");

        var x86 = list.Where(x => x.Bitness == AxBitness.X86).ToList();
        var x64 = list.Where(x => x.Bitness == AxBitness.X64).ToList();
        var unknown = list.Where(x => x.Bitness == AxBitness.Unknown)
                          .ToList();
        if (x86.Count > 0 && x64.Count > 0)
            throw new CompileException(
                "Mixed OCX bitness: " +
                string.Join(", ", x86.Select(x => x.Name)) +
                " is 32-bit but " +
                string.Join(", ", x64.Select(x => x.Name)) +
                " is 64-bit. One process cannot host both; remove " +
                "one of them (VB6 itself was 32-bit only).");

        if (x64.Count > 0 && unknown.Count == 0)
            return new AxBitnessDecision("win-x64", AxBitness.X64,
                "64-bit OCX: " + string.Join(", ", x64.Select(x => x.Name)));
        if (x86.Count > 0)
            return new AxBitnessDecision("win-x86", AxBitness.X86,
                "32-bit OCX: " + string.Join(", ", x86.Select(x => x.Name)) +
                " — made exe targets win-x86 (needs the 32-bit " +
                ".NET 10 Desktop Runtime)");
        // Only unknown-bitness OCXs (or 64-bit + unknown): legacy
        // OCXs are overwhelmingly 32-bit; assume x86 and say so.
        return new AxBitnessDecision("win-x86", AxBitness.X86,
            "OCX bitness unknown (" +
            string.Join(", ", unknown.Select(x => x.Name)) +
            "); assumed 32-bit (legacy default) — made exe targets " +
            "win-x86",
            AssumedLegacy32Bit: true);
    }

    /// <summary>Designer hosting check: can this process host the OCX
    /// in-process? Returns the placeholder reason when not.</summary>
    public static string? DesignerPlaceholderReason(
        AxBitness ocxBitness, AxBitness processBitness)
    {
        if (ocxBitness == AxBitness.Unknown)
            return "OCX bitness unknown (file missing or not a PE); " +
                   "showing placeholder";
        if (ocxBitness == processBitness) return null;
        return $"OCX is {ocxBitness.Describe()} but the IDE process " +
               $"is {processBitness.Describe()}; an in-process ActiveX " +
               "control must match the host bitness. Run/publish the " +
               "IDE as " +
               (ocxBitness == AxBitness.X86 ? "win-x86" : "win-x64") +
               " to design with the real control (the made program " +
               "already targets " +
               (ocxBitness == AxBitness.X86 ? "win-x86" : "win-x64") +
               ").";
    }
}
