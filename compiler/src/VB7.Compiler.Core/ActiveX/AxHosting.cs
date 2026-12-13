namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// Designer OCX hosting decision (2026-12-13 user test: x86 IDE still
// showed a generic "ocx placeholder" rectangle for a 32-bit OCX).
//
// The decision is pure logic so the whole matrix — model present or
// not, OCX bitness, IDE process bitness, registration — is
// headless-tested. The canvas only supplies facts (model lookup,
// registry probe, PE bitness of the registered server) and acts on
// the result. Every non-hosting outcome carries the SPECIFIC reason
// (both bitness values, CLSID, the type-library load error) so the
// placeholder and the Output log say exactly what to fix; a generic
// rectangle is a bug.
// ---------------------------------------------------------------------

/// <summary>Facts the designer gathers before attempting to host an
/// OCX control for real.</summary>
public sealed record AxHostingFacts(
    string ControlName,
    string TypeName,
    bool ModelPresent,
    string? ModelDiagnostic,
    AxBitness OcxBitness,
    AxBitness ProcessBitness,
    bool Registered,
    string? Clsid,
    string? RegisteredServerPath);

/// <summary>CanHost = attempt real AxHost activation. Reason is
/// null exactly when CanHost; otherwise the specific placeholder
/// reason. LogLine is the Output-log entry for the attempt.</summary>
public sealed record AxHostingDecision(
    bool CanHost, string? Reason, string LogLine);

public static class AxHosting
{
    public static AxHostingDecision Decide(AxHostingFacts facts)
    {
        string? reason = null;
        if (!facts.ModelPresent)
        {
            reason = "type library model not loaded" +
                (string.IsNullOrWhiteSpace(facts.ModelDiagnostic)
                    ? ": add the OCX in Project ▸ References and " +
                      "reopen the project"
                    : ": " + facts.ModelDiagnostic.Trim());
        }
        else if (facts.OcxBitness != AxBitness.Unknown &&
                 facts.OcxBitness != facts.ProcessBitness)
        {
            reason = $"OCX is {facts.OcxBitness.Describe()} but " +
                     $"the IDE process is " +
                     $"{facts.ProcessBitness.Describe()}; an " +
                     "in-process ActiveX control must match the " +
                     "host bitness. Run the IDE as " +
                     (facts.OcxBitness == AxBitness.X86
                         ? "win-x86 (Project ▸ Restart as x86 IDE " +
                           "for 32-bit OCX)"
                         : "win-x64") +
                     " to design with the real control.";
        }
        else if (!facts.Registered)
        {
            reason = "OCX is not registered on this PC" +
                (facts.Clsid is { } clsid
                    ? $" (CLSID {clsid})" : "") +
                "; register it with " +
                (facts.OcxBitness == AxBitness.X64
                    ? @"C:\Windows\System32\regsvr32.exe"
                    : @"C:\Windows\SysWOW64\regsvr32.exe") +
                " or install the product that ships it";
        }

        var log = reason is null
            ? $"ActiveX: hosting real control {facts.ControlName} " +
              $"({facts.TypeName}, CLSID {facts.Clsid ?? "?"}, " +
              $"{facts.OcxBitness.Describe()} OCX in " +
              $"{facts.ProcessBitness.Describe()} IDE process" +
              (facts.RegisteredServerPath is { } server
                  ? $", server {server}" : "") + ")"
            : $"ActiveX: {facts.ControlName} ({facts.TypeName}) " +
              $"is a placeholder — {reason}";
        return new AxHostingDecision(reason is null, reason, log);
    }

    /// <summary>Placeholder reason + log line when activation itself
    /// failed (license, control error, missing dependency). The
    /// inner COM HRESULT is named when available — never a generic
    /// "could not be created".</summary>
    public static (string Reason, string LogLine) ActivationFailure(
        string controlName, string typeName, string? clsid,
        Exception error)
    {
        var detail = error.Message.Trim();
        // Unwrap to the deepest cause for the HRESULT, but keep the
        // outer message (it names the CLSID and the fix).
        var inner = error;
        while (inner.InnerException is { } next) inner = next;
        if (!ReferenceEquals(inner, error) &&
            inner.Message.Trim().Length > 0 &&
            !detail.Contains(inner.Message.Trim(),
                StringComparison.OrdinalIgnoreCase))
            detail += $" [{inner.GetType().Name}: " +
                      $"{inner.Message.Trim()}]";
        if (inner is System.Runtime.InteropServices.COMException com)
            detail += $" (HRESULT 0x{com.HResult:X8})";
        var reason = "real control activation failed" +
            (clsid is not null ? $" (CLSID {clsid})" : "") +
            ": " + detail;
        return (reason,
            $"ActiveX: {controlName} ({typeName}) activation " +
            $"failed — {reason}");
    }
}
