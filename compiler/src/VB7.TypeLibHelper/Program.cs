using VB7.Compiler.ActiveX;

// VB7.TypeLibHelper — reads one OCX type library in THIS process
// (launched by the IDE/vb7c at the OCX's own bitness) and prints
// the model as one JSON object on stdout:
//
//   VB7.TypeLibHelper --file <path-to.ocx>
//   VB7.TypeLibHelper --registered <{guid}> <version>
//
// Exit 0 with {"ok":true,...} or {"ok":false,"error":...}.
// If a bad OCX crashes this process, the IDE reports it and stays
// alive — that isolation is the entire point (Farpoint Spread 8.0
// 32-bit OCX killed the 64-bit IDE with ExecutionEngineException
// when the type library was read in-process, 2026-12-13).
internal static class Program
{
    private static int Main(string[] args)
    {
        try
        {
            AxTypeLibrary? library;
            string? error;
            bool ok;
            if (args.Length >= 2 && args[0] == "--file")
                ok = AxTypeLibReaderInProcess.TryRead(
                    args[1], out library, out error);
            else if (args.Length >= 2 && args[0] == "--registered" &&
                     Guid.TryParse(args[1], out var guid))
                ok = AxTypeLibReaderInProcess.TryReadRegistered(
                    guid, args.ElementAtOrDefault(2),
                    out library, out error);
            else
            {
                Console.Out.WriteLine(AxTypeLibraryJson.SerializeError(
                    "usage: VB7.TypeLibHelper --file <ocx> | " +
                    "--registered <guid> <version>"));
                return 2;
            }

            Console.Out.WriteLine(ok && library is not null
                ? AxTypeLibraryJson.SerializeResult(library)
                : AxTypeLibraryJson.SerializeError(
                    error ?? "type library could not be read"));
            return 0;
        }
        catch (Exception ex)
        {
            // Last-resort envelope: the host must always get JSON or
            // a clean nonzero exit, never a hang.
            try
            {
                Console.Out.WriteLine(AxTypeLibraryJson.SerializeError(
                    ex.GetType().Name + ": " + ex.Message));
            }
            catch { /* stdout gone; exit code still signals */ }
            return 2;
        }
    }
}

namespace VB7.Compiler
{
    // Linked-source shim: PeBitness.cs (AxProjectBitness.Decide)
    // throws CompileException, defined in Compiler.Core's Ast.cs
    // which the helper deliberately does not link. Same shape, own
    // assembly — the helper never throws it in practice.
    public sealed class CompileException(string message)
        : Exception(message);
}
