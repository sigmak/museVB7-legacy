using System.Text.RegularExpressions;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// Procedure list for the code editor's object/procedure dropdowns
// (the VB6 editor's two combo boxes, Delphi-style). Finds Sub /
// Function / Property Get/Let/Set declarations with any
// Private/Public/Friend/Static prefix combination. Declare
// statements are not procedures and are skipped.
//
// ObjectName/EventName: split on the last '_' only when the suffix
// is a known VB6 event name (Command1_Click -> Command1/Click,
// Form_Load -> Form/Load, Class_Initialize -> Class/Initialize).
// A plain procedure that merely contains an underscore (Calc_Add)
// keeps ObjectName/EventName null. Custom WithEvents handlers whose
// event name is not in the known list therefore also stay plain —
// a deliberate trade-off against mis-grouping ordinary procedures.
// ---------------------------------------------------------------------

public sealed record ProcedureInfo(
    string Name,
    string? ObjectName,
    string? EventName,
    int Line,
    bool IsFunction,
    string Signature);

public static class ProcedureScanner
{
    private static readonly Regex Declaration = new(
        @"^\s*(?:(?:Private|Public|Friend|Static)\s+)*" +
        @"(Sub|Function|Property\s+(?:Get|Let|Set))\s+" +
        @"([A-Za-z_][A-Za-z0-9_]*)",
        RegexOptions.Compiled | RegexOptions.IgnoreCase);

    private static readonly HashSet<string> KnownEvents =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "Activate", "AfterUpdate", "AmbientChanged", "BeforeUpdate",
            "Change", "Click", "DblClick", "Deactivate", "DragDrop",
            "DragOver", "GotFocus", "Initialize", "KeyDown", "KeyPress",
            "KeyUp", "LinkClose", "LinkError", "LinkExecute",
            "LinkNotify", "LinkOpen", "Load", "LostFocus", "MouseDown",
            "MouseMove", "MouseUp", "MouseWheel", "Paint", "QueryUnload",
            "Resize", "RowColChange", "Scroll", "SelChange",
            "Terminate", "Timer", "Unload", "Validate",
        };

    /// <summary>Scan code text; Line is 1-based. Signature is the
    /// declaration line trimmed, trailing comment removed, and
    /// line-continuation lines joined with a space.</summary>
    public static IReadOnlyList<ProcedureInfo> Scan(string code)
    {
        var results = new List<ProcedureInfo>();
        var lines = code.Replace("\r\n", "\n").Split('\n');
        for (var i = 0; i < lines.Length; i++)
        {
            var match = Declaration.Match(lines[i]);
            if (!match.Success) continue;
            var kind = match.Groups[1].Value;
            var name = match.Groups[2].Value;
            var isFunction =
                kind.Equals("Function", StringComparison.OrdinalIgnoreCase) ||
                kind.EndsWith("Get", StringComparison.OrdinalIgnoreCase);

            var signature = StripComment(lines[i]).Trim();
            var j = i;
            while (signature.EndsWith('_') && j + 1 < lines.Length)
            {
                signature = signature[..^1].TrimEnd() + " " +
                            StripComment(lines[++j]).Trim();
            }

            string? objectName = null;
            string? eventName = null;
            var underscore = name.LastIndexOf('_');
            if (underscore > 0 && underscore < name.Length - 1 &&
                KnownEvents.Contains(name[(underscore + 1)..]))
            {
                objectName = name[..underscore];
                eventName = name[(underscore + 1)..];
            }
            results.Add(new ProcedureInfo(name, objectName, eventName,
                i + 1, isFunction, signature));
        }
        return results;
    }

    private static string StripComment(string line)
    {
        var inString = false;
        for (var i = 0; i < line.Length; i++)
        {
            if (line[i] == '"')
            {
                if (inString && i + 1 < line.Length && line[i + 1] == '"')
                    i++;
                else
                    inString = !inString;
            }
            else if (line[i] == '\'' && !inString)
            {
                return line[..i];
            }
        }
        return line;
    }
}
