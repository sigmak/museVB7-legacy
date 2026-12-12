namespace VB7.Ide;

// ---------------------------------------------------------------------
// VB6 syntax-highlighting tokenizer (roadmap phase 4). Lossless:
// concatenating every token's Text reproduces the source exactly, so
// the editor can color by token spans without losing a byte.
//
// Choices worth knowing:
//   * Date literals (#1/1/2026#, #12:30:00#) are Number tokens.
//     A bare # is the file-number operator (#1, #f), so #...# only
//     counts as a date when the inside looks date-like (starts with
//     a digit and contains / - or :).
//   * The line-continuation "_" (standalone, surrounded by blanks)
//     is an Operator; "_" inside/starting an identifier is part of
//     that identifier.
//   * Rem starts a comment only at statement position (line start
//     or after ':'), as in VB6; elsewhere it is an identifier.
//   * Type suffixes ride along: Left$ is one Identifier, 1.5! and
//     &HFF& are single Numbers.
//   * Unterminated strings/comments run to end of line/file; the
//     tokenizer never throws (the editor highlights broken code).
// ---------------------------------------------------------------------

public static class VbTokenizer
{
    public enum TokenKind
    {
        Keyword,
        String,
        Comment,
        Number,
        Identifier,
        Operator,
        Whitespace,
    }

    public sealed record Token(
        TokenKind Kind, string Text, int Start, int Length);

    private static readonly HashSet<string> Keywords =
        new(StringComparer.OrdinalIgnoreCase)
        {
            "AddressOf", "Alias", "And", "Append", "As", "Attribute",
            "Base", "Binary", "Boolean", "ByRef", "ByVal", "Byte",
            "Call", "Case", "Class", "Close", "Compare", "Const",
            "Currency", "Date", "Declare", "DefBool", "DefByte",
            "DefCur", "DefDate", "DefDbl", "DefInt", "DefLng",
            "DefObj", "DefSng", "DefStr", "DefVar", "Dim", "Do",
            "Double", "Each", "Else", "ElseIf", "Empty", "End",
            "Enum", "Eqv", "Erase", "Error", "Event", "Exit",
            "Explicit", "False", "For", "Friend", "Function", "Get",
            "Global", "GoSub", "GoTo", "If", "Imp", "Implements",
            "In", "Input", "Integer", "Is", "Let", "Lib", "Like",
            "Lock", "Long", "Loop", "LSet", "Me", "Mod", "New",
            "Next", "Not", "Nothing", "Null", "Object", "On", "Open",
            "Option", "Optional", "Or", "Output", "ParamArray",
            "Preserve", "Print", "Private", "Property", "Public",
            "RaiseEvent", "Random", "ReDim", "Rem", "Resume",
            "Return", "RSet", "Seek", "Select", "Set", "Single",
            "Static", "Step", "Stop", "String", "Sub", "Then", "To",
            "True", "Type", "Unlock", "Until", "Variant", "Wend",
            "While", "With", "WithEvents", "Write", "Xor",
        };

    public static bool IsKeyword(string word) => Keywords.Contains(word);

    public static IReadOnlyList<Token> Tokenize(string source)
    {
        var tokens = new List<Token>();
        var i = 0;
        // True while only blanks have been seen since the last
        // newline or ':' — i.e. at statement position (for Rem).
        var statementStart = true;
        while (i < source.Length)
        {
            var start = i;
            var c = source[i];
            TokenKind kind;
            if (char.IsWhiteSpace(c))
            {
                while (i < source.Length && char.IsWhiteSpace(source[i]))
                {
                    if (source[i] == '\n') statementStart = true;
                    i++;
                }
                kind = TokenKind.Whitespace;
            }
            else if (c == '\'')
            {
                while (i < source.Length && source[i] != '\n') i++;
                kind = TokenKind.Comment;
                statementStart = false;
            }
            else if (c == '"')
            {
                i++;
                while (i < source.Length && source[i] != '\n')
                {
                    if (source[i] == '"')
                    {
                        // Doubled quote inside a string is an escape.
                        if (i + 1 < source.Length && source[i + 1] == '"')
                        {
                            i += 2;
                            continue;
                        }
                        i++;
                        break;
                    }
                    i++;
                }
                kind = TokenKind.String;
                statementStart = false;
            }
            else if (c == '#' && TryScanDateLiteral(source, i, out var dateEnd))
            {
                i = dateEnd;
                kind = TokenKind.Number;
                statementStart = false;
            }
            else if (char.IsDigit(c) ||
                     (c == '.' && i + 1 < source.Length &&
                      char.IsDigit(source[i + 1])) ||
                     (c == '&' && i + 1 < source.Length &&
                      source[i + 1] is 'H' or 'h' or 'O' or 'o'))
            {
                i = ScanNumber(source, i);
                kind = TokenKind.Number;
                statementStart = false;
            }
            else if (c == '_' && IsLineContinuation(source, i))
            {
                i++;
                kind = TokenKind.Operator;
                // Statement continues on the next line; keep
                // statementStart as it was.
            }
            else if (char.IsLetter(c) || c == '_')
            {
                while (i < source.Length &&
                       (char.IsLetterOrDigit(source[i]) || source[i] == '_'))
                    i++;
                var word = source[start..i];
                if (statementStart &&
                    word.Equals("Rem", StringComparison.OrdinalIgnoreCase) &&
                    (i >= source.Length || source[i] is ' ' or '\t' or '\r' or '\n'))
                {
                    while (i < source.Length && source[i] != '\n') i++;
                    kind = TokenKind.Comment;
                }
                else
                {
                    // Type suffix: Left$, Count% (not for keywords).
                    if (i < source.Length && source[i] is '$' or '%' or '&' or '!' or '#' or '@' &&
                        !Keywords.Contains(word))
                        i++;
                    kind = Keywords.Contains(word)
                        ? TokenKind.Keyword
                        : TokenKind.Identifier;
                }
                statementStart = false;
            }
            else if (c == '[')
            {
                // Bracketed identifier: [My Name]
                i++;
                while (i < source.Length && source[i] != ']' &&
                       source[i] != '\n')
                    i++;
                if (i < source.Length && source[i] == ']') i++;
                kind = TokenKind.Identifier;
                statementStart = false;
            }
            else
            {
                // Operators / punctuation; fold the two-char ones.
                if (i + 1 < source.Length &&
                    source.Substring(i, 2) is "<=" or ">=" or "<>" or "+=" or "-=")
                    i += 2;
                else
                    i++;
                kind = TokenKind.Operator;
                statementStart = c == ':';
            }
            tokens.Add(new Token(kind, source[start..i], start, i - start));
        }
        return tokens;
    }

    private static bool IsLineContinuation(string source, int i)
    {
        var beforeOk = i == 0 || source[i - 1] is ' ' or '\t' or '\r' or '\n';
        var afterOk = i + 1 >= source.Length ||
                      source[i + 1] is ' ' or '\t' or '\r' or '\n';
        return beforeOk && afterOk;
    }

    private static bool TryScanDateLiteral(
        string source, int i, out int end)
    {
        end = i;
        var close = source.IndexOf('#', i + 1);
        if (close < 0) return false;
        var inner = source[(i + 1)..close];
        if (inner.Length == 0 || inner.Contains('\n') ||
            !char.IsDigit(inner[0]) ||
            !inner.Any(ch => ch is '/' or '-' or ':') ||
            !inner.All(ch => char.IsDigit(ch) || ch is '/' or '-' or ':' or ' ' or '.'))
            return false;
        end = close + 1;
        return true;
    }

    private static int ScanNumber(string source, int i)
    {
        if (source[i] == '&')
        {
            // &H hex / &O octal, optional & (Long) suffix.
            var hex = source[i + 1] is 'H' or 'h';
            i += 2;
            while (i < source.Length &&
                   (hex ? Uri.IsHexDigit(source[i])
                        : source[i] is >= '0' and <= '7'))
                i++;
            if (i < source.Length && source[i] == '&') i++;
            return i;
        }
        while (i < source.Length && char.IsDigit(source[i])) i++;
        if (i < source.Length && source[i] == '.' &&
            i + 1 < source.Length && char.IsDigit(source[i + 1]))
        {
            i++;
            while (i < source.Length && char.IsDigit(source[i])) i++;
        }
        if (i < source.Length && source[i] is 'E' or 'e')
        {
            var j = i + 1;
            if (j < source.Length && source[j] is '+' or '-') j++;
            if (j < source.Length && char.IsDigit(source[j]))
            {
                i = j;
                while (i < source.Length && char.IsDigit(source[i])) i++;
            }
        }
        if (i < source.Length && source[i] is '%' or '&' or '!' or '#' or '@')
            i++;
        return i;
    }
}
