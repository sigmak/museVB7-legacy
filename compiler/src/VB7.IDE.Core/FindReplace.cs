namespace VB7.Ide;

// ---------------------------------------------------------------------
// Editor find/replace primitives. Whole-word boundaries are VB6
// identifier characters ([A-Za-z0-9_]), so searching "cmd" whole-word
// does not match inside "cmdAdd" or "cmd_Add".
// ---------------------------------------------------------------------

public static class FindReplace
{
    /// <summary>
    /// Index of the next match at or after startIndex, or -1.
    /// Does NOT wrap around — the caller wraps (search again from 0)
    /// so it can tell the user "search wrapped". An empty search
    /// string never matches.
    /// </summary>
    public static int FindNext(string text, string search, int startIndex,
        bool matchCase, bool wholeWord)
    {
        if (search.Length == 0 || text.Length == 0) return -1;
        var comparison = matchCase
            ? StringComparison.Ordinal
            : StringComparison.OrdinalIgnoreCase;
        var index = Math.Clamp(startIndex, 0, text.Length);
        while (index <= text.Length - search.Length)
        {
            var found = text.IndexOf(search, index, comparison);
            if (found < 0) return -1;
            if (!wholeWord || IsWholeWord(text, found, search.Length))
                return found;
            index = found + 1;
        }
        return -1;
    }

    /// <summary>Replace every non-overlapping match; returns the new
    /// text and how many replacements were made.</summary>
    public static (string Text, int Count) ReplaceAll(string text,
        string search, string replacement, bool matchCase, bool wholeWord)
    {
        if (search.Length == 0) return (text, 0);
        var result = new System.Text.StringBuilder();
        var count = 0;
        var index = 0;
        while (true)
        {
            var found = FindNext(text, search, index, matchCase, wholeWord);
            if (found < 0) break;
            result.Append(text, index, found - index);
            result.Append(replacement);
            index = found + search.Length;
            count++;
        }
        result.Append(text, index, text.Length - index);
        return (result.ToString(), count);
    }

    private static bool IsWholeWord(string text, int start, int length)
    {
        var beforeOk = start == 0 || !IsWordChar(text[start - 1]);
        var end = start + length;
        var afterOk = end >= text.Length || !IsWordChar(text[end]);
        return beforeOk && afterOk;
    }

    private static bool IsWordChar(char c) =>
        char.IsLetterOrDigit(c) || c == '_';
}
