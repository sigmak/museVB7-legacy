using VB7.Compiler;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// Editor status-bar model (2026-12-13): the VS Code-style segments
// on the document-area status bar under the Form/Code tabs (moved
// out of the IDE-global bar the same day) — Ln/Col (+ selection),
// Insert/Overwrite, line endings, encoding, language. Pure text
// math here so it is headless-tested; MainForm only renders it.
//
// Column is the *visual* column: a tab advances to the next tab
// stop (width 4, matching the editor's Tab = 4 spaces), so the
// number matches what the eye sees in legacy tab-indented code.
// (VS Code counts a tab as one character; visual is more useful
// next to a line-number gutter.)
// ---------------------------------------------------------------------

public static class EditorStatus
{
    public const int TabWidth = 4;

    /// <summary>1-based line and visual column of a caret index in
    /// text (any line-ending style; index clamped). A caret inside
    /// a "\r\n" pair reports the end of that line.</summary>
    public static (int Line, int Column) CaretPosition(
        string text, int index)
    {
        index = Math.Clamp(index, 0, text.Length);
        var line = 1;
        var column = 1;
        for (var i = 0; i < index; i++)
        {
            var ch = text[i];
            if (ch == '\n')
            {
                line++;
                column = 1;
            }
            else if (ch == '\r')
            {
                // Part of CRLF (the \n advances the line) or a lone
                // old-Mac break: only the lone one counts here, and
                // a caret between \r and \n stays at line end.
                if (i + 1 >= text.Length || text[i + 1] != '\n')
                {
                    line++;
                    column = 1;
                }
            }
            else if (ch == '\t')
            {
                column += TabWidth - (column - 1) % TabWidth;
            }
            else
            {
                column++;
            }
        }
        return (line, column);
    }

    /// <summary>Selected character count the way VS Code reports it:
    /// each line break counts once, whatever its stored form.</summary>
    public static int SelectedCharCount(string selectedText) =>
        SourceText.Normalize(selectedText).Length;

    /// <summary>"Ln 12, Col 5", plus " (10 selected)" when a
    /// selection exists.</summary>
    public static string CaretSegment(
        int line, int column, int selectedChars) =>
        $"Ln {line}, Col {column}" +
        (selectedChars > 0 ? $" ({selectedChars} selected)" : "");

    public static string InsertSegment(bool overwrite) =>
        overwrite ? "Overwrite" : "Insert";

    /// <summary>All right-side segments for one document state, in
    /// display order. Code-only segments (caret, insert mode,
    /// language) are omitted on the Design tab; encoding and line
    /// endings describe the file itself and always show.</summary>
    public static IReadOnlyList<string> Segments(
        bool designTab, int line, int column, int selectedChars,
        bool overwrite, SourceFormat format)
    {
        var segments = new List<string>();
        if (!designTab)
        {
            segments.Add(CaretSegment(line, column, selectedChars));
            segments.Add(InsertSegment(overwrite));
        }
        segments.Add(format.LineEndingLabel);
        segments.Add(format.EncodingLabel);
        if (!designTab)
            segments.Add("VB6");
        return segments;
    }
}
