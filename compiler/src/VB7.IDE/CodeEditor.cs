using VB7.Designer;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// Lightweight VB6 code editor (roadmap phase 4).
//
// Why hand-rolled on RichTextBox instead of a heavy editor dependency
// (AvalonEdit is WPF-only; ScintillaNET drags a native DLL and its
// own theming): VB7's whole point is a small, fast, framework-
// dependent tool, and the editor needs are modest — syntax colors
// from the headless VbTokenizer, a line-number gutter, Tab/indent,
// find/replace. RichTextBox gives native undo/selection/clipboard
// for free. Known costs, accepted for v1: coloring works by setting
// SelectionColor per token (full highlight on load; on edit only the
// changed lines are recolored — VB strings/comments never span
// lines, so per-line recoloring is exact), no folding/minimap/
// IntelliSense, and current-line indication lives in the gutter
// (accent line number) rather than a full-line background, which
// would fight token colors and the selection.
//
// Text is exposed normalized to "\n"; the RichTextBox holds "\r\n".
// ---------------------------------------------------------------------

internal sealed class CodeEditor : Panel
{
    private readonly RichTextBox _text = new();
    private readonly Panel _gutter = new();
    private string _previousText = "";
    private bool _loading;
    private bool _highlighting;

    private static readonly Color KeywordColor =
        Color.FromArgb(0x1D, 0x4E, 0xD8);   // blue
    private static readonly Color StringColor =
        Color.FromArgb(0x9A, 0x34, 0x12);   // dark red / brown
    private static readonly Color CommentColor =
        Color.FromArgb(0x15, 0x80, 0x3D);   // green
    private static readonly Color NumberColor =
        Color.FromArgb(0x7C, 0x3A, 0xED);   // purple

    /// <summary>User edited the text (not a programmatic load).</summary>
    public event Action? TextEdited;

    /// <summary>Caret/selection moved (status bar, procedure combos).</summary>
    public event Action? CaretMoved;

    /// <summary>Insert/Overwrite toggled with the Insert key
    /// (status bar segment; the shell mirrors the mode across
    /// documents).</summary>
    public event Action? OverwriteModeChanged;

    /// <summary>Overwrite typing mode: typed characters replace
    /// the character after the caret (except at line end, where
    /// they insert). Toggled by the Insert key or the status-bar
    /// segment. The RichTextBox caret shape does not change; the
    /// status bar is the indicator.</summary>
    public bool OverwriteMode { get; set; }

    public CodeEditor()
    {
        BackColor = Theme.Surface;
        Font = Theme.Ui;

        _gutter.Width = 52;
        _gutter.Dock = DockStyle.Left;
        _gutter.BackColor = Theme.Background;
        _gutter.Paint += PaintGutter;

        _text.Dock = DockStyle.Fill;
        _text.Font = new Font("Consolas", 10f);
        _text.ForeColor = Theme.Text;
        _text.BackColor = Theme.Surface;
        _text.BorderStyle = BorderStyle.None;
        _text.WordWrap = false;
        _text.ScrollBars = RichTextBoxScrollBars.Both;
        _text.AcceptsTab = true;
        _text.DetectUrls = false;
        _text.AutoWordSelection = false;
        _text.HideSelection = false;
        _text.TextChanged += OnTextChanged;
        _text.SelectionChanged += (_, _) =>
        {
            if (_highlighting || _loading) return;
            _gutter.Invalidate();
            CaretMoved?.Invoke();
        };
        _text.VScroll += (_, _) => _gutter.Invalidate();
        _text.HScroll += (_, _) => _gutter.Invalidate();
        _text.Resize += (_, _) => _gutter.Invalidate();
        _text.KeyDown += OnKeyDown;
        _text.KeyPress += OnKeyPress;

        Controls.Add(_text);
        Controls.Add(_gutter);
    }

    public RichTextBox Inner => _text;

    /// <summary>Editor text, normalized to "\n" line endings.</summary>
    public string CodeText
    {
        get => Normalize(_text.Text);
        set => LoadText(value);
    }

    private static string Normalize(string text) =>
        text.Replace("\r\n", "\n").Replace('\r', '\n');

    private void LoadText(string text)
    {
        _loading = true;
        try
        {
            _text.Text = Normalize(text).Replace("\n", "\r\n");
            _previousText = _text.Text;
            HighlightRange(0, _text.TextLength);
            _text.SelectionStart = 0;
            _text.SelectionLength = 0;
        }
        finally
        {
            _loading = false;
        }
        _gutter.Invalidate();
    }

    public int CaretLine =>
        _text.GetLineFromCharIndex(_text.SelectionStart) + 1;

    public int CaretColumn
    {
        get
        {
            var lineStart = _text.GetFirstCharIndexOfCurrentLine();
            return _text.SelectionStart - lineStart + 1;
        }
    }

    public int LineCount => Math.Max(1, _text.Lines.Length);

    /// <summary>Status-bar caret info: 1-based line, visual column
    /// (tab stops of 4), selected character count.</summary>
    public (int Line, int Column, int SelectedChars) CaretStatus
    {
        get
        {
            var (line, column) = EditorStatus.CaretPosition(
                _text.Text, _text.SelectionStart);
            return (line, column,
                EditorStatus.SelectedCharCount(_text.SelectedText));
        }
    }

    /// <summary>Move the caret to a 1-based line/column and scroll
    /// it into view.</summary>
    public void JumpToLine(int line, int column = 1)
    {
        line = Math.Clamp(line, 1, LineCount);
        var index = _text.GetFirstCharIndexFromLine(line - 1);
        if (index < 0) index = _text.TextLength;
        var lineText = LineText(line);
        index += Math.Clamp(column - 1, 0, lineText.Length);
        _text.SelectionStart = Math.Min(index, _text.TextLength);
        _text.SelectionLength = 0;
        _text.ScrollToCaret();
        _gutter.Invalidate();
    }

    /// <summary>Select the first occurrence of text (handler names),
    /// searching from the top; false when not found.</summary>
    public bool JumpToText(string needle)
    {
        var index = _text.Text.IndexOf(needle,
            StringComparison.OrdinalIgnoreCase);
        if (index < 0) return false;
        _text.SelectionStart = index;
        _text.SelectionLength = needle.Length;
        _text.ScrollToCaret();
        _gutter.Invalidate();
        return true;
    }

    /// <summary>Select needle on a specific 1-based line (handler
    /// definition line, not an earlier call site).</summary>
    public bool SelectTextOnLine(int line, string needle)
    {
        var index = _text.GetFirstCharIndexFromLine(
            Math.Clamp(line, 1, LineCount) - 1);
        if (index < 0) return false;
        var lineText = LineText(line);
        var at = lineText.IndexOf(needle,
            StringComparison.OrdinalIgnoreCase);
        if (at < 0) return false;
        _text.SelectionStart = index + at;
        _text.SelectionLength = needle.Length;
        _text.ScrollToCaret();
        _gutter.Invalidate();
        return true;
    }

    public new void Focus() => _text.Focus();

    private string LineText(int line1Based)
    {
        var lines = _text.Lines;
        return line1Based >= 1 && line1Based <= lines.Length
            ? lines[line1Based - 1] : "";
    }

    // ---- syntax highlighting -------------------------------------------

    private void OnTextChanged(object? sender, EventArgs e)
    {
        if (_loading) return;
        var current = _text.Text;
        // Recolor only the changed lines: find the differing span
        // against the previous text, expand to line boundaries.
        var prefix = 0;
        var maxPrefix = Math.Min(_previousText.Length, current.Length);
        while (prefix < maxPrefix &&
               _previousText[prefix] == current[prefix])
            prefix++;
        var suffix = 0;
        while (suffix < maxPrefix - prefix &&
               _previousText[_previousText.Length - 1 - suffix] ==
               current[current.Length - 1 - suffix])
            suffix++;
        var start = prefix;
        while (start > 0 && current[start - 1] != '\n') start--;
        var end = current.Length - suffix;
        while (end < current.Length && current[end] != '\n') end++;
        _previousText = current;
        if (end > start) HighlightRange(start, end - start);
        _gutter.Invalidate();
        TextEdited?.Invoke();
    }

    private void HighlightRange(int start, int length)
    {
        if (length <= 0 || _text.TextLength == 0) return;
        start = Math.Clamp(start, 0, _text.TextLength);
        length = Math.Min(length, _text.TextLength - start);
        var savedStart = _text.SelectionStart;
        var savedLength = _text.SelectionLength;
        _highlighting = true;
        try
        {
            // Reset the range, then color non-default tokens in it.
            _text.Select(start, length);
            _text.SelectionColor = Theme.Text;
            _text.SelectionBackColor = Theme.Surface;
            // Tokenize just this range: it is line-aligned and VB
            // strings/comments never span lines, so token state at
            // the range start is clean.
            var rangeText = _text.Text.Substring(start, length);
            foreach (var raw in VbTokenizer.Tokenize(rangeText))
            {
                var token = raw with { Start = raw.Start + start };
                var color = token.Kind switch
                {
                    VbTokenizer.TokenKind.Keyword => KeywordColor,
                    VbTokenizer.TokenKind.String => StringColor,
                    VbTokenizer.TokenKind.Comment => CommentColor,
                    VbTokenizer.TokenKind.Number => NumberColor,
                    _ => (Color?)null,
                };
                if (color is null) continue;
                var tokenStart = Math.Max(token.Start, start);
                var tokenEnd = Math.Min(token.Start + token.Length,
                    start + length);
                _text.Select(tokenStart, tokenEnd - tokenStart);
                _text.SelectionColor = color.Value;
            }
        }
        finally
        {
            _text.Select(
                Math.Min(savedStart, _text.TextLength),
                Math.Min(savedLength,
                    Math.Max(0, _text.TextLength - savedStart)));
            _highlighting = false;
        }
    }

    // ---- gutter ----------------------------------------------------------

    private void PaintGutter(object? sender, PaintEventArgs e)
    {
        var g = e.Graphics;
        using var borderPen = new Pen(Theme.Border);
        g.DrawLine(borderPen, _gutter.Width - 1, 0,
            _gutter.Width - 1, _gutter.Height);
        if (_text.TextLength == 0 && LineCount <= 1)
        {
            DrawLineNumber(g, 1, 2, current: true);
            return;
        }
        var firstChar = _text.GetCharIndexFromPosition(new Point(2, 2));
        var firstLine = _text.GetLineFromCharIndex(firstChar) + 1;
        var currentLine = CaretLine;
        for (var line = firstLine; line <= LineCount; line++)
        {
            var index = _text.GetFirstCharIndexFromLine(line - 1);
            if (index < 0) break;
            var y = _text.GetPositionFromCharIndex(index).Y;
            if (y > _gutter.Height) break;
            if (y + _text.Font.Height < 0) continue;
            DrawLineNumber(g, line, y, line == currentLine);
        }
    }

    private void DrawLineNumber(Graphics g, int line, int y, bool current)
    {
        var font = current ? Theme.UiBold : Theme.UiSmall;
        var color = current ? Theme.Accent : Theme.Muted;
        if (current)
        {
            using var brush = new SolidBrush(Theme.AccentSoft);
            g.FillRectangle(brush, 0, y, _gutter.Width - 1,
                _text.Font.Height);
        }
        TextRenderer.DrawText(g, line.ToString(), font,
            new Rectangle(0, y + 1, _gutter.Width - 8, _text.Font.Height),
            color, TextFormatFlags.Right | TextFormatFlags.Top);
    }

    // ---- Tab / indent / auto-indent --------------------------------------

    private void OnKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.KeyCode == Keys.Insert && !e.Control && !e.Shift &&
            !e.Alt)
        {
            e.SuppressKeyPress = true;
            OverwriteMode = !OverwriteMode;
            OverwriteModeChanged?.Invoke();
        }
        else if (e.KeyCode == Keys.Tab)
        {
            e.SuppressKeyPress = true;
            var multiLine = _text.SelectionLength > 0 &&
                _text.SelectedText.Contains('\n');
            if (e.Shift)
                IndentSelection(outdent: true);
            else if (multiLine)
                IndentSelection(outdent: false);
            else
                _text.SelectedText = "    ";
        }
        else if (e.KeyCode == Keys.Enter && !e.Control && !e.Alt)
        {
            e.SuppressKeyPress = true;
            _text.SelectedText = "\r\n" + NextLineIndent();
        }
    }

    /// <summary>Auto-indent (basic): keep the current line's indent,
    /// +4 after block openers (Sub/Function/Property/If…Then/For/Do/
    /// While/Select/With/Class/Type/Enum/Else/ElseIf/Case). Closer
    /// lines (End/Next/Loop/Wend/Else/Case) are dedented as they are
    /// typed — see OnKeyPress.</summary>
    private string NextLineIndent()
    {
        var line = LineText(CaretLine);
        var indent = line[..(line.Length - line.TrimStart().Length)];
        var trimmed = line.Trim();
        if (IsBlockOpener(trimmed)) indent += "    ";
        return indent;
    }

    private static bool IsBlockOpener(string trimmed)
    {
        // Strip a trailing comment for the Then check (naive: a '
        // inside a string literal would confuse this — acceptable
        // for basic auto-indent).
        var code = trimmed;
        var comment = code.IndexOf('\'');
        if (comment >= 0) code = code[..comment].TrimEnd();
        var lower = code.ToLowerInvariant();
        if (lower.EndsWith(" then", StringComparison.Ordinal) ||
            lower == "else" ||
            lower.StartsWith("elseif ", StringComparison.Ordinal) ||
            lower.StartsWith("case ", StringComparison.Ordinal) ||
            lower == "case else")
            return true;
        foreach (var opener in new[]
                 {
                     "sub ", "function ", "property ", "for ", "do",
                     "while ", "select ", "with ", "class ", "type ",
                     "enum", "private sub ", "public sub ",
                     "private function ", "public function ",
                     "private property ", "public property ",
                     "friend sub ", "friend function ",
                     "static sub ", "static function ",
                     "for each ",
                 })
        {
            if (lower == opener.TrimEnd() ||
                lower.StartsWith(opener, StringComparison.Ordinal))
                return true;
        }
        return false;
    }

    /// <summary>Dedent a closer line as its keyword is finished:
    /// typing the space after End/Next/Loop/Wend/Else/ElseIf/Case at
    /// the start of an indented line removes one indent level.</summary>
    private void OnKeyPress(object? sender, KeyPressEventArgs e)
    {
        // Overwrite mode: select the next character so the typed
        // one replaces it. Never eats a line break (typing at line
        // end inserts, like every modern editor).
        if (OverwriteMode && _text.SelectionLength == 0 &&
            !char.IsControl(e.KeyChar) &&
            _text.SelectionStart < _text.TextLength &&
            _text.Text[_text.SelectionStart] is not ('\r' or '\n'))
        {
            _text.SelectionLength = 1;
        }
        if (e.KeyChar != ' ' || _text.SelectionLength > 0) return;
        var lineStart = _text.GetFirstCharIndexOfCurrentLine();
        var beforeCaret = _text.Text[lineStart.._text.SelectionStart];
        var word = beforeCaret.Trim();
        if (word.Length == beforeCaret.Length) return; // no indent
        var isCloser = new[]
            { "End", "Next", "Loop", "Wend", "Else", "ElseIf", "Case" }
            .Any(k => word.Equals(k, StringComparison.OrdinalIgnoreCase));
        if (!isCloser) return;
        var indent = beforeCaret.Length - word.Length;
        var remove = Math.Min(4, indent);
        if (remove == 0) return;
        var caret = _text.SelectionStart;
        _text.Select(lineStart, remove);
        _text.SelectedText = "";
        _text.SelectionStart = caret - remove;
        // The space itself is then inserted by the control.
    }

    private void IndentSelection(bool outdent)
    {
        var startLine = _text.GetLineFromCharIndex(
            _text.SelectionStart) + 1;
        var endIndex = _text.SelectionStart + _text.SelectionLength;
        var endLine = _text.GetLineFromCharIndex(
            Math.Max(_text.SelectionStart, endIndex - 1)) + 1;
        // Bottom-up so earlier line offsets stay valid.
        for (var line = endLine; line >= startLine; line--)
        {
            var lineStart = _text.GetFirstCharIndexFromLine(line - 1);
            if (lineStart < 0) continue;
            if (!outdent)
            {
                _text.Select(lineStart, 0);
                _text.SelectedText = "    ";
            }
            else
            {
                var text = LineText(line);
                var remove = 0;
                while (remove < Math.Min(4, text.Length) &&
                       text[remove] == ' ')
                    remove++;
                if (remove > 0)
                {
                    _text.Select(lineStart, remove);
                    _text.SelectedText = "";
                }
            }
        }
        // Reselect the affected lines in full.
        var newStart = _text.GetFirstCharIndexFromLine(startLine - 1);
        var lastStart = _text.GetFirstCharIndexFromLine(endLine - 1);
        if (newStart >= 0 && lastStart >= 0)
        {
            var newEnd = lastStart + LineText(endLine).Length;
            _text.Select(newStart, Math.Max(0, newEnd - newStart));
        }
        _text.Focus();
    }

    // ---- find / replace (core logic in VB7.IDE.Core.FindReplace) ---------

    /// <summary>Find the next match from the caret, wrapping once.
    /// Selects it (visible even while the find dialog has focus:
    /// HideSelection is off). False when there is no match.</summary>
    public bool FindNext(string search, bool matchCase, bool wholeWord)
    {
        if (search.Length == 0) return false;
        var text = _text.Text;
        var start = _text.SelectionStart +
                    (_text.SelectionLength > 0 ? _text.SelectionLength : 0);
        var index = FindReplace.FindNext(text, search, start,
            matchCase, wholeWord);
        if (index < 0 && start > 0)
            index = FindReplace.FindNext(text, search, 0,
                matchCase, wholeWord);
        if (index < 0) return false;
        _text.SelectionStart = index;
        _text.SelectionLength = search.Length;
        _text.ScrollToCaret();
        _gutter.Invalidate();
        return true;
    }

    /// <summary>Replace the current selection when it is a match,
    /// then find the next one. Returns false when the selection was
    /// not a match (it just finds the next match instead).</summary>
    public bool ReplaceCurrent(string search, string replacement,
        bool matchCase, bool wholeWord)
    {
        if (search.Length == 0) return false;
        var isMatch = _text.SelectionLength == search.Length &&
            FindReplace.FindNext(_text.Text, search,
                _text.SelectionStart, matchCase, wholeWord) ==
            _text.SelectionStart;
        if (!isMatch)
        {
            FindNext(search, matchCase, wholeWord);
            return false;
        }
        _text.SelectedText = replacement;
        FindNext(search, matchCase, wholeWord);
        return true;
    }

    /// <summary>Replace every match; returns the count.</summary>
    public int ReplaceAll(string search, string replacement,
        bool matchCase, bool wholeWord)
    {
        if (search.Length == 0) return 0;
        var caret = _text.SelectionStart;
        var (text, count) = FindReplace.ReplaceAll(
            CodeText, search, replacement, matchCase, wholeWord);
        if (count == 0) return 0;
        CodeText = text;
        _text.SelectionStart = Math.Min(caret, _text.TextLength);
        _text.SelectionLength = 0;
        TextEdited?.Invoke();
        return count;
    }
}
