namespace VB7.Compiler;

// ---------------------------------------------------------------------
// Bounded recursion helpers (StackOverflow fix, 2026-12-13).
//
// Selecting a DLL/OCX in Add Reference and clicking OK crashed the
// IDE with System.StackOverflowException on Windows. The OK path
// walks type graphs that come from outside files (OCX type-library
// alias/pointer/interface chains, .NET assembly base-type chains
// through sibling dlls) and then raises Changed into refresh
// handlers. None of those walks may recurse without a bound: a
// cyclic or self-referential chain in a real-world OCX/DLL (alias
// to itself, interface implementing itself, base chain cycling
// through sibling assemblies) must terminate by construction,
// because StackOverflowException cannot be caught.
//
// BoundedChain: visited-set + hard depth cap for type-chain walks.
// ChangeGuard: coalescing, bounded change notification — a handler
// that raises Changed again (directly or through a refresh that
// mutates the model) gets at most one queued re-raise per round
// and a hard cap on rounds, instead of unbounded mutual recursion.
// ---------------------------------------------------------------------

/// <summary>Visited-set + depth cap for walking an external type
/// chain (type-library alias/pointer hops, interface inheritance,
/// assembly base types). TryEnter returns false when the key was
/// already visited (cycle) or the depth cap is reached; callers
/// stop the walk and fall back to a safe default.</summary>
internal sealed class BoundedChain
{
    public const int MaxDepth = 32;

    private readonly HashSet<string> _visited =
        new(StringComparer.OrdinalIgnoreCase);
    private int _depth;

    public bool TryEnter(string key)
    {
        if (_depth >= MaxDepth) return false;
        if (!_visited.Add(key)) return false;
        _depth++;
        return true;
    }

    public void Exit() => _depth--;

    public int Depth => _depth;
    public int VisitedCount => _visited.Count;
}

/// <summary>Coalescing bounded change notification. Raise() from
/// inside a handler does not recurse: it queues one more round.
/// A handler that unconditionally re-raises terminates after
/// MaxRounds rounds instead of overflowing the stack; a handler
/// that re-raises once still gets its second notification.</summary>
internal sealed class ChangeGuard
{
    public const int MaxRounds = 16;

    private bool _raising;
    private bool _pending;

    public void Raise(Action? handlers)
    {
        if (handlers is null) return;
        if (_raising)
        {
            _pending = true;
            return;
        }
        _raising = true;
        try
        {
            for (var round = 0; round < MaxRounds; round++)
            {
                _pending = false;
                handlers();
                if (!_pending) break;
            }
            _pending = false;
        }
        finally
        {
            _raising = false;
            _pending = false;
        }
    }
}
