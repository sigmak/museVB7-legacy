namespace VB7;

/// <summary>
/// A VB6 run-time error as a .NET exception. Generated code throws
/// these (or the runtime maps .NET exceptions to them via
/// <see cref="VB.MapError"/>); On Error handlers catch them and read
/// the global <see cref="VB.Err"/> object, exactly like VB6.
/// </summary>
public sealed class VBRuntimeException : Exception
{
    public int Number { get; }
    public string SourceName { get; }

    public VBRuntimeException(int number, string? description = null, string source = "")
        : base(description ?? VBErrorDescriptions.Lookup(number))
    {
        Number = number;
        SourceName = source;
    }
}

/// <summary>The VB6 Err object (global, like VB6).</summary>
public sealed class VBErrObject
{
    public int Number { get; set; }
    public string Description { get; set; } = "";
    public string Source { get; set; } = "";

    // No Win32 API calls in compiled code yet (Declare -> P/Invoke is a
    // later phase), so this is always 0, same as the interpreter.
    public int LastDllError => 0;

    public void Clear()
    {
        Number = 0;
        Description = "";
        Source = "";
    }

    public void Raise(object? number, object? source = null, object? description = null)
    {
        var n = VB.CLng(number);
        throw new VBRuntimeException(
            n,
            description is null ? VBErrorDescriptions.Lookup(n) : VB.CStr(description),
            source is null ? "" : VB.CStr(source));
    }

    public void Set(VBRuntimeException ex)
    {
        Number = ex.Number;
        Description = ex.Message;
        Source = ex.SourceName;
    }
}

public static class VBErrorDescriptions
{
    public static string Lookup(int number) => number switch
    {
        3 => "Return without GoSub",
        5 => "Invalid procedure call or argument",
        6 => "Overflow",
        7 => "Out of memory",
        9 => "Subscript out of range",
        10 => "This array is fixed or temporarily locked",
        11 => "Division by zero",
        13 => "Type mismatch",
        14 => "Out of string space",
        16 => "Expression too complex",
        17 => "Can't perform requested operation",
        18 => "User interrupt occurred",
        20 => "Resume without error",
        28 => "Out of stack space",
        35 => "Sub, Function, or Property not defined",
        47 => "Too many DLL application clients",
        48 => "Error in loading DLL",
        49 => "Bad DLL calling convention",
        51 => "Internal error",
        52 => "Bad file name or number",
        53 => "File not found",
        54 => "Bad file mode",
        55 => "File already open",
        57 => "Device I/O error",
        58 => "File already exists",
        59 => "Bad record length",
        61 => "Disk full",
        62 => "Input past end of file",
        63 => "Bad record number",
        67 => "Too many files",
        68 => "Device unavailable",
        70 => "Permission denied",
        71 => "Disk not ready",
        74 => "Can't rename with different drive",
        75 => "Path/File access error",
        76 => "Path not found",
        91 => "Object variable or With block variable not set",
        92 => "For loop not initialized",
        93 => "Invalid pattern string",
        94 => "Invalid use of Null",
        424 => "Object required",
        429 => "Object can't be created",
        438 => "Object doesn't support this property or method",
        440 => "Automation error",
        450 => "Wrong number of arguments or invalid property assignment",
        461 => "Method or data member not found",
        _ => number >= 513 ? "Application-defined or object-defined error" : $"Run-time error '{number}'",
    };
}
