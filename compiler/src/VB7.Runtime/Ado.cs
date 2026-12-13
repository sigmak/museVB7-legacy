using System.Data;
using System.Reflection;
using System.Text;

namespace VB7.Ado;

// ---------------------------------------------------------------------
// ADO (ADODB) support for VB7, MS-SQL focus.
//
// VB6 code uses the classic objects with no reference needed (the
// compiler maps ADODB.Connection / Recordset / Command / Parameter
// to these built-in types):
//
//   Dim cn As New ADODB.Connection
//   cn.Open "Provider=SQLOLEDB;Data Source=.;Initial Catalog=pubs;" & _
//           "Integrated Security=SSPI"
//   Dim rs As New ADODB.Recordset
//   rs.Open "SELECT * FROM authors", cn, adOpenStatic, adLockOptimistic
//   Do While Not rs.EOF
//       Debug.Print rs.Fields("au_lname").Value
//       rs.MoveNext
//   Loop
//
// Backend: Microsoft.Data.SqlClient, loaded by reflection from the
// application folder at run time. There is deliberately NO
// compile-time package reference here: VB7.Runtime ships with every
// program, and non-database programs must stay light and build
// offline. When a project uses ADODB, vb7c adds the
// Microsoft.Data.SqlClient NuGet package to the generated publish
// project (only then), so the SqlClient dlls land in bin/ beside
// the exe (measured +~7.8MB / 34 files, see DEPLOYMENT.md).
//
// Recordset model: the whole result is materialized in memory
// (client cursor, like adUseClient). That makes MovePrevious /
// RecordCount / AbsolutePosition exact for every cursor type;
// cursorType/lockType are accepted and recorded, and editing
// (AddNew/Update/Delete) writes through with generated
// INSERT/UPDATE/DELETE against the table parsed from the SELECT's
// FROM clause. Limits are documented in README/WINDOWS-CHECKLIST.
// ---------------------------------------------------------------------

/// <summary>One result set materialized by a provider.</summary>
public sealed class AdoTable
{
    public List<string> Columns { get; } = new();
    public List<Type> ColumnTypes { get; } = new();
    public List<object?[]> Rows { get; } = new();
}

/// <summary>A named parameter value passed to a provider.</summary>
public sealed record AdoParam(string Name, object? Value);

/// <summary>Database provider abstraction. The default provider is
/// Microsoft.Data.SqlClient (reflection-loaded); tests inject a fake
/// through <see cref="AdoRuntime.ProviderOverride"/>.</summary>
public interface IAdoProvider
{
    IAdoSession Open(string dotNetConnectionString);
}

public interface IAdoSession : IDisposable
{
    AdoTable Query(string sql, IReadOnlyList<AdoParam> parameters);
    int Execute(string sql, IReadOnlyList<AdoParam> parameters);
    void BeginTransaction();
    void CommitTransaction();
    void RollbackTransaction();
}

public static class AdoRuntime
{
    /// <summary>Test hook: when set, connections open through this
    /// provider instead of SqlClient.</summary>
    public static IAdoProvider? ProviderOverride { get; set; }

    internal static IAdoProvider Provider =>
        ProviderOverride ?? SqlClientProvider.Instance;

    // ADO error numbers (HRESULT-style, as VB6 Err.Number shows).
    internal const int ErrInvalidOperation = unchecked((int)0x800A0E78); // -2146824584 object closed/not open
    internal const int ErrCommandText = unchecked((int)0x80040E14);      // -2147217900 SQL error
    internal const int ErrNoCurrentRecord = unchecked((int)0x800A0BCD);  // -2146825267 BOF/EOF or deleted
    internal const int ErrItemNotFound = unchecked((int)0x800A0CC1);     // -2146825023 field not found
    internal const int ErrProviderNotFound = unchecked((int)0x800A0E7A); // -2146824582 provider not found

    internal static VBRuntimeException Error(int number, string description,
        string source = "ADODB") => new(number, description, source);

    /// <summary>
    /// Translate a VB6/ADO connection string to a SqlClient one:
    /// Provider=SQLOLEDB (and other SQL OLE DB providers) is dropped,
    /// Data Source/Initial Catalog/User ID/Password map to
    /// Server/Database/User Id/Password, Integrated Security=SSPI
    /// becomes Integrated Security=true. ADO defaults to no
    /// encryption, SqlClient 6 defaults to Encrypt=true, so
    /// Encrypt=False is added unless the string says otherwise.
    /// Unknown keys pass through; DSN/File Name are rejected with a
    /// clear error (no ODBC DSN support).
    /// </summary>
    public static string TranslateConnectionString(string adoConnectionString)
    {
        var pairs = ParseConnectionString(adoConnectionString);
        var result = new List<(string Key, string Value)>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Set(string key, string value)
        {
            if (seen.Add(key)) result.Add((key, value));
        }
        foreach (var (rawKey, value) in pairs)
        {
            var key = rawKey.Trim();
            switch (key.ToLowerInvariant())
            {
                case "provider":
                    var provider = value.Trim();
                    if (!provider.StartsWith("SQLOLEDB", StringComparison.OrdinalIgnoreCase) &&
                        !provider.StartsWith("MSOLEDBSQL", StringComparison.OrdinalIgnoreCase) &&
                        !provider.StartsWith("SQLNCLI", StringComparison.OrdinalIgnoreCase) &&
                        provider.Length > 0)
                        throw Error(ErrProviderNotFound,
                            $"ADO provider '{provider}' is not supported. " +
                            "VB7 ADO supports MS-SQL (Provider=SQLOLEDB) only.");
                    break;
                case "data source":
                case "server":
                case "address":
                case "addr":
                case "network address":
                    Set("Server", value); break;
                case "initial catalog":
                case "database":
                    Set("Database", value); break;
                case "user id":
                case "uid":
                    Set("User Id", value); break;
                case "password":
                case "pwd":
                    Set("Password", value); break;
                case "integrated security":
                case "trusted_connection":
                    Set("Integrated Security",
                        value.Trim().Equals("SSPI", StringComparison.OrdinalIgnoreCase) ||
                        value.Trim().Equals("True", StringComparison.OrdinalIgnoreCase) ||
                        value.Trim().Equals("Yes", StringComparison.OrdinalIgnoreCase)
                            ? "true" : "false");
                    break;
                case "persist security info":
                    Set("Persist Security Info", value); break;
                case "connect timeout":
                case "connection timeout":
                    Set("Connect Timeout", value); break;
                case "application name":
                    Set("Application Name", value); break;
                case "encrypt":
                    Set("Encrypt", value); break;
                case "trustservercertificate":
                case "trust server certificate":
                    Set("TrustServerCertificate", value); break;
                case "network library":
                case "net":
                    break; // SqlClient always uses TCP/named pipes by server name
                case "dsn":
                case "file name":
                case "filedsn":
                    throw Error(ErrProviderNotFound,
                        $"ADO connection string key '{key}' is not supported " +
                        "(no ODBC DSN). Use Provider=SQLOLEDB;Data Source=...;" +
                        "Initial Catalog=... instead.");
                default:
                    Set(key, value); break;
            }
        }
        if (!seen.Contains("Encrypt")) Set("Encrypt", "False");
        return string.Join(";", result.Select(p =>
            p.Key + "=" + QuoteValue(p.Value)));
    }

    private static string QuoteValue(string value) =>
        value.Contains(';') || value.Contains('=') || value.Contains('"')
            ? "\"" + value.Replace("\"", "\"\"") + "\""
            : value;

    internal static List<(string Key, string Value)> ParseConnectionString(string text)
    {
        var pairs = new List<(string, string)>();
        var i = 0;
        while (i < text.Length)
        {
            while (i < text.Length && (text[i] == ';' || char.IsWhiteSpace(text[i]))) i++;
            if (i >= text.Length) break;
            var eq = text.IndexOf('=', i);
            if (eq < 0) break;
            var key = text[i..eq].Trim();
            i = eq + 1;
            string value;
            if (i < text.Length && (text[i] == '"' || text[i] == '\''))
            {
                var quote = text[i++];
                var sb = new StringBuilder();
                while (i < text.Length)
                {
                    if (text[i] == quote)
                    {
                        if (i + 1 < text.Length && text[i + 1] == quote)
                        { sb.Append(quote); i += 2; continue; }
                        i++;
                        break;
                    }
                    sb.Append(text[i++]);
                }
                value = sb.ToString();
                while (i < text.Length && text[i] != ';') i++;
            }
            else
            {
                var semi = text.IndexOf(';', i);
                if (semi < 0) semi = text.Length;
                value = text[i..semi].Trim();
                i = semi;
            }
            if (key.Length > 0) pairs.Add((key, value));
        }
        return pairs;
    }

    /// <summary>VB6 ADO uses ? placeholders; SqlClient wants named
    /// parameters. Rewrite ? to @p0, @p1... in order (outside string
    /// literals) and name the parameters to match. Parameters that
    /// already carry an @name keep it.</summary>
    internal static (string Sql, List<AdoParam> Params) BindParameters(
        string sql, IReadOnlyList<Parameter> parameters)
    {
        var bound = new List<AdoParam>();
        var sb = new StringBuilder(sql.Length + 16);
        var positional = 0;
        var inString = false;
        for (var i = 0; i < sql.Length; i++)
        {
            var ch = sql[i];
            if (ch == '\'')
            {
                if (inString && i + 1 < sql.Length && sql[i + 1] == '\'')
                { sb.Append("''"); i++; continue; }
                inString = !inString;
                sb.Append(ch);
                continue;
            }
            if (ch == '?' && !inString)
            {
                var name = "@p" + positional;
                sb.Append(name);
                var value = positional < parameters.Count
                    ? parameters[positional].Value : null;
                bound.Add(new AdoParam(name, value));
                positional++;
                continue;
            }
            sb.Append(ch);
        }
        // Named parameters not consumed positionally.
        for (var i = positional; i < parameters.Count; i++)
        {
            var p = parameters[i];
            var name = p.Name.StartsWith("@") ? p.Name : "@" + p.Name;
            if (bound.All(b => !b.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                bound.Add(new AdoParam(name, p.Value));
        }
        return (sb.ToString(), bound);
    }

    /// <summary>Table name from "SELECT ... FROM [schema].[table] ..."
    /// for generated INSERT/UPDATE/DELETE. Null when not parseable
    /// (joins/subqueries: editing then reports a clear error).</summary>
    internal static string? ParseFromTable(string sql)
    {
        var tokens = sql.Split(new[] { ' ', '\t', '\r', '\n' },
            StringSplitOptions.RemoveEmptyEntries);
        for (var i = 0; i + 1 < tokens.Length; i++)
        {
            if (!tokens[i].Equals("FROM", StringComparison.OrdinalIgnoreCase))
                continue;
            var table = tokens[i + 1].TrimEnd(';');
            if (table.StartsWith("(")) return null;
            // A comma or JOIN right after means more than one table.
            if (table.Contains(',')) return null;
            if (i + 2 < tokens.Length &&
                (tokens[i + 2].StartsWith(",") ||
                 tokens[i + 2].Equals("JOIN", StringComparison.OrdinalIgnoreCase) ||
                 tokens[i + 2].Equals("INNER", StringComparison.OrdinalIgnoreCase) ||
                 tokens[i + 2].Equals("LEFT", StringComparison.OrdinalIgnoreCase) ||
                 tokens[i + 2].Equals("RIGHT", StringComparison.OrdinalIgnoreCase)))
                return null;
            return table;
        }
        return null;
    }
}

// ---------------------------------------------------------------------
// ADODB.Error / Errors
// ---------------------------------------------------------------------

public sealed class Error
{
    public int Number { get; internal set; }
    public string Description { get; internal set; } = "";
    public string Source { get; internal set; } = "";
    public int NativeError { get; internal set; }
    public string SQLState { get; internal set; } = "";
}

public sealed class Errors
{
    private readonly List<Error> _items = new();
    public int Count => _items.Count;
    public Error Item(object index)
    {
        var i = VB.CLng(index);
        if (i < 0 || i >= _items.Count)
            throw AdoRuntime.Error(AdoRuntime.ErrItemNotFound,
                "Item cannot be found in the collection corresponding " +
                "to the requested name or ordinal.");
        return _items[i];
    }
    public void Clear() => _items.Clear();
    internal void Add(Error error) => _items.Add(error);
    internal void SetFrom(VBRuntimeException ex, int nativeError = 0)
    {
        _items.Clear();
        _items.Add(new Error
        {
            Number = ex.Number,
            Description = ex.Message,
            Source = ex.SourceName,
            NativeError = nativeError,
        });
    }
}

// ---------------------------------------------------------------------
// ADODB.Connection
// ---------------------------------------------------------------------

public sealed class Connection
{
    private IAdoSession? _session;
    private int _transactionLevel;

    public string ConnectionString { get; set; } = "";
    public string Provider { get; set; } = "SQLOLEDB";
    public int ConnectionTimeout { get; set; } = 15;
    public int CursorLocation { get; set; } // accepted, client cursor always
    public string DefaultDatabase { get; set; } = "";
    public Errors Errors { get; } = new();

    /// <summary>adStateClosed=0, adStateOpen=1.</summary>
    public int State => _session is null ? 0 : 1;

    public void Open(object? connectionString = null,
        object? userId = null, object? password = null)
    {
        if (_session is not null)
            throw Fail(AdoRuntime.ErrInvalidOperation,
                "Operation is not allowed when the object is open.");
        var text = connectionString is null || connectionString is VB.VBEmpty
            ? ConnectionString
            : VB.CStr(connectionString);
        if (userId is not null && userId is not VB.VBEmpty)
            text += ";User ID=" + VB.CStr(userId);
        if (password is not null && password is not VB.VBEmpty)
            text += ";Password=" + VB.CStr(password);
        ConnectionString = text;
        try
        {
            var dotNet = AdoRuntime.TranslateConnectionString(text);
            _session = AdoRuntime.Provider.Open(dotNet);
            Errors.Clear();
        }
        catch (VBRuntimeException ex)
        {
            Errors.SetFrom(ex);
            throw;
        }
    }

    public void Close()
    {
        _session?.Dispose();
        _session = null;
        _transactionLevel = 0;
    }

    /// <summary>Execute SQL and return a Recordset over the result
    /// (empty for INSERT/UPDATE/DELETE; use RecordsAffected via
    /// Command.Execute or check rs.State). VB6's RecordsAffected
    /// ByRef argument is not supported; documented limit.</summary>
    public Recordset Execute(object commandText)
    {
        var session = RequireOpen();
        var rs = new Recordset { ActiveConnection = this };
        rs.LoadFrom(session, VB.CStr(commandText), Array.Empty<Parameter>());
        return rs;
    }

    public int BeginTrans()
    {
        RequireOpen().BeginTransaction();
        return ++_transactionLevel;
    }

    public void CommitTrans()
    {
        RequireOpen().CommitTransaction();
        if (_transactionLevel > 0) _transactionLevel--;
    }

    public void RollbackTrans()
    {
        RequireOpen().RollbackTransaction();
        if (_transactionLevel > 0) _transactionLevel--;
    }

    internal IAdoSession RequireOpen() => _session ?? throw Fail(
        AdoRuntime.ErrInvalidOperation,
        "Operation is not allowed when the object is closed.");

    internal VBRuntimeException Fail(int number, string description)
    {
        var ex = AdoRuntime.Error(number, description);
        Errors.SetFrom(ex);
        return ex;
    }
}

// ---------------------------------------------------------------------
// ADODB.Field / Fields
// ---------------------------------------------------------------------

public sealed class Field
{
    private readonly Recordset _recordset;
    internal Field(Recordset recordset, int index, string name, Type type)
    {
        _recordset = recordset;
        Index = index;
        Name = name;
        ClrType = type;
    }
    internal int Index { get; }
    internal Type ClrType { get; }
    public string Name { get; }
    /// <summary>ADO DataTypeEnum approximation for common SQL types.</summary>
    public int Type => ClrType.Name switch
    {
        "String" => 202,    // adVarWChar
        "Int32" => 3,       // adInteger
        "Int16" => 2,       // adSmallInt
        "Int64" => 20,      // adBigInt
        "Byte" => 17,       // adUnsignedTinyInt
        "Boolean" => 11,    // adBoolean
        "DateTime" => 135,  // adDBTimeStamp
        "Decimal" => 14,    // adDecimal
        "Double" => 5,      // adDouble
        "Single" => 4,      // adSingle
        "Byte[]" => 204,    // adVarBinary
        "Guid" => 72,       // adGUID
        _ => 12,            // adVariant
    };
    public object? Value
    {
        get => _recordset.GetFieldValue(Index);
        set => _recordset.SetFieldValue(Index, value);
    }
    public int ActualSize => Value is string s ? s.Length : 0;
    public int DefinedSize => 0;
}

public sealed class Fields
{
    private readonly Recordset _recordset;
    internal Fields(Recordset recordset) => _recordset = recordset;
    public int Count => _recordset.FieldCount;
    public Field Item(object index) => _recordset.GetField(index);
}

// ---------------------------------------------------------------------
// ADODB.Recordset
// ---------------------------------------------------------------------

public sealed class Recordset
{
    private AdoTable? _table;
    private string _source = "";
    private Connection? _connection;
    private int _pos;                 // 0..Rows.Count (Count = EOF)
    private object?[]? _editBuffer;   // pending AddNew/modified row
    private bool _adding;
    private string? _fromTable;

    public object? ActiveConnection
    {
        get => _connection;
        set => _connection = value switch
        {
            null => null,
            Connection c => c,
            string s => OpenConnectionString(s),
            _ => throw AdoRuntime.Error(13,
                "Recordset.ActiveConnection: expected ADODB.Connection " +
                "or a connection string"),
        };
    }

    private Connection OpenConnectionString(string text)
    {
        var cn = new Connection();
        cn.Open(text);
        return cn;
    }

    public string Source
    {
        get => _source;
        set => _source = value ?? "";
    }
    public int CursorType { get; set; }   // adOpenForwardOnly=0 default
    public int LockType { get; set; } = 1; // adLockReadOnly=1 default
    public int CursorLocation { get; set; }
    public int State => _table is null ? 0 : 1;
    public Fields Fields => new(this);
    internal int FieldCount => _table?.Columns.Count ?? 0;

    public void Open(object? source = null, object? activeConnection = null,
        object? cursorType = null, object? lockType = null,
        object? options = null)
    {
        if (_table is not null)
            throw AdoRuntime.Error(AdoRuntime.ErrInvalidOperation,
                "Operation is not allowed when the object is open.");
        if (source is not null && source is not VB.VBEmpty)
            _source = VB.CStr(source);
        if (activeConnection is not null && activeConnection is not VB.VBEmpty)
            ActiveConnection = activeConnection;
        if (cursorType is not null && cursorType is not VB.VBEmpty)
            CursorType = VB.CLng(cursorType);
        if (lockType is not null && lockType is not VB.VBEmpty)
            LockType = VB.CLng(lockType);
        if (_connection is null)
            throw AdoRuntime.Error(AdoRuntime.ErrInvalidOperation,
                "Recordset.Open: no ActiveConnection. Pass a connection " +
                "or set rs.ActiveConnection first.");
        LoadFrom(_connection.RequireOpen(), _source,
            Array.Empty<Parameter>());
    }

    internal void LoadFrom(IAdoSession session, string sql,
        IReadOnlyList<Parameter> parameters)
    {
        _source = sql;
        _fromTable = AdoRuntime.ParseFromTable(sql);
        var (boundSql, bound) = AdoRuntime.BindParameters(sql, parameters);
        try
        {
            _table = IsQuery(sql)
                ? session.Query(boundSql, bound)
                : ExecuteAsTable(session, boundSql, bound);
        }
        catch (VBRuntimeException ex)
        {
            _connection?.Errors.SetFrom(ex,
                ex.Data["NativeError"] as int? ?? 0);
            throw;
        }
        _pos = 0;
        _editBuffer = null;
        _adding = false;
    }

    private static bool IsQuery(string sql)
    {
        var t = sql.TrimStart();
        return t.StartsWith("SELECT", StringComparison.OrdinalIgnoreCase) ||
               t.StartsWith("WITH", StringComparison.OrdinalIgnoreCase) ||
               t.StartsWith("EXEC", StringComparison.OrdinalIgnoreCase);
    }

    private static AdoTable ExecuteAsTable(IAdoSession session, string sql,
        List<AdoParam> bound)
    {
        var affected = session.Execute(sql, bound);
        var table = new AdoTable();
        table.Columns.Add("RecordsAffected");
        table.ColumnTypes.Add(typeof(int));
        table.Rows.Add(new object?[] { affected });
        return table;
    }

    public void Close()
    {
        _table = null;
        _pos = 0;
        _editBuffer = null;
        _adding = false;
    }

    public void Requery()
    {
        if (_connection is null || _source.Length == 0)
            throw AdoRuntime.Error(AdoRuntime.ErrInvalidOperation,
                "Recordset.Requery: recordset was not opened from a source.");
        _table = null;
        LoadFrom(_connection.RequireOpen(), _source,
            Array.Empty<Parameter>());
    }

    private AdoTable Table => _table ?? throw AdoRuntime.Error(
        AdoRuntime.ErrInvalidOperation,
        "Operation is not allowed when the object is closed.");

    public bool EOF => _editBuffer is null && _pos >= Table.Rows.Count;
    public bool BOF => _editBuffer is null && Table.Rows.Count == 0
        ? true
        : _editBuffer is null && _pos < 0;

    public int RecordCount => Table.Rows.Count;

    /// <summary>1-based; -1 (adPosUnknown) at BOF/EOF.</summary>
    public int AbsolutePosition
    {
        get => EOF || BOF ? -1 : _pos + 1;
        set
        {
            if (value < 1 || value > Table.Rows.Count)
                throw AdoRuntime.Error(AdoRuntime.ErrNoCurrentRecord,
                    "Recordset.AbsolutePosition out of range.");
            _pos = value - 1;
        }
    }

    public void MoveFirst()
    {
        _pos = 0;
        _editBuffer = null; _adding = false;
    }
    public void MoveLast()
    {
        _pos = Math.Max(0, Table.Rows.Count - 1);
        _editBuffer = null; _adding = false;
    }
    public void MoveNext()
    {
        if (_pos < Table.Rows.Count) _pos++;
        _editBuffer = null; _adding = false;
    }
    public void MovePrevious()
    {
        if (_pos > 0) _pos--;
        _editBuffer = null; _adding = false;
    }
    public void Move(object numRecords)
    {
        var n = VB.CLng(numRecords);
        _pos = Math.Clamp(_pos + n, 0, Table.Rows.Count);
        _editBuffer = null; _adding = false;
    }

    internal Field GetField(object index)
    {
        var table = Table;
        int i;
        if (index is string name)
        {
            i = table.Columns.FindIndex(c =>
                c.Equals(name, StringComparison.OrdinalIgnoreCase));
            if (i < 0)
                throw AdoRuntime.Error(AdoRuntime.ErrItemNotFound,
                    $"Item cannot be found in the collection corresponding " +
                    $"to the requested name or ordinal: '{name}'.");
        }
        else
        {
            i = VB.CLng(index);
            if (i < 0 || i >= table.Columns.Count)
                throw AdoRuntime.Error(AdoRuntime.ErrItemNotFound,
                    "Item cannot be found in the collection corresponding " +
                    "to the requested name or ordinal.");
        }
        return new Field(this, i, table.Columns[i], table.ColumnTypes[i]);
    }

    private object?[] CurrentRow()
    {
        if (_editBuffer is not null) return _editBuffer;
        var table = Table;
        if (_pos < 0 || _pos >= table.Rows.Count)
            throw AdoRuntime.Error(AdoRuntime.ErrNoCurrentRecord,
                "Either BOF or EOF is True, or the current record has " +
                "been deleted. Requested operation requires a current record.");
        return table.Rows[_pos];
    }

    internal object? GetFieldValue(int index) => CurrentRow()[index];

    internal void SetFieldValue(int index, object? value)
    {
        if (_editBuffer is null)
        {
            // Editing the current row: buffer a copy until Update.
            _editBuffer = (object?[])CurrentRow().Clone();
            _adding = false;
        }
        _editBuffer[index] = value is VB.VBEmpty ? null : value;
    }

    public void AddNew(object? fieldList = null, object? values = null)
    {
        var table = Table;
        _editBuffer = new object?[table.Columns.Count];
        _adding = true;
        if (fieldList is not null && fieldList is not VB.VBEmpty &&
            values is not null && values is not VB.VBEmpty)
        {
            var names = ToObjectList(fieldList);
            var vals = ToObjectList(values);
            for (var i = 0; i < Math.Min(names.Count, vals.Count); i++)
                SetFieldValue(GetField(names[i]!).Index, vals[i]);
        }
    }

    private static List<object?> ToObjectList(object value)
    {
        if (value is System.Collections.IEnumerable seq && value is not string)
        {
            var list = new List<object?>();
            foreach (var item in seq) list.Add(item);
            return list;
        }
        return new List<object?> { value };
    }

    public void Update(object? fields = null, object? values = null)
    {
        if (fields is not null && fields is not VB.VBEmpty)
            AddNew(fields, values);
        if (_editBuffer is null) return; // nothing pending: VB6 no-op
        var table = Table;
        var session = RequireSession();
        var from = RequireFromTable("Update");
        var setColumns = new List<int>();
        for (var i = 0; i < table.Columns.Count; i++)
            if (_editBuffer[i] is not null) setColumns.Add(i);
        if (_adding)
        {
            var cols = string.Join(", ",
                setColumns.Select(i => "[" + table.Columns[i] + "]"));
            var marks = string.Join(", ",
                setColumns.Select((_, n) => "@p" + n));
            var sql = $"INSERT INTO {from} ({cols}) VALUES ({marks})";
            var bound = setColumns.Select((col, n) =>
                new AdoParam("@p" + n, _editBuffer[col])).ToList();
            session.Execute(sql, bound);
            table.Rows.Add(_editBuffer);
            _pos = table.Rows.Count - 1;
        }
        else
        {
            var original = table.Rows[_pos];
            var sets = string.Join(", ", setColumns.Select((col, n) =>
                $"[{table.Columns[col]}] = @s{n}"));
            var (where, bound) = WhereOriginal(table, original, "w");
            bound.AddRange(setColumns.Select((col, n) =>
                new AdoParam("@s" + n, _editBuffer[col])));
            var sql = $"UPDATE {from} SET {sets} WHERE {where}";
            if (session.Execute(sql, bound) == 0)
                throw AdoRuntime.Error(AdoRuntime.ErrNoCurrentRecord,
                    "Recordset.Update: the row was changed or deleted " +
                    "by another user (0 rows updated).");
            table.Rows[_pos] = _editBuffer;
        }
        _editBuffer = null;
        _adding = false;
    }

    public void CancelUpdate()
    {
        _editBuffer = null;
        _adding = false;
    }

    public void Delete(object? affectRecords = null)
    {
        var table = Table;
        var original = CurrentRow();
        var session = RequireSession();
        var from = RequireFromTable("Delete");
        var (where, bound) = WhereOriginal(table, original, "w");
        if (session.Execute($"DELETE FROM {from} WHERE {where}", bound) == 0)
            throw AdoRuntime.Error(AdoRuntime.ErrNoCurrentRecord,
                "Recordset.Delete: the row was changed or deleted " +
                "by another user (0 rows deleted).");
        table.Rows.RemoveAt(_pos);
        _editBuffer = null;
        _adding = false;
        if (_pos > table.Rows.Count) _pos = table.Rows.Count;
    }

    // Optimistic-concurrency WHERE over every original non-null
    // column (documented: no primary-key metadata is read).
    private static (string Where, List<AdoParam> Bound) WhereOriginal(
        AdoTable table, object?[] original, string prefix)
    {
        var parts = new List<string>();
        var bound = new List<AdoParam>();
        for (var i = 0; i < table.Columns.Count; i++)
        {
            if (original[i] is null)
            {
                parts.Add($"[{table.Columns[i]}] IS NULL");
            }
            else
            {
                var name = "@" + prefix + bound.Count;
                parts.Add($"[{table.Columns[i]}] = {name}");
                bound.Add(new AdoParam(name, original[i]));
            }
        }
        return (string.Join(" AND ", parts), bound);
    }

    private IAdoSession RequireSession() =>
        _connection?.RequireOpen() ?? throw AdoRuntime.Error(
            AdoRuntime.ErrInvalidOperation,
            "Recordset has no ActiveConnection.");

    private string RequireFromTable(string operation) =>
        _fromTable ?? throw AdoRuntime.Error(
            AdoRuntime.ErrInvalidOperation,
            $"Recordset.{operation}: cannot determine the source table " +
            "from the SELECT (joins/subqueries are not updatable). " +
            "Use Connection.Execute with explicit SQL instead.");

    /// <summary>Snapshot for DataGrid binding (Set grid.DataSource = rs
    /// binds this; it is a copy, edits in the grid do not write back).</summary>
    public DataTable ToDataTable()
    {
        var table = Table;
        var dt = new DataTable();
        foreach (var (name, type) in table.Columns.Zip(table.ColumnTypes))
            dt.Columns.Add(name, type == typeof(object) ? typeof(string) : type);
        foreach (var row in table.Rows)
            dt.Rows.Add(row.Select(v => v ?? DBNull.Value).ToArray());
        return dt;
    }

    /// <summary>adGetRows / GetString basics: tab-separated rows.</summary>
    public string GetString(object? stringFormat = null,
        object? numRows = null, object? columnDelimiter = null,
        object? rowDelimiter = null, object? nullExpr = null)
    {
        var colDelim = columnDelimiter is null or VB.VBEmpty
            ? "\t" : VB.CStr(columnDelimiter);
        var rowDelim = rowDelimiter is null or VB.VBEmpty
            ? "\r\n" : VB.CStr(rowDelimiter);
        var nullText = nullExpr is null or VB.VBEmpty ? "" : VB.CStr(nullExpr);
        var limit = numRows is null or VB.VBEmpty
            ? int.MaxValue : VB.CLng(numRows);
        var sb = new StringBuilder();
        var count = 0;
        while (!EOF && count < limit)
        {
            var row = CurrentRow();
            sb.Append(string.Join(colDelim, row.Select(v =>
                v is null ? nullText : VB.CStr(v))));
            sb.Append(rowDelim);
            MoveNext();
            count++;
        }
        return sb.ToString();
    }
}

// ---------------------------------------------------------------------
// ADODB.Parameter / Parameters / Command
// ---------------------------------------------------------------------

public sealed class Parameter
{
    public string Name { get; set; } = "";
    public int Type { get; set; }
    public int Direction { get; set; } = 1; // adParamInput
    public int Size { get; set; }
    public object? Value { get; set; }
}

public sealed class Parameters
{
    private readonly List<Parameter> _items = new();
    public int Count => _items.Count;
    public Parameter Item(object index)
    {
        if (index is string name)
        {
            var found = _items.FirstOrDefault(p =>
                p.Name.Equals(name, StringComparison.OrdinalIgnoreCase) ||
                p.Name.Equals("@" + name, StringComparison.OrdinalIgnoreCase));
            return found ?? throw AdoRuntime.Error(
                AdoRuntime.ErrItemNotFound,
                $"Parameter '{name}' not found.");
        }
        var i = VB.CLng(index);
        if (i < 0 || i >= _items.Count)
            throw AdoRuntime.Error(AdoRuntime.ErrItemNotFound,
                "Parameter index out of range.");
        return _items[i];
    }
    public void Append(object parameter)
    {
        if (parameter is Parameter p) _items.Add(p);
        else throw AdoRuntime.Error(13,
            "Parameters.Append: expected ADODB.Parameter");
    }
    public void Delete(object index) => _items.Remove(Item(index));
    internal IReadOnlyList<Parameter> All => _items;
}

public sealed class Command
{
    private Connection? _connection;
    public object? ActiveConnection
    {
        get => _connection;
        set => _connection = value switch
        {
            null => null,
            Connection c => c,
            string s => OpenConnectionString(s),
            _ => throw AdoRuntime.Error(13,
                "Command.ActiveConnection: expected ADODB.Connection " +
                "or a connection string"),
        };
    }
    private Connection OpenConnectionString(string text)
    {
        var cn = new Connection();
        cn.Open(text);
        return cn;
    }
    public string CommandText { get; set; } = "";
    public int CommandType { get; set; } = 1; // adCmdText
    public int CommandTimeout { get; set; } = 30;
    public Parameters Parameters { get; } = new();

    public Parameter CreateParameter(object? name = null,
        object? type = null, object? direction = null,
        object? size = null, object? value = null) => new()
    {
        Name = name is null or VB.VBEmpty ? "" : VB.CStr(name),
        Type = type is null or VB.VBEmpty ? 0 : VB.CLng(type),
        Direction = direction is null or VB.VBEmpty ? 1 : VB.CLng(direction),
        Size = size is null or VB.VBEmpty ? 0 : VB.CLng(size),
        Value = value is VB.VBEmpty ? null : value,
    };

    /// <summary>Execute and return a Recordset. For adCmdStoredProc
    /// the CommandText is the procedure name; parameters bind by
    /// name. VB6's RecordsAffected ByRef argument is not supported.</summary>
    public Recordset Execute(object? recordsAffected = null,
        object? parameters = null, object? options = null)
    {
        if (_connection is null)
            throw AdoRuntime.Error(AdoRuntime.ErrInvalidOperation,
                "Command.Execute: no ActiveConnection.");
        var sql = CommandType == 4 // adCmdStoredProc
            ? BuildExecSql()
            : CommandText;
        var rs = new Recordset { ActiveConnection = _connection };
        rs.LoadFrom(_connection.RequireOpen(), sql, Parameters.All);
        return rs;
    }

    private string BuildExecSql()
    {
        var args = Parameters.All.Select(p =>
        {
            var name = p.Name.StartsWith("@") ? p.Name : "@" + p.Name;
            return name + " = " + name;
        });
        return "EXEC " + CommandText +
               (Parameters.Count > 0 ? " " + string.Join(", ", args) : "");
    }
}

// ---------------------------------------------------------------------
// Microsoft.Data.SqlClient backend (reflection-loaded)
// ---------------------------------------------------------------------

internal sealed class SqlClientProvider : IAdoProvider
{
    public static readonly SqlClientProvider Instance = new();
    private static Assembly? _assembly;
    private static readonly object _lock = new();

    internal static Assembly LoadAssembly()
    {
        lock (_lock)
        {
            if (_assembly is not null) return _assembly;
            var beside = Path.Combine(AppContext.BaseDirectory,
                "Microsoft.Data.SqlClient.dll");
            try
            {
                _assembly = File.Exists(beside)
                    ? Assembly.LoadFrom(beside)
                    : Assembly.Load("Microsoft.Data.SqlClient");
            }
            catch (Exception ex)
            {
                throw AdoRuntime.Error(AdoRuntime.ErrProviderNotFound,
                    "Microsoft.Data.SqlClient.dll was not found beside " +
                    "the program. ADODB programs need it in bin/ — vb7c " +
                    "adds the Microsoft.Data.SqlClient NuGet package to " +
                    "the publish project automatically when ADODB is " +
                    "used; rebuild with Make/vb7c. (" + ex.Message + ")");
            }
            return _assembly;
        }
    }

    public IAdoSession Open(string dotNetConnectionString)
    {
        var asm = LoadAssembly();
        var connectionType = asm.GetType(
            "Microsoft.Data.SqlClient.SqlConnection")!;
        var connection = Activator.CreateInstance(connectionType,
            dotNetConnectionString)!;
        try
        {
            connectionType.GetMethod("Open", Type.EmptyTypes)!
                .Invoke(connection, null);
        }
        catch (TargetInvocationException ex)
        {
            throw MapSqlError(ex.InnerException ?? ex);
        }
        return new SqlClientSession(asm, connection);
    }

    internal static VBRuntimeException MapSqlError(Exception ex)
    {
        var type = ex.GetType();
        if (type.Name == "SqlException")
        {
            var number = type.GetProperty("Number")?.GetValue(ex) as int? ?? 0;
            var err = AdoRuntime.Error(AdoRuntime.ErrCommandText,
                ex.Message,
                "Microsoft OLE DB Provider for SQL Server");
            err.Data["NativeError"] = number;
            return err;
        }
        return AdoRuntime.Error(AdoRuntime.ErrCommandText, ex.Message,
            "Microsoft OLE DB Provider for SQL Server");
    }
}

internal sealed class SqlClientSession : IAdoSession
{
    private readonly Assembly _asm;
    private readonly object _connection;
    private object? _transaction;

    public SqlClientSession(Assembly asm, object connection)
    {
        _asm = asm;
        _connection = connection;
    }

    private object CreateCommand(string sql,
        IReadOnlyList<AdoParam> parameters)
    {
        var commandType = _asm.GetType(
            "Microsoft.Data.SqlClient.SqlCommand")!;
        var command = Activator.CreateInstance(commandType, sql,
            _connection, _transaction)!;
        var parametersProp = commandType.GetProperty("Parameters")!
            .GetValue(command)!;
        var addWithValue = parametersProp.GetType().GetMethod(
            "AddWithValue", new[] { typeof(string), typeof(object) })!;
        foreach (var p in parameters)
            addWithValue.Invoke(parametersProp,
                new object?[] { p.Name, p.Value ?? DBNull.Value });
        return command;
    }

    public AdoTable Query(string sql, IReadOnlyList<AdoParam> parameters)
    {
        var command = CreateCommand(sql, parameters);
        try
        {
            var reader = command.GetType()
                .GetMethod("ExecuteReader", Type.EmptyTypes)!
                .Invoke(command, null)!;
            using var disposable = (IDisposable)reader;
            var readerType = reader.GetType();
            var fieldCount = (int)readerType.GetProperty("FieldCount")!
                .GetValue(reader)!;
            var getName = readerType.GetMethod("GetName")!;
            var getFieldType = readerType.GetMethod("GetFieldType")!;
            var isDbNull = readerType.GetMethod("IsDBNull")!;
            var getValue = readerType.GetMethod("GetValue")!;
            var read = readerType.GetMethod("Read", Type.EmptyTypes)!;
            var table = new AdoTable();
            for (var i = 0; i < fieldCount; i++)
            {
                table.Columns.Add((string)getName.Invoke(reader,
                    new object[] { i })!);
                table.ColumnTypes.Add((Type)getFieldType.Invoke(reader,
                    new object[] { i })!);
            }
            while ((bool)read.Invoke(reader, null)!)
            {
                var row = new object?[fieldCount];
                for (var i = 0; i < fieldCount; i++)
                    row[i] = (bool)isDbNull.Invoke(reader,
                        new object[] { i })!
                        ? null
                        : getValue.Invoke(reader, new object[] { i });
                table.Rows.Add(row);
            }
            return table;
        }
        catch (TargetInvocationException ex)
        {
            throw SqlClientProvider.MapSqlError(ex.InnerException ?? ex);
        }
        finally
        {
            (command as IDisposable)?.Dispose();
        }
    }

    public int Execute(string sql, IReadOnlyList<AdoParam> parameters)
    {
        var command = CreateCommand(sql, parameters);
        try
        {
            return (int)command.GetType()
                .GetMethod("ExecuteNonQuery", Type.EmptyTypes)!
                .Invoke(command, null)!;
        }
        catch (TargetInvocationException ex)
        {
            throw SqlClientProvider.MapSqlError(ex.InnerException ?? ex);
        }
        finally
        {
            (command as IDisposable)?.Dispose();
        }
    }

    public void BeginTransaction()
    {
        if (_transaction is not null) return; // nested: level counted by Connection
        _transaction = _connection.GetType()
            .GetMethod("BeginTransaction", Type.EmptyTypes)!
            .Invoke(_connection, null);
    }

    public void CommitTransaction()
    {
        if (_transaction is null) return;
        _transaction.GetType().GetMethod("Commit", Type.EmptyTypes)!
            .Invoke(_transaction, null);
        (_transaction as IDisposable)?.Dispose();
        _transaction = null;
    }

    public void RollbackTransaction()
    {
        if (_transaction is null) return;
        _transaction.GetType().GetMethod("Rollback", Type.EmptyTypes)!
            .Invoke(_transaction, null);
        (_transaction as IDisposable)?.Dispose();
        _transaction = null;
    }

    public void Dispose()
    {
        (_transaction as IDisposable)?.Dispose();
        _transaction = null;
        (_connection as IDisposable)?.Dispose();
    }
}
