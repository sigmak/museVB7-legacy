using System.Collections;
using System.Net.Http;
using System.Reflection;
using System.Text;
using System.Text.Json;

namespace VB7;

/// <summary>
/// .NET interop support for compiled VB6 code.
///
/// The compiler lowers DotNet.Call/New/Invoke/CallGeneric with
/// string-literal type names to direct C# calls at compile time — no
/// reflection, no trim descriptor (the M7 problem disappears). This
/// file holds only:
///  - JsonSerialize/JsonDeserialize (reflection-free writer/reader),
///  - HttpGet/HttpPost (synchronous, errors as Err 440),
///  - a reflection fallback for type names assembled at run time
///    (variables/concatenation), preserving interpreter behavior:
///    System.* allow-list, Err 429 unknown/disallowed type,
///    438 unknown member, 450 bad arguments, 440 other failures.
/// </summary>
public static class VBNet
{
    // ---- JSON ---------------------------------------------------------
    public static string JsonSerialize(object? value)
    {
        using var stream = new MemoryStream();
        using (var writer = new Utf8JsonWriter(stream))
            WriteJson(writer, value);
        return Encoding.UTF8.GetString(stream.ToArray());
    }

    private static void WriteJson(Utf8JsonWriter writer, object? value)
    {
        switch (value)
        {
            case null: writer.WriteNullValue(); return;
            case string s: writer.WriteStringValue(s); return;
            case bool b: writer.WriteBooleanValue(b); return;
            case DateTime dt: writer.WriteStringValue(dt.ToString("yyyy-MM-ddTHH:mm:ss")); return;
            case byte or short or int or long:
                writer.WriteNumberValue(Convert.ToInt64(value)); return;
            case float or double or decimal:
                writer.WriteNumberValue(VB.ToDouble(value)); return;
            case IDictionary dict:
                writer.WriteStartObject();
                foreach (DictionaryEntry entry in dict)
                {
                    writer.WritePropertyName(VB.CStr(entry.Key));
                    WriteJson(writer, entry.Value);
                }
                writer.WriteEndObject();
                return;
            case IEnumerable seq:
                writer.WriteStartArray();
                foreach (var item in seq) WriteJson(writer, item);
                writer.WriteEndArray();
                return;
            default:
                // Arbitrary object properties are not serialized (same
                // limit as the AOT-era interpreter): Err 440.
                throw new VBRuntimeException(440,
                    $"JsonSerialize does not support {value.GetType().FullName}");
        }
    }

    /// <summary>Deserialize to a VB6 array (JSON array / List&lt;T&gt; /
    /// T[] target), so UBound/arr(i) work as in the interpreter.</summary>
    public static VBArray<T> JsonDeserializeArray<T>(object? json)
    {
        using var doc = ParseJson(json);
        if (doc.RootElement.ValueKind != JsonValueKind.Array)
            throw new VBRuntimeException(440, "JsonDeserialize expected a JSON array");
        var items = doc.RootElement.EnumerateArray()
            .Select(e => ConvertElement<T>(e)).ToList();
        var a = new VBArray<T>(0, items.Count - 1);
        for (var i = 0; i < items.Count; i++) a[i] = items[i];
        return a;
    }

    public static T JsonDeserialize<T>(object? json)
    {
        using var doc = ParseJson(json);
        return ConvertElement<T>(doc.RootElement);
    }

    private static JsonDocument ParseJson(object? json)
    {
        try { return JsonDocument.Parse(VB.CStr(json)); }
        catch (Exception ex) { throw new VBRuntimeException(440, ex.Message); }
    }

    private static T ConvertElement<T>(JsonElement e)
    {
        object? value = e.ValueKind switch
        {
            JsonValueKind.String => e.GetString(),
            JsonValueKind.Number => e.TryGetInt64(out var l) ? l : e.GetDouble(),
            JsonValueKind.True => true,
            JsonValueKind.False => false,
            JsonValueKind.Null => null,
            _ => throw new VBRuntimeException(440,
                $"JsonDeserialize does not support {e.ValueKind} elements"),
        };
        if (value is null) return default!;
        if (value is T t) return t;
        return (T)Convert.ChangeType(value, typeof(T),
            System.Globalization.CultureInfo.InvariantCulture);
    }

    // ---- HTTP -----------------------------------------------------------
    private static readonly HttpClient Http = new();

    public static string HttpGet(object? url, object? timeoutSeconds = null) =>
        DoHttp("GET", VB.CStr(url), null, null, timeoutSeconds);

    public static string HttpPost(object? url, object? body,
        object? contentType = null, object? timeoutSeconds = null) =>
        DoHttp("POST", VB.CStr(url), VB.CStr(body),
            contentType is null ? "text/plain" : VB.CStr(contentType), timeoutSeconds);

    private static string DoHttp(string method, string url, string? body,
        string? contentType, object? timeoutSeconds)
    {
        try
        {
            using var request = new HttpRequestMessage(new HttpMethod(method), url);
            if (body is not null)
                request.Content = new StringContent(body, Encoding.UTF8,
                    contentType ?? "text/plain");
            using var cts = new CancellationTokenSource(
                TimeSpan.FromSeconds(timeoutSeconds is null ? 30 : VB.ToDouble(timeoutSeconds)));
            using var response = Http.Send(request, cts.Token);
            var text = response.Content.ReadAsStringAsync(cts.Token)
                .GetAwaiter().GetResult();
            if (!response.IsSuccessStatusCode)
                throw new VBRuntimeException(440,
                    $"HTTP {(int)response.StatusCode} {response.ReasonPhrase}");
            return text;
        }
        catch (VBRuntimeException) { throw; }
        catch (Exception ex) { throw new VBRuntimeException(440, ex.Message); }
    }

    // ---- reflection fallback (run-time-assembled type names) ------------
    public static object? Call(object? typeName, object? member, params object?[] args)
    {
        var type = ResolveType(VB.CStr(typeName));
        return InvokeMember(type, null, VB.CStr(member), args, isStatic: true);
    }

    public static object? New(object? typeName, params object?[] args)
    {
        var type = ResolveType(VB.CStr(typeName));
        try
        {
            var ctor = SelectMethod(type.GetConstructors(), args)
                ?? throw new VBRuntimeException(450, $"No constructor of {type.FullName} matches");
            return ((ConstructorInfo)ctor).Invoke(ConvertArgs(ctor.GetParameters(), args));
        }
        catch (VBRuntimeException) { throw; }
        catch (Exception ex) { throw Unwrap(ex); }
    }

    public static object? Invoke(object? target, object? member, params object?[] args)
    {
        if (target is null) throw new VBRuntimeException(91);
        return InvokeMember(target.GetType(), target, VB.CStr(member), args, isStatic: false);
    }

    public static object? CallGeneric(object? typeName, object? member,
        object? typeArgs, params object?[] args)
    {
        var type = ResolveType(VB.CStr(typeName));
        var typeArgTypes = SplitTypeArgs(VB.CStr(typeArgs)).Select(ResolveType).ToArray();
        var candidates = type.GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Where(m => m.Name.Equals(VB.CStr(member), StringComparison.OrdinalIgnoreCase)
                        && m.IsGenericMethodDefinition
                        && m.GetGenericArguments().Length == typeArgTypes.Length)
            .Select(m => m.MakeGenericMethod(typeArgTypes))
            .ToList();
        var method = SelectMethod(candidates, args)
            ?? throw new VBRuntimeException(438,
                $"Generic method {member} not found on {type.FullName}");
        try { return method.Invoke(null, ConvertArgs(method.GetParameters(), args)); }
        catch (Exception ex) { throw Unwrap(ex); }
    }

    private static object? InvokeMember(Type type, object? target, string member,
        object?[] args, bool isStatic)
    {
        var flags = BindingFlags.Public | (isStatic ? BindingFlags.Static : BindingFlags.Instance);
        var methods = type.GetMethods(flags)
            .Where(m => m.Name.Equals(member, StringComparison.OrdinalIgnoreCase)
                        && !m.IsGenericMethodDefinition)
            .ToList();
        var method = SelectMethod(methods, args);
        if (method is not null)
        {
            try { return method.Invoke(target, ConvertArgs(method.GetParameters(), args)); }
            catch (Exception ex) { throw Unwrap(ex); }
        }
        if (args.Length == 0)
        {
            var prop = type.GetProperty(member, flags);
            if (prop is not null)
            {
                try { return prop.GetValue(target); }
                catch (Exception ex) { throw Unwrap(ex); }
            }
        }
        throw new VBRuntimeException(438,
            $"Object doesn't support this property or method ({type.Name}.{member})");
    }

    private static MethodBase? SelectMethod<T>(IEnumerable<T> candidates, object?[] args)
        where T : MethodBase
    {
        MethodBase? best = null;
        var bestCost = int.MaxValue;
        foreach (var candidate in candidates)
        {
            var parms = candidate.GetParameters();
            var cost = Score(parms, args);
            if (cost is not null && cost < bestCost)
            {
                bestCost = cost.Value;
                best = candidate;
            }
        }
        return best;
    }

    private static int? Score(ParameterInfo[] parms, object?[] args)
    {
        var hasParams = parms.Length > 0 &&
            parms[^1].GetCustomAttribute<ParamArrayAttribute>() is not null;
        if (!hasParams && parms.Length != args.Length) return null;
        if (hasParams && args.Length < parms.Length - 1) return null;
        var cost = 0;
        for (var i = 0; i < args.Length; i++)
        {
            var paramType = i < parms.Length
                ? parms[i].ParameterType
                : parms[^1].ParameterType.GetElementType()!;
            if (paramType.IsByRef) paramType = paramType.GetElementType()!;
            var c = ArgCost(args[i], paramType);
            if (c is null) return null;
            cost += c.Value;
        }
        return cost;
    }

    private static int? ArgCost(object? arg, Type paramType)
    {
        if (arg is null) return paramType.IsValueType ? null : 1;
        var argType = arg.GetType();
        if (paramType.IsAssignableFrom(argType)) return 0;
        if (paramType == typeof(object)) return 3;
        if (IsNumeric(paramType) && IsNumeric(argType)) return 1;
        if (paramType == typeof(string)) return 2;
        if (paramType == typeof(bool) && IsNumeric(argType)) return 2;
        return null;
    }

    private static bool IsNumeric(Type t) =>
        t == typeof(byte) || t == typeof(short) || t == typeof(int) ||
        t == typeof(long) || t == typeof(float) || t == typeof(double) ||
        t == typeof(decimal);

    private static object?[] ConvertArgs(ParameterInfo[] parms, object?[] args)
    {
        var hasParams = parms.Length > 0 &&
            parms[^1].GetCustomAttribute<ParamArrayAttribute>() is not null;
        var result = new List<object?>();
        for (var i = 0; i < parms.Length; i++)
        {
            var paramType = parms[i].ParameterType;
            if (paramType.IsByRef) paramType = paramType.GetElementType()!;
            if (hasParams && i == parms.Length - 1)
            {
                var elem = paramType.GetElementType()!;
                var rest = args.Skip(i).Select(a => ConvertArg(a, elem)).ToArray();
                var array = Array.CreateInstance(elem, rest.Length);
                rest.CopyTo(array, 0);
                result.Add(array);
            }
            else
            {
                result.Add(i < args.Length ? ConvertArg(args[i], paramType) : null);
            }
        }
        return result.ToArray();
    }

    private static object? ConvertArg(object? arg, Type paramType)
    {
        if (arg is null) return paramType.IsValueType ? Activator.CreateInstance(paramType) : null;
        if (paramType.IsAssignableFrom(arg.GetType())) return arg;
        if (paramType == typeof(string)) return VB.CStr(arg);
        if (paramType == typeof(bool)) return VB.CBool(arg);
        if (IsNumeric(paramType))
            return Convert.ChangeType(VB.ToDouble(arg), paramType,
                System.Globalization.CultureInfo.InvariantCulture);
        return arg;
    }

    private static VBRuntimeException Unwrap(Exception ex) =>
        ex is TargetInvocationException { InnerException: not null } tie
            ? VB.MapError(tie.InnerException!)
            : VB.MapError(ex);

    /// <summary>Resolve a System.* type name (allow-list, as in the
    /// interpreter bridge). Generic syntax: List`1[System.String].</summary>
    public static Type ResolveType(string name)
    {
        var type = TryResolveType(name.Trim());
        if (type is null || !IsAllowed(type))
            throw new VBRuntimeException(429, $"Object can't be created ({name})");
        return type;
    }

    private static bool IsAllowed(Type type)
    {
        if (type.IsGenericType)
            return IsAllowed(type.GetGenericTypeDefinition()) &&
                   type.GetGenericArguments().All(IsAllowed);
        if (type.FullName is not null &&
            type.FullName.StartsWith("System.", StringComparison.Ordinal))
            return true;
        // External reference assemblies: vb7c copies referenced dlls
        // next to the exe, so a type that resolves from an app-local
        // assembly is one the project explicitly referenced. (The
        // compile-time literal path lowers to a direct call and does
        // not come through here; this is the variable-name fallback.)
        var location = type.Assembly.Location;
        return location.Length > 0 &&
               string.Equals(Path.GetDirectoryName(location),
                   AppContext.BaseDirectory.TrimEnd(
                       Path.DirectorySeparatorChar),
                   StringComparison.OrdinalIgnoreCase);
    }

    private static Type? TryResolveType(string name)
    {
        var bracket = name.IndexOf('[');
        if (bracket >= 0 && name.EndsWith(']'))
        {
            var definition = TryResolveType(name[..bracket]);
            if (definition is null) return null;
            var args = SplitTypeArgs(name[(bracket + 1)..^1])
                .Select(TryResolveType).ToArray();
            if (args.Any(a => a is null)) return null;
            return definition.MakeGenericType(args!);
        }
        var direct = Type.GetType(name);
        if (direct is not null) return direct;
        foreach (var assembly in AppDomain.CurrentDomain.GetAssemblies())
        {
            var t = assembly.GetType(name);
            if (t is not null) return t;
        }
        // App-local reference assemblies (copied to bin/ by vb7c).
        try
        {
            foreach (var path in Directory.GetFiles(
                         AppContext.BaseDirectory, "*.dll"))
            {
                try
                {
                    var assembly = Assembly.LoadFrom(path);
                    var t = assembly.GetType(name);
                    if (t is not null) return t;
                }
                catch { /* native or unloadable dll: keep looking */ }
            }
        }
        catch { /* no app directory listing: fall through */ }
        // Trusted platform assemblies not yet loaded.
        var tpa = (string?)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES");
        if (tpa is not null)
        {
            foreach (var path in tpa.Split(Path.PathSeparator))
            {
                try
                {
                    var assembly = Assembly.LoadFrom(path);
                    var t = assembly.GetType(name);
                    if (t is not null) return t;
                }
                catch { /* keep looking */ }
            }
        }
        return null;
    }

    public static List<string> SplitTypeArgs(string text)
    {
        var parts = new List<string>();
        var depth = 0;
        var start = 0;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '[') depth++;
            else if (text[i] == ']') depth--;
            else if (text[i] == ',' && depth == 0)
            {
                parts.Add(text[start..i].Trim());
                start = i + 1;
            }
        }
        parts.Add(text[start..].Trim());
        return parts.Where(p => p.Length > 0).ToList();
    }
}

/// <summary>
/// Headless control stub for form code compiled in phase 2. Real
/// WinForms controls arrive in roadmap phase 3; this stub lets .frm
/// code parts compile and run headlessly (handlers driven directly),
/// with the common VB6 control surface the samples use.
/// </summary>
public class VBControl
{
    public string Name { get; set; } = "";
    public int Index { get; set; } = -1;
    public string Text { get; set; } = "";
    public string Caption { get; set; } = "";
    public bool Enabled { get; set; } = true;
    public bool Visible { get; set; } = true;
    public bool Checked { get; set; }
    public int Value { get; set; }
    public int Interval { get; set; }
    public int ListIndex { get; set; } = -1;
    public int NewIndex { get; set; } = -1;
    public int SelStart { get; set; }
    public int SelLength { get; set; }
    public string SelText { get; set; } = "";
    public bool Locked { get; set; }
    public bool MultiLine { get; set; }
    public int MaxLength { get; set; }
    public int Left { get; set; }
    public int Top { get; set; }
    public int Width { get; set; }
    public int Height { get; set; }
    public int BackColor { get; set; }
    public int ForeColor { get; set; }
    public int Min { get; set; }
    public int Max { get; set; }
    public int SmallChange { get; set; }
    public int LargeChange { get; set; }
    public int Row { get; set; }
    public int Col { get; set; }
    public object? Tag { get; set; }
    public object? Picture { get; set; }
    public object? DataSource { get; set; }

    private readonly List<string> _items = new();
    public int ListCount => _items.Count;
    public string this[int index]
    {
        get => _items[index];
        set => _items[index] = value;
    }
    // VB6 List(i) is an indexed property; generated code calls these.
    public string get_List(int index) => _items[index];
    public void set_List(int index, string value) => _items[index] = value;

    private readonly List<bool> _selected = new();
    private readonly List<int> _itemData = new();
    public bool get_Selected(int index) =>
        index >= 0 && index < _selected.Count && _selected[index];
    public void set_Selected(int index, bool value)
    {
        while (_selected.Count <= index) _selected.Add(false);
        _selected[index] = value;
    }
    public int get_ItemData(int index) =>
        index >= 0 && index < _itemData.Count ? _itemData[index] : 0;
    public void set_ItemData(int index, int value)
    {
        while (_itemData.Count <= index) _itemData.Add(0);
        _itemData[index] = value;
    }

    public void AddItem(object? item, object? index = null)
    {
        if (index is null)
        {
            _items.Add(VB.CStr(item));
            NewIndex = _items.Count - 1;
        }
        else
        {
            NewIndex = VB.CLng(index);
            _items.Insert(NewIndex, VB.CStr(item));
        }
    }

    public void RemoveItem(object? index)
    {
        var i = VB.CLng(index);
        if (i < 0 || i >= _items.Count) throw new VBRuntimeException(381,
            "Invalid property array index");
        _items.RemoveAt(i);
        if (ListIndex >= _items.Count) ListIndex = _items.Count - 1;
    }

    public void Clear()
    {
        _items.Clear();
        ListIndex = -1;
        Text = "";
    }

    public void SetFocus() { }
    public void Refresh() { }
    public void Show() { Visible = true; }
    public void Hide() { Visible = false; }
    public void Cls() { }
    public void Move(params object?[] args) { }
    public void ZOrder(params object?[] args) { }
    public void Print(params object?[] args) { }
    public void Line(int x1, int y1, int x2, int y2, int? color = null) { }
    public void Circle(int x, int y, int radius, int? color = null) { }
    public void PSet(int x, int y, int? color = null) { }
    public int Point(int x, int y) => -1;
}
