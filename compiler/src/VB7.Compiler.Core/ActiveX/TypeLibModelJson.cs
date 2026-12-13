using System.Text.Json;
using System.Text.Json.Nodes;

namespace VB7.Compiler.ActiveX;

// ---------------------------------------------------------------------
// JSON wire format between VB7.TypeLibHelper (child process that
// reads an OCX type library at the OCX's own bitness) and the IDE /
// vb7c. One JSON object on stdout:
//
//   {"ok":true,"library":{...AxTypeLibrary...}}
//   {"ok":false,"error":"user-readable reason"}
//
// Hand-written (no reflection serializer) so the helper stays a
// tiny standalone exe with linked sources only, and so malformed
// helper output is a clean error, never a crash in the host.
// ---------------------------------------------------------------------

public static class AxTypeLibraryJson
{
    public static string SerializeResult(AxTypeLibrary library) =>
        new JsonObject
        {
            ["ok"] = true,
            ["library"] = SerializeLibrary(library),
        }.ToJsonString();

    public static string SerializeError(string error) =>
        new JsonObject
        {
            ["ok"] = false,
            ["error"] = error,
        }.ToJsonString();

    /// <summary>Parse one helper stdout payload. Returns false with
    /// a readable error for ok:false, malformed JSON, or a missing
    /// library — the host treats all of these as placeholder-with-
    /// reason, never as an exception.</summary>
    public static bool TryParseResult(string? json,
        out AxTypeLibrary? library, out string? error)
    {
        library = null;
        error = null;
        if (string.IsNullOrWhiteSpace(json))
        {
            error = "type-library helper produced no output";
            return false;
        }
        JsonNode? root;
        try { root = JsonNode.Parse(json.Trim()); }
        catch (JsonException ex)
        {
            error = "type-library helper produced invalid output: " +
                    ex.Message;
            return false;
        }
        if (root is not JsonObject obj)
        {
            error = "type-library helper produced invalid output";
            return false;
        }
        if (obj["ok"]?.GetValue<bool>() != true)
        {
            error = obj["error"]?.GetValue<string>() ??
                    "type-library helper failed";
            return false;
        }
        if (obj["library"] is not JsonObject libObj)
        {
            error = "type-library helper returned no library";
            return false;
        }
        try
        {
            library = DeserializeLibrary(libObj);
            return true;
        }
        catch (Exception ex) when (ex is JsonException or
                                       InvalidOperationException or
                                       FormatException)
        {
            error = "type-library helper model is malformed: " +
                    ex.Message;
            library = null;
            return false;
        }
    }

    public static JsonObject SerializeLibrary(AxTypeLibrary library) =>
        new()
        {
            ["name"] = library.Name,
            ["id"] = library.Id.ToString("B"),
            ["version"] = library.Version,
            ["path"] = library.Path,
            ["bitness"] = library.Bitness.ToString(),
            ["classes"] = new JsonArray(library.Classes
                .Select(c => (JsonNode)SerializeCoClass(c)).ToArray()),
        };

    public static AxTypeLibrary DeserializeLibrary(JsonObject obj) =>
        new(
            Str(obj, "name") ?? "ActiveX",
            Guid.TryParse(Str(obj, "id"), out var id) ? id : Guid.Empty,
            Str(obj, "version"),
            Str(obj, "path"),
            Enum.TryParse<AxBitness>(Str(obj, "bitness"),
                ignoreCase: true, out var bitness)
                ? bitness : AxBitness.Unknown,
            Arr(obj, "classes").Select(n =>
                DeserializeCoClass(Obj(n))).ToList());

    private static JsonObject SerializeCoClass(AxCoClass c) => new()
    {
        ["name"] = c.Name,
        ["clsid"] = c.Clsid.ToString("B"),
        ["progId"] = c.ProgId,
        ["defaultInterface"] = c.DefaultInterface,
        ["eventInterface"] = c.EventInterface,
        ["eventInterfaceId"] = c.EventInterfaceId.ToString("B"),
        ["isControl"] = c.IsControl,
        ["properties"] = new JsonArray(c.Props
            .Select(p => (JsonNode)new JsonObject
            {
                ["name"] = p.Name,
                ["dispId"] = p.DispId,
                ["type"] = SerializeType(p.Type),
                ["canGet"] = p.CanGet,
                ["canPut"] = p.CanPut,
                ["canPutRef"] = p.CanPutRef,
                ["index"] = SerializeParams(p.Index),
                ["isDefault"] = p.IsDefault,
                ["hidden"] = p.Hidden,
            }).ToArray()),
        ["methods"] = new JsonArray(c.Meths
            .Select(m => (JsonNode)new JsonObject
            {
                ["name"] = m.Name,
                ["dispId"] = m.DispId,
                ["returnType"] = SerializeType(m.ReturnType),
                ["params"] = SerializeParams(m.Params),
                ["hidden"] = m.Hidden,
            }).ToArray()),
        ["events"] = new JsonArray(c.Evts
            .Select(e => (JsonNode)new JsonObject
            {
                ["name"] = e.Name,
                ["dispId"] = e.DispId,
                ["params"] = SerializeParams(e.Params),
                ["isDefault"] = e.IsDefault,
            }).ToArray()),
    };

    private static AxCoClass DeserializeCoClass(JsonObject obj) => new(
        Str(obj, "name") ?? "",
        Guid.TryParse(Str(obj, "clsid"), out var clsid)
            ? clsid : Guid.Empty,
        Str(obj, "progId"),
        Str(obj, "defaultInterface"),
        Str(obj, "eventInterface"),
        Guid.TryParse(Str(obj, "eventInterfaceId"), out var eventId)
            ? eventId : Guid.Empty,
        Arr(obj, "properties").Select(n =>
        {
            var p = Obj(n);
            return new AxProperty(
                Str(p, "name") ?? "",
                Int(p, "dispId"),
                DeserializeType(Obj(p["type"])),
                Bool(p, "canGet", true),
                Bool(p, "canPut", true),
                Bool(p, "canPutRef"),
                DeserializeParams(p["index"] as JsonArray),
                Bool(p, "isDefault"),
                Bool(p, "hidden"));
        }).ToList(),
        Arr(obj, "methods").Select(n =>
        {
            var m = Obj(n);
            return new AxMethod(
                Str(m, "name") ?? "",
                Int(m, "dispId"),
                DeserializeType(Obj(m["returnType"])),
                DeserializeParams(m["params"] as JsonArray),
                Bool(m, "hidden"));
        }).ToList(),
        Arr(obj, "events").Select(n =>
        {
            var e = Obj(n);
            return new AxEvent(
                Str(e, "name") ?? "",
                Int(e, "dispId"),
                DeserializeParams(e["params"] as JsonArray),
                Bool(e, "isDefault"));
        }).ToList(),
        Bool(obj, "isControl", true));

    private static JsonArray SerializeParams(
        IReadOnlyList<AxParameter> parameters) =>
        new(parameters.Select(p => (JsonNode)new JsonObject
        {
            ["name"] = p.Name,
            ["type"] = SerializeType(p.Type),
            ["optional"] = p.Optional,
            ["hasDefault"] = p.HasDefault,
            ["default"] = SerializeDefault(p.DefaultValue),
        }).ToArray());

    private static List<AxParameter> DeserializeParams(JsonArray? arr) =>
        arr is null
            ? new List<AxParameter>()
            : arr.Select(n =>
            {
                var p = Obj(n);
                return new AxParameter(
                    Str(p, "name") ?? "",
                    DeserializeType(Obj(p["type"])),
                    Bool(p, "optional"),
                    DeserializeDefault(p["default"] as JsonObject),
                    Bool(p, "hasDefault"));
            }).ToList();

    private static JsonObject SerializeType(AxType type) => new()
    {
        ["kind"] = (int)type.Kind,
        ["typeName"] = type.TypeName,
        ["byRef"] = type.ByRef,
        ["isArray"] = type.IsArray,
    };

    private static AxType DeserializeType(JsonObject obj) => new(
        Enum.IsDefined(typeof(AxVarType), Int(obj, "kind"))
            ? (AxVarType)Int(obj, "kind") : AxVarType.Variant,
        Str(obj, "typeName"),
        Bool(obj, "byRef"),
        Bool(obj, "isArray"));

    // Default values cross the wire with a type tag: the model only
    // ever carries the VariantToObject set (short/int/float/double/
    // bool/string/byte/null).
    private static JsonNode? SerializeDefault(object? value) =>
        value switch
        {
            null => null,
            bool b => new JsonObject
                { ["t"] = "bool", ["v"] = b },
            string s => new JsonObject
                { ["t"] = "string", ["v"] = s },
            float f => new JsonObject
                { ["t"] = "single", ["v"] = (double)f },
            double d => new JsonObject
                { ["t"] = "double", ["v"] = d },
            byte b => new JsonObject
                { ["t"] = "byte", ["v"] = (int)b },
            short s => new JsonObject
                { ["t"] = "short", ["v"] = (int)s },
            int i => new JsonObject
                { ["t"] = "long", ["v"] = i },
            long l => new JsonObject
                { ["t"] = "long", ["v"] = l },
            _ => new JsonObject
                { ["t"] = "string", ["v"] = value.ToString() },
        };

    private static object? DeserializeDefault(JsonObject? obj)
    {
        if (obj is null) return null;
        return Str(obj, "t") switch
        {
            "bool" => obj["v"]?.GetValue<bool>(),
            "string" => obj["v"]?.GetValue<string>(),
            "single" => (float)(obj["v"]?.GetValue<double>() ?? 0),
            "double" => obj["v"]?.GetValue<double>(),
            "byte" => (byte)(obj["v"]?.GetValue<int>() ?? 0),
            "short" => (short)(obj["v"]?.GetValue<int>() ?? 0),
            "long" => obj["v"]?.GetValue<int>(),
            _ => null,
        };
    }

    private static JsonObject Obj(JsonNode? node) =>
        node as JsonObject ?? throw new InvalidOperationException(
            "expected JSON object in helper model");

    private static string? Str(JsonObject obj, string key) =>
        obj[key] is JsonValue value &&
        value.TryGetValue<string>(out var s) ? s : null;

    private static int Int(JsonObject obj, string key) =>
        obj[key] is JsonValue value &&
        value.TryGetValue<int>(out var i) ? i : 0;

    private static bool Bool(JsonObject obj, string key,
        bool fallback = false) =>
        obj[key] is JsonValue value &&
        value.TryGetValue<bool>(out var b) ? b : fallback;

    private static JsonArray Arr(JsonObject obj, string key) =>
        obj[key] as JsonArray ?? new JsonArray();
}
