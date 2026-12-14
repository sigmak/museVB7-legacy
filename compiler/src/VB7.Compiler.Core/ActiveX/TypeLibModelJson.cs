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
            ["enums"] = new JsonArray(library.EnumDefs
                .Select(e => (JsonNode)new JsonObject
                {
                    ["name"] = e.Name,
                    ["hidden"] = e.Hidden,
                    ["restricted"] = e.Restricted,
                    ["members"] = new JsonArray(e.MemberList
                        .Select(m => (JsonNode)new JsonObject
                        {
                            ["name"] = m.Name,
                            ["value"] = m.Value,
                        }).ToArray()),
                }).ToArray()),
            ["modules"] = new JsonArray(library.ModuleDefs
                .Select(m => (JsonNode)new JsonObject
                {
                    ["name"] = m.Name,
                    ["constants"] = SerializeConstants(m.Consts),
                }).ToArray()),
            ["records"] = new JsonArray(library.RecordDefs
                .Select(r => (JsonNode)new JsonObject
                {
                    ["name"] = r.Name,
                    ["fields"] = new JsonArray(r.FieldList
                        .Select(f => (JsonNode)new JsonObject
                        {
                            ["name"] = f.Name,
                            ["type"] = SerializeType(f.Type),
                        }).ToArray()),
                }).ToArray()),
            ["diagnostics"] = new JsonArray(library.Notes
                .Select(n => (JsonNode)JsonValue.Create(n)!).ToArray()),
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
                DeserializeCoClass(Obj(n))).ToList(),
            Arr(obj, "enums").Select(n =>
            {
                var e = Obj(n);
                return new AxEnum(
                    Str(e, "name") ?? "",
                    Arr(e, "members").Select(mn =>
                    {
                        var m = Obj(mn);
                        return new AxEnumMember(
                            Str(m, "name") ?? "", Int(m, "value"));
                    }).ToList(),
                    Bool(e, "hidden"), Bool(e, "restricted"));
            }).ToList(),
            Arr(obj, "modules").Select(n =>
            {
                var m = Obj(n);
                return new AxModule(Str(m, "name") ?? "",
                    DeserializeConstants(m["constants"] as JsonArray));
            }).ToList(),
            Arr(obj, "records").Select(n =>
            {
                var r = Obj(n);
                return new AxRecord(Str(r, "name") ?? "",
                    Arr(r, "fields").Select(fn =>
                    {
                        var f = Obj(fn);
                        return new AxRecordField(
                            Str(f, "name") ?? "",
                            DeserializeType(Obj(f["type"])));
                    }).ToList());
            }).ToList(),
            Arr(obj, "diagnostics").Select(n =>
                n?.GetValue<string>() ?? "").ToList());

    private static JsonObject SerializeCoClass(AxCoClass c) => new()
    {
        ["name"] = c.Name,
        ["clsid"] = c.Clsid.ToString("B"),
        ["progId"] = c.ProgId,
        ["defaultInterface"] = c.DefaultInterface,
        ["eventInterface"] = c.EventInterface,
        ["eventInterfaceId"] = c.EventInterfaceId.ToString("B"),
        ["defaultInterfaceId"] = c.DefaultInterfaceId.ToString("B"),
        ["isControl"] = c.IsControl,
        ["hidden"] = c.Hidden,
        ["restricted"] = c.Restricted,
        ["predeclaredId"] = c.PredeclaredId,
        ["licensed"] = c.Licensed,
        ["constants"] = SerializeConstants(c.Consts),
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
                ["restricted"] = p.Restricted,
                ["bindable"] = p.Bindable,
                ["requestEdit"] = p.RequestEdit,
                ["defaultBind"] = p.DefaultBind,
                ["displayBind"] = p.DisplayBind,
                ["nonBrowsable"] = p.NonBrowsable,
            }).ToArray()),
        ["methods"] = new JsonArray(c.Meths
            .Select(m => (JsonNode)new JsonObject
            {
                ["name"] = m.Name,
                ["dispId"] = m.DispId,
                ["returnType"] = SerializeType(m.ReturnType),
                ["params"] = SerializeParams(m.Params),
                ["hidden"] = m.Hidden,
                ["restricted"] = m.Restricted,
            }).ToArray()),
        ["events"] = new JsonArray(c.Evts
            .Select(e => (JsonNode)new JsonObject
            {
                ["name"] = e.Name,
                ["dispId"] = e.DispId,
                ["params"] = SerializeParams(e.Params),
                ["isDefault"] = e.IsDefault,
                ["hidden"] = e.Hidden,
                ["restricted"] = e.Restricted,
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
                Bool(p, "hidden"),
                Bool(p, "restricted"),
                Bool(p, "bindable"),
                Bool(p, "requestEdit"),
                Bool(p, "defaultBind"),
                Bool(p, "displayBind"),
                Bool(p, "nonBrowsable"));
        }).ToList(),
        Arr(obj, "methods").Select(n =>
        {
            var m = Obj(n);
            return new AxMethod(
                Str(m, "name") ?? "",
                Int(m, "dispId"),
                DeserializeType(Obj(m["returnType"])),
                DeserializeParams(m["params"] as JsonArray),
                Bool(m, "hidden"),
                Bool(m, "restricted"));
        }).ToList(),
        Arr(obj, "events").Select(n =>
        {
            var e = Obj(n);
            return new AxEvent(
                Str(e, "name") ?? "",
                Int(e, "dispId"),
                DeserializeParams(e["params"] as JsonArray),
                Bool(e, "isDefault"),
                Bool(e, "hidden"),
                Bool(e, "restricted"));
        }).ToList(),
        Bool(obj, "isControl", true),
        DeserializeConstants(obj["constants"] as JsonArray),
        Bool(obj, "hidden"),
        Bool(obj, "restricted"),
        Bool(obj, "predeclaredId"),
        Bool(obj, "licensed"),
        Guid.TryParse(Str(obj, "defaultInterfaceId"),
            out var defaultId) ? defaultId : Guid.Empty);

    private static JsonArray SerializeParams(
        IReadOnlyList<AxParameter> parameters) =>
        new(parameters.Select(p => (JsonNode)new JsonObject
        {
            ["name"] = p.Name,
            ["type"] = SerializeType(p.Type),
            ["optional"] = p.Optional,
            ["paramArray"] = p.IsParamArray,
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
                    Bool(p, "hasDefault"),
                    Bool(p, "paramArray"));
            }).ToList();

    private static JsonObject SerializeType(AxType type) => new()
    {
        ["kind"] = (int)type.Kind,
        ["typeName"] = type.TypeName,
        ["byRef"] = type.ByRef,
        ["isArray"] = type.IsArray,
        ["enumName"] = type.EnumName,
        ["element"] = type.ElementType is { } element
            ? SerializeType(element) : null,
    };

    private static AxType DeserializeType(JsonObject obj) =>
        DeserializeType(obj, depth: 0);

    private static AxType DeserializeType(JsonObject obj, int depth) =>
        new(
            Enum.IsDefined(typeof(AxVarType), Int(obj, "kind"))
                ? (AxVarType)Int(obj, "kind") : AxVarType.Variant,
            Str(obj, "typeName"),
            Bool(obj, "byRef"),
            Bool(obj, "isArray"),
            depth < 4 && obj["element"] is JsonObject element
                ? DeserializeType(element, depth + 1) : null,
            Str(obj, "enumName"));

    private static JsonArray SerializeConstants(
        IReadOnlyList<AxConstant> constants) =>
        new(constants.Select(c => (JsonNode)new JsonObject
        {
            ["name"] = c.Name,
            ["value"] = SerializeDefault(c.Value),
            ["type"] = c.Type is { } t ? SerializeType(t) : null,
            ["owner"] = c.OwnerName,
        }).ToArray());

    private static List<AxConstant> DeserializeConstants(
        JsonArray? arr) =>
        arr is null
            ? new List<AxConstant>()
            : arr.Select(n =>
            {
                var c = Obj(n);
                return new AxConstant(
                    Str(c, "name") ?? "",
                    DeserializeDefault(c["value"] as JsonObject),
                    c["type"] is JsonObject t
                        ? DeserializeType(t) : null,
                    Str(c, "owner"));
            }).ToList();

    // Default/constant values cross the wire with a type tag covering
    // the whole VariantToObject set (numeric widths, bool, string,
    // Date, Currency/Decimal, null).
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
                { ["t"] = "i64", ["v"] = l },
            uint u => new JsonObject
                { ["t"] = "u32", ["v"] = u },
            ushort u => new JsonObject
                { ["t"] = "u16", ["v"] = (int)u },
            DateTime d => new JsonObject
                { ["t"] = "date", ["v"] = d.Ticks },
            decimal d => new JsonObject
            {
                ["t"] = "decimal",
                ["v"] = d.ToString(
                    System.Globalization.CultureInfo.InvariantCulture),
            },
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
            "i64" => obj["v"]?.GetValue<long>(),
            "u32" => obj["v"]?.GetValue<uint>(),
            "u16" => (ushort)(obj["v"]?.GetValue<int>() ?? 0),
            "date" => new DateTime(obj["v"]?.GetValue<long>() ?? 0),
            "decimal" => decimal.TryParse(
                obj["v"]?.GetValue<string>(),
                System.Globalization.NumberStyles.Number,
                System.Globalization.CultureInfo.InvariantCulture,
                out var dec) ? dec : 0m,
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
