using Microsoft.Win32;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// Windows registry read for the registered COM/OCX list
// (2026-12-13). Enumerates HKCR\CLSID and HKCR\TypeLib in BOTH
// registry views: Registry32 is the WOW6432Node view where nearly
// all legacy OCXs are registered, Registry64 the native view.
// Catalog logic (what is listable, merging, filtering) is pure and
// headless-tested in VB7.IDE.Core.RegisteredCom; this file only
// turns registry keys into raw rows, tolerating per-key failures
// (broken registrations are common and must not abort the list).
// Subkey names are sorted before reading: registry enumeration
// order is unspecified, and the catalog must not depend on it
// (list rows appeared to move/vanish between loads).
// ---------------------------------------------------------------------

internal sealed class WindowsRegisteredComSource : IRegisteredComSource
{
    public bool IsAvailable => OperatingSystem.IsWindows();

    public string? UnavailableReason => IsAvailable
        ? null
        : "Registered COM/OCX components can only be listed on " +
          "Windows (the registry). Browse for a file instead.";

    public RegisteredComSnapshot Read()
    {
        if (!IsAvailable) return RegisteredComSnapshot.Empty;
        var clsids = new List<RawClsidEntry>();
        var typeLibs = new List<RawTypeLibEntry>();
        foreach (var view in new[]
                 { RegistryView.Registry32, RegistryView.Registry64 })
        {
            var is32 = view == RegistryView.Registry32;
            using var root = RegistryKey.OpenBaseKey(
                RegistryHive.ClassesRoot, view);
            ReadClsids(root, is32, clsids);
            ReadTypeLibs(root, is32, typeLibs);
        }
        return new RegisteredComSnapshot(clsids, typeLibs);
    }

    private static void ReadClsids(
        RegistryKey root, bool is32, List<RawClsidEntry> into)
    {
        using var clsidRoot = root.OpenSubKey("CLSID");
        if (clsidRoot is null) return;
        foreach (var clsid in SortedNames(clsidRoot))
        {
            try
            {
                using var key = clsidRoot.OpenSubKey(clsid);
                if (key is null) continue;
                var inproc = SubKeyDefault(key, "InprocServer32");
                var hasControl = HasSubKey(key, "Control");
                var categories = SubKeyNames(
                    key, "Implemented Categories");
                // Cheap pre-filter mirroring the catalog rule, so
                // tens of thousands of plain coclasses do not all
                // get materialized: keep controls and .ocx servers.
                var isOcx = inproc?.EndsWith(".ocx",
                    StringComparison.OrdinalIgnoreCase) == true;
                if (!hasControl && !isOcx &&
                    !categories.Any(c => c.Equals(
                        RegisteredComCatalogBuilder.ControlCategoryGuid,
                        StringComparison.OrdinalIgnoreCase)))
                    continue;
                into.Add(new RawClsidEntry(
                    clsid,
                    key.GetValue(null) as string,
                    SubKeyDefault(key, "ProgID"),
                    inproc,
                    SubKeyDefault(key, "TypeLib"),
                    SubKeyDefault(key, "Version"),
                    hasControl,
                    categories,
                    is32));
            }
            catch (Exception ex) when (ex is System.Security.SecurityException
                                           or IOException
                                           or UnauthorizedAccessException)
            {
                // Broken/inaccessible registration: skip the row.
            }
        }
    }

    private static void ReadTypeLibs(
        RegistryKey root, bool is32, List<RawTypeLibEntry> into)
    {
        using var typeLibRoot = root.OpenSubKey("TypeLib");
        if (typeLibRoot is null) return;
        foreach (var guid in SortedNames(typeLibRoot))
        {
            try
            {
                using var guidKey = typeLibRoot.OpenSubKey(guid);
                if (guidKey is null) continue;
                foreach (var version in SortedNames(guidKey))
                {
                    using var versionKey = guidKey.OpenSubKey(version);
                    if (versionKey is null) continue;
                    string? win32 = null;
                    string? win64 = null;
                    using (var lcid = versionKey.OpenSubKey("0"))
                    {
                        win32 = SubKeyDefault(lcid, "win32");
                        win64 = SubKeyDefault(lcid, "win64");
                    }
                    into.Add(new RawTypeLibEntry(
                        guid, version,
                        versionKey.GetValue(null) as string,
                        win32, win64, is32));
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException
                                           or IOException
                                           or UnauthorizedAccessException)
            {
            }
        }
    }

    private static string[] SortedNames(RegistryKey key)
    {
        var names = key.GetSubKeyNames();
        Array.Sort(names, StringComparer.OrdinalIgnoreCase);
        return names;
    }

    private static string? SubKeyDefault(RegistryKey? parent, string name)
    {
        if (parent is null) return null;
        using var key = parent.OpenSubKey(name);
        return key?.GetValue(null) as string;
    }

    private static bool HasSubKey(RegistryKey parent, string name)
    {
        using var key = parent.OpenSubKey(name);
        return key is not null;
    }

    private static IReadOnlyList<string> SubKeyNames(
        RegistryKey parent, string name)
    {
        using var key = parent.OpenSubKey(name);
        return key?.GetSubKeyNames() ?? Array.Empty<string>();
    }
}
