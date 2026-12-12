using System.Text.Json;

namespace VB7.Ide;

// ---------------------------------------------------------------------
// Most-recently-used project list for the IDE start page / File menu.
// Persisted as a JSON array of full paths; a missing or corrupt file
// simply starts empty (the MRU must never block opening the IDE).
// ---------------------------------------------------------------------

public sealed class RecentProjects
{
    private const int MaxItems = 10;
    private readonly string _filePath;
    private readonly List<string> _items = new();

    public RecentProjects(string filePath)
    {
        _filePath = filePath;
        try
        {
            if (File.Exists(filePath))
            {
                var loaded = JsonSerializer.Deserialize<List<string>>(
                    File.ReadAllText(filePath));
                if (loaded is not null)
                    _items.AddRange(loaded
                        .Where(p => !string.IsNullOrWhiteSpace(p))
                        .Take(MaxItems));
            }
        }
        catch (Exception ex) when (ex is IOException or JsonException
                                       or UnauthorizedAccessException)
        {
            _items.Clear();
        }
    }

    /// <summary>Most-recent-first snapshot.</summary>
    public IReadOnlyList<string> Items => _items.ToList();

    /// <summary>Record a project as most recent: deduped
    /// case-insensitively, capped at 10, persisted immediately.</summary>
    public void Add(string projectPath)
    {
        var fullPath = Path.GetFullPath(projectPath);
        _items.RemoveAll(p => p.Equals(fullPath,
            StringComparison.OrdinalIgnoreCase));
        _items.Insert(0, fullPath);
        if (_items.Count > MaxItems)
            _items.RemoveRange(MaxItems, _items.Count - MaxItems);
        var directory = Path.GetDirectoryName(
            Path.GetFullPath(_filePath));
        if (directory is not null) Directory.CreateDirectory(directory);
        File.WriteAllText(_filePath, JsonSerializer.Serialize(_items));
    }

    /// <summary>%APPDATA%/VB7/recent.json (per-user app data on
    /// every OS via Environment.SpecialFolder.ApplicationData).</summary>
    public static string DefaultPath() => Path.Combine(
        Environment.GetFolderPath(
            Environment.SpecialFolder.ApplicationData),
        "VB7", "recent.json");
}
