using System.Text;

namespace VB7.Compiler;

// ---------------------------------------------------------------------
// Version information (VB6 Project Properties > Make tab), embedded
// in the produced dll/exe as assembly attributes AND as a Win32
// VERSIONINFO resource stamped into the exe itself (see
// PeVersionResource — the framework apphost template has no resource
// directory, so attributes alone left Explorer's file-properties
// sheet for Project1.exe blank).
//
// .vbp storage uses the VB6 keys so a VB6 project keeps its values:
//   MajorVer / MinorVer / RevisionVer          (1.0.0)
//   VersionComments / VersionCompanyName / VersionFileDescription /
//   VersionLegalCopyright / VersionLegalTrademarks /
//   VersionProductName
// VB7 extensions: VB7ProductVersion (defaults to the file version)
// and VB7AutoIncrementVersion=1 (RevisionVer +1 on each successful
// Make/Build, like VB6's Auto Increment checkbox).
// ---------------------------------------------------------------------

public sealed record VersionInfo(
    int Major = 1,
    int Minor = 0,
    int Revision = 0,
    string? Comments = null,
    string? Company = null,
    string? FileDescription = null,
    string? Copyright = null,
    string? Trademark = null,
    string? ProductName = null,
    string? ProductVersion = null)
{
    /// <summary>VB6-style three-part version: Major.Minor.Revision.</summary>
    public string FileVersionText => $"{Major}.{Minor}.{Revision}";

    /// <summary>Four-part version for AssemblyVersion/FileVersion.</summary>
    public string FourPartVersion => $"{Major}.{Minor}.{Revision}.0";

    public string EffectiveProductVersion =>
        string.IsNullOrWhiteSpace(ProductVersion)
            ? FileVersionText
            : ProductVersion.Trim();

    public VersionInfo Incremented() => this with { Revision = Revision + 1 };

    /// <summary>True when nothing beyond the 1.0.0 default is set;
    /// such projects get no version keys written to the .vbp.</summary>
    public bool IsDefault =>
        Major == 1 && Minor == 0 && Revision == 0 &&
        string.IsNullOrEmpty(Comments) && string.IsNullOrEmpty(Company) &&
        string.IsNullOrEmpty(FileDescription) &&
        string.IsNullOrEmpty(Copyright) &&
        string.IsNullOrEmpty(Trademark) &&
        string.IsNullOrEmpty(ProductName) &&
        string.IsNullOrEmpty(ProductVersion);

    /// <summary>Parse "1.2.3" / "1.2.3.4" into Major/Minor/Revision
    /// (the 4th part is not stored; VB6 has three). Null on bad input.</summary>
    public static (int Major, int Minor, int Revision)? ParseVersionText(
        string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        var parts = text.Trim().Split('.');
        if (parts.Length is < 1 or > 4) return null;
        var numbers = new int[3];
        for (var i = 0; i < Math.Min(parts.Length, 3); i++)
        {
            if (!int.TryParse(parts[i].Trim(), out var value) || value < 0)
                return null;
            numbers[i] = value;
        }
        return (numbers[0], numbers[1], numbers[2]);
    }

    /// <summary>Assembly attributes source prepended to the generated
    /// C#, so both the direct Roslyn emit (framework mode) and the
    /// SDK publish wrapping the same C# (single-file etc.) carry the
    /// version information. The publish project disables
    /// GenerateAssemblyInfo to avoid duplicates.</summary>
    public string ToAssemblyAttributes(string assemblyName)
    {
        var sb = new StringBuilder();
        sb.AppendLine("// Version information (VB6 Make tab / .vbp Version* keys)");
        void Attr(string name, string? value)
        {
            if (!string.IsNullOrEmpty(value))
                sb.AppendLine(
                    $"[assembly: System.Reflection.{name}({Quote(value)})]");
        }
        Attr("AssemblyTitle", FileDescription ?? ProductName ?? assemblyName);
        Attr("AssemblyDescription", Comments ?? FileDescription);
        Attr("AssemblyCompany", Company);
        Attr("AssemblyProduct", ProductName ?? assemblyName);
        Attr("AssemblyCopyright", Copyright);
        Attr("AssemblyTrademark", Trademark);
        sb.AppendLine(
            $"[assembly: System.Reflection.AssemblyVersion(\"{FourPartVersion}\")]");
        sb.AppendLine(
            $"[assembly: System.Reflection.AssemblyFileVersion(\"{FourPartVersion}\")]");
        sb.AppendLine(
            "[assembly: System.Reflection.AssemblyInformationalVersion(" +
            Quote(EffectiveProductVersion) + ")]");
        sb.AppendLine();
        return sb.ToString();
    }

    private static string Quote(string value) =>
        "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"")
                    .Replace("\r", "\\r").Replace("\n", "\\n") + "\"";
}
