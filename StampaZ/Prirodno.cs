using System.Runtime.InteropServices;

namespace StampaZ;

/// <summary>Poredjenje naziva kao u Windows Explorer-u (fajl2 pre fajl10).</summary>
public sealed class Prirodno : IComparer<string>
{
    public static readonly Prirodno Poredjenje = new();

    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    static extern int StrCmpLogicalW(string a, string b);

    public int Compare(string? a, string? b) => StrCmpLogicalW(a ?? "", b ?? "");
}
