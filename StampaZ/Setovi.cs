using System.IO;
using System.Text.RegularExpressions;

namespace StampaZ;

/// <summary>
/// Grupise fajlove iz foldera po PRVOM broju u nazivu.
/// Primer: Istrazivanje_073_MTC.docx  -> vrsta "Istrazivanje", set 73
///         Zapisnik_073_MTC.docx      -> vrsta "Zapisnik",     set 73
///         Ucenik 12 - Petar.pdf      -> vrsta "Ucenik",       set 12
/// Vrsta je tekst ispred broja; fajlovi bez broja se preskacu.
/// </summary>
public class Setovi
{
    static readonly Regex NazivRx = new(@"^(?<vrsta>.*?)[\s_\-\.]*(?<broj>\d+)", RegexOptions.Compiled);

    // set -> vrsta -> lista putanja (vise fajlova iste vrste u setu je dozvoljeno)
    readonly Dictionary<int, Dictionary<string, List<string>>> _po = new();

    public IReadOnlyCollection<int> Brojevi => _po.Keys;
    public List<string> Vrste { get; } = new();
    public int BrojFajlova { get; private set; }

    public static Setovi Ucitaj(string folder)
    {
        var s = new Setovi();
        var fajlovi = Directory.EnumerateFiles(folder, "*", new EnumerationOptions
            { RecurseSubdirectories = true, IgnoreInaccessible = true })
            .Where(StavkaReda.JePodrzan)
            .OrderBy(f => Path.GetFileName(f), Prirodno.Poredjenje)
            .ToList();

        foreach (var f in fajlovi)
        {
            var m = NazivRx.Match(Path.GetFileNameWithoutExtension(f));
            if (!m.Success) continue;
            if (!int.TryParse(m.Groups["broj"].Value, out var broj)) continue;
            var vrsta = m.Groups["vrsta"].Value.Trim();
            if (vrsta == "") vrsta = "(bez naziva)";

            if (!s._po.TryGetValue(broj, out var poVrsti)) s._po[broj] = poVrsti = new(StringComparer.OrdinalIgnoreCase);
            if (!poVrsti.TryGetValue(vrsta, out var lista)) poVrsti[vrsta] = lista = new();
            lista.Add(f);
            s.BrojFajlova++;
            if (!s.Vrste.Contains(vrsta, StringComparer.OrdinalIgnoreCase)) s.Vrste.Add(vrsta);
        }
        s.Vrste.Sort(Prirodno.Poredjenje);
        return s;
    }

    /// <summary>Fajlovi seta po zadatom redosledu vrsta; vrste kojih nema u setu vraca u "nedostaje".</summary>
    public List<string> FajloviSeta(int set, IList<string> redosled, IList<string> ukljucene, List<string> nedostaje)
    {
        var rezultat = new List<string>();
        if (!_po.TryGetValue(set, out var poVrsti))
        {
            nedostaje.Add($"{set:000}: nema nijednog fajla");
            return rezultat;
        }
        foreach (var v in redosled)
        {
            if (!ukljucene.Contains(v)) continue;
            if (poVrsti.TryGetValue(v, out var lista)) rezultat.AddRange(lista);
            else if (Vrste.Count <= 12) nedostaje.Add($"{set:000}: nema „{v}“");
        }
        return rezultat;
    }

    /// <summary>"73, 75, 80-90" -> lista setova redom kako su upisani.</summary>
    public static List<int> Parsiraj(string tekst, out string? greska)
    {
        greska = null;
        var lista = new List<int>();
        tekst = Regex.Replace(tekst, @"\s*-\s*", "-");
        foreach (var deo in tekst.Split(new[] { ',', ';', ' ' }, StringSplitOptions.RemoveEmptyEntries))
        {
            var m = Regex.Match(deo, @"^(\d+)(?:-(\d+))?$");
            if (!m.Success) { greska = $"Ne razumem „{deo}“"; return new(); }
            if (!int.TryParse(m.Groups[1].Value, out var a)) { greska = "Prevelik broj"; return new(); }
            var b = a;
            if (m.Groups[2].Success && !int.TryParse(m.Groups[2].Value, out b)) { greska = "Prevelik broj"; return new(); }
            if (Math.Abs((long)b - a) > 5000) { greska = "Prevelik opseg"; return new(); }
            var korak = b >= a ? 1 : -1;
            for (var i = a; ; i += korak) { if (!lista.Contains(i)) lista.Add(i); if (i == b) break; }
        }
        return lista;
    }
}
