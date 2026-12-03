using System.IO;
using System.Text.RegularExpressions;

namespace StampaZ;

public enum NacinRedjanja { PoSetovima, PoNazivu, PoDatumu }

/// <summary>Podaci o jednom fajlu za redjanje i filtriranje.</summary>
public record InfoFajla(string Putanja, int Vrsta, string Grupa, int? Set);

/// <summary>
/// Univerzalno redjanje "po setovima":
/// vrste su kljucne reci (npr. Istrazivanje, Narudzbenica, Zapisnik ili Uverenje, Svedocanstvo).
/// Fajlovi ciji se nazivi razlikuju SAMO po kljucnoj reci cine jedan set i stampaju se zajedno,
/// vrstama po zadatom redu. Setovi se redjaju prirodno po ostatku naziva (128 pre 129, 9 pre 10).
///   Istrazivanje_128_Telekom.docx  \
///   Narudzbenica_128_Telekom.docx   > set "_128_telekom"
///   Zapisnik_128_Telekom.docx      /
///   Petar Petrovic - uverenje.pdf  \  set "petar petrovic - "
///   Petar Petrovic - svedocanstvo  /
/// </summary>
public sealed class Rasporedjivac
{
    readonly List<(string norm, bool ukljucena)> _vrste;
    readonly NacinRedjanja _nacin;

    public Rasporedjivac(IEnumerable<(string naziv, bool ukljucena)> vrste, NacinRedjanja nacin)
    {
        _vrste = vrste.Select(v => (Tekst.Normalizuj(v.naziv), v.ukljucena)).Where(v => v.Item1 != "").ToList();
        _nacin = nacin;
    }

    public InfoFajla Analiziraj(string putanja)
    {
        var ime = Tekst.Normalizuj(Path.GetFileNameWithoutExtension(putanja));
        var vrsta = -1;
        var grupa = ime;
        for (var i = 0; i < _vrste.Count; i++)
        {
            var idx = ime.IndexOf(_vrste[i].norm, StringComparison.Ordinal);
            if (idx < 0) continue;
            vrsta = i;
            grupa = ime.Remove(idx, _vrste[i].norm.Length);
            break;
        }
        var m = Regex.Match(grupa, @"\d+");
        int? set = m.Success && int.TryParse(m.Value, out var b) ? b : null;
        return new InfoFajla(putanja, vrsta, grupa, set);
    }

    /// <summary>Fajl je dozvoljen ako mu je vrsta stiklirana (fajlovi bez vrste uvek prolaze).</summary>
    public bool Dozvoljen(InfoFajla f) => f.Vrsta < 0 || _vrste[f.Vrsta].ukljucena;

    public List<InfoFajla> Poredjaj(IEnumerable<InfoFajla> fajlovi, IList<int>? redSetova = null)
    {
        var lista = fajlovi.ToList();
        IOrderedEnumerable<InfoFajla> r;
        switch (_nacin)
        {
            case NacinRedjanja.PoNazivu:
                r = lista.OrderBy(f => Path.GetFileName(f.Putanja), Prirodno.Poredjenje);
                break;
            case NacinRedjanja.PoDatumu:
                r = lista.OrderBy(f => SafeDatum(f.Putanja))
                         .ThenBy(f => Path.GetFileName(f.Putanja), Prirodno.Poredjenje);
                break;
            default:
                r = redSetova is { Count: > 0 }
                    ? lista.OrderBy(f => f.Set is int s && redSetova.IndexOf(s) is var i and >= 0 ? i : int.MaxValue)
                           .ThenBy(f => f.Grupa, Prirodno.Poredjenje)
                    : lista.OrderBy(f => f.Grupa, Prirodno.Poredjenje);
                r = r.ThenBy(f => f.Vrsta < 0 ? int.MaxValue : f.Vrsta)
                     .ThenBy(f => Path.GetFileName(f.Putanja), Prirodno.Poredjenje);
                break;
        }
        return r.ToList();
    }

    public int BrojVrsta => _vrste.Count;
    public bool VrstaUkljucena(int i) => _vrste[i].ukljucena;

    static DateTime SafeDatum(string p)
    {
        try { return File.GetLastWriteTime(p); } catch { return DateTime.MaxValue; }
    }

    /// <summary>Predlog vrsta: tekst ispred prvog broja u nazivu (najcesci, do 12).</summary>
    public static List<string> PrepoznajVrste(IEnumerable<string> fajlovi)
    {
        return fajlovi
            .Select(f => Regex.Match(Path.GetFileNameWithoutExtension(f), @"^(?<v>.*?)[\s_\-\.]*\d"))
            .Where(m => m.Success)
            .Select(m => m.Groups["v"].Value.Trim(' ', '_', '-', '.'))
            .Where(v => v.Length >= 3)
            .GroupBy(v => v, StringComparer.OrdinalIgnoreCase)
            .Where(g => g.Count() >= 2)
            .OrderByDescending(g => g.Count())
            .Take(12)
            .Select(g => g.Key)
            .OrderBy(v => v, Prirodno.Poredjenje)
            .ToList();
    }
}

public static class Tekst
{
    /// <summary>Mala slova, bez kvacica (š->s, č->c, ć->c, ž->z, đ->dj), cirilica u latinicu.</summary>
    public static string Normalizuj(string t)
    {
        t = Preslovi(t.ToLowerInvariant()).Replace("đ", "dj");
        var sb = new System.Text.StringBuilder(t.Length);
        foreach (var ch in t.Normalize(System.Text.NormalizationForm.FormD))
            if (System.Globalization.CharUnicodeInfo.GetUnicodeCategory(ch) != System.Globalization.UnicodeCategory.NonSpacingMark)
                sb.Append(ch);
        return sb.ToString();
    }

    static readonly Dictionary<char, string> Cir = new()
    {
        ['а'] = "a", ['б'] = "b", ['в'] = "v", ['г'] = "g", ['д'] = "d", ['ђ'] = "dj", ['е'] = "e", ['ж'] = "z",
        ['з'] = "z", ['и'] = "i", ['ј'] = "j", ['к'] = "k", ['л'] = "l", ['љ'] = "lj", ['м'] = "m", ['н'] = "n",
        ['њ'] = "nj", ['о'] = "o", ['п'] = "p", ['р'] = "r", ['с'] = "s", ['т'] = "t", ['ћ'] = "c", ['у'] = "u",
        ['ф'] = "f", ['х'] = "h", ['ц'] = "c", ['ч'] = "c", ['џ'] = "dz", ['ш'] = "s",
    };

    static string Preslovi(string t)
    {
        if (!t.Any(Cir.ContainsKey)) return t;
        var sb = new System.Text.StringBuilder(t.Length);
        foreach (var ch in t) sb.Append(Cir.TryGetValue(ch, out var l) ? l : ch.ToString());
        return sb.ToString();
    }

    /// <summary>Reci za pretragu; navodnici drze frazu zajedno ("telekom srbija").</summary>
    public static List<string> Reci(string tekst)
    {
        var reci = new List<string>();
        foreach (Match m in Regex.Matches(tekst, "\"([^\"]+)\"|(\\S+)"))
        {
            var r = Normalizuj((m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value).Trim());
            if (r != "" && r != "-") reci.Add(r.Replace('_', ' '));
        }
        return reci;
    }

    /// <summary>Naziv odgovara ako sadrzi SVE reci (bilo kojim redom). Rec sa "-" ispred iskljucuje.</summary>
    public static bool Odgovara(string naziv, List<string> reci)
    {
        var n = Normalizuj(naziv).Replace('_', ' ');
        foreach (var r in reci)
        {
            if (r.Length > 1 && r[0] == '-') { if (n.Contains(r[1..])) return false; }
            else if (!n.Contains(r)) return false;
        }
        return true;
    }

    /// <summary>"73, 75, 80-90" -> lista setova redom kako su upisani.</summary>
    public static List<int> ParsirajSetove(string tekst, out string? greska)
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
