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
    /// <summary>Svi podrzani fajlovi iz foldera (i oni bez broja u nazivu), prirodno sortirani.</summary>
    public List<string> SviFajlovi { get; private set; } = new();
    public int BrojFajlova { get; private set; }

    public static Setovi Ucitaj(string folder)
    {
        var s = new Setovi();
        var fajlovi = Directory.EnumerateFiles(folder, "*", new EnumerationOptions
            { RecurseSubdirectories = true, IgnoreInaccessible = true })
            .Where(StavkaReda.JePodrzan)
            .OrderBy(f => Path.GetFileName(f), Prirodno.Poredjenje)
            .ToList();
        s.SviFajlovi = fajlovi;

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

    // ------------------------------------------------ pretraga po recima

    /// <summary>Mala slova, bez kvacica (š->s, č->c, ć->c, ž->z, đ->dj), ćirilica u latinicu.</summary>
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
            if (r != "") reci.Add(r);
        }
        return reci;
    }

    /// <summary>Naziv odgovara ako sadrzi SVE reci (bilo kojim redom). Rec sa "-" ispred iskljucuje.</summary>
    public static bool Odgovara(string naziv, List<string> reci)
    {
        var n = Normalizuj(naziv).Replace('_', ' ');
        foreach (var r in reci)
        {
            if (r.Length > 1 && r[0] == '-')
            {
                if (n.Contains(r[1..].Replace('_', ' '))) return false;
            }
            else if (!n.Contains(r.Replace('_', ' '))) return false;
        }
        return true;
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
