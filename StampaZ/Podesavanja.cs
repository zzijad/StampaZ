using System.IO;
using System.Text.Json;

namespace StampaZ;

public class VrstaPodesavanje
{
    public string Naziv { get; set; } = "";
    public bool Ukljuceno { get; set; } = true;
}

/// <summary>Posao stampe: sve sto treba za jednu vrstu dokumenata (folder, vrste, redosled, stampac...).</summary>
public class Posao
{
    public string Ime { get; set; } = "Osnovni";
    public string? Folder { get; set; }
    public List<VrstaPodesavanje> Vrste { get; set; } = new();
    public NacinRedjanja Redjanje { get; set; } = NacinRedjanja.PoSetovima;
    public string? Setovi { get; set; }
    public string? Pretraga { get; set; }
    public string? Stampac { get; set; }
    public int Kopije { get; set; } = 1;
    public bool Slozeno { get; set; } = true;
    public bool PredjiNaSledeci { get; set; } = true;
}

public class Podesavanja
{
    public List<Posao> Poslovi { get; set; } = new();
    public string? AktivniPosao { get; set; }
    public double SirinaLevo { get; set; } = 1;
    public bool PitajPreStampe { get; set; } = true;
    public double SirinaDesno { get; set; } = 1;

    // ---- polja iz verzije 2.x (samo za prelazak na poslove) ----
    public string? Folder { get; set; }
    public List<string>? RedosledVrsta { get; set; }
    public List<string>? IskljuceneVrste { get; set; }
    public string? Stampac { get; set; }
    public int Kopije { get; set; } = 1;
    public bool SlozeneKopije { get; set; } = true;
    public string? PoslednjiSetovi { get; set; }
    public string? PoslednjaPretraga { get; set; }

    public static string FolderPodesavanja => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "StampaZ");

    static string Putanja => Path.Combine(FolderPodesavanja, "podesavanja.json");

    public Posao Aktivni => Poslovi.FirstOrDefault(p => p.Ime == AktivniPosao) ?? Poslovi[0];

    public static Podesavanja Ucitaj()
    {
        Podesavanja p;
        try
        {
            p = File.Exists(Putanja)
                ? JsonSerializer.Deserialize<Podesavanja>(File.ReadAllText(Putanja)) ?? new()
                : new();
        }
        catch { p = new(); }

        if (p.Poslovi.Count == 0)
        {
            // prvi put (ili prelazak sa 2.x): napravi posao od starih podesavanja
            var vrste = p.RedosledVrsta ?? (p.Folder != null
                ? new List<string> { "Istrazivanje", "Narudzbenica", "Zapisnik" }
                : new List<string>());
            p.Poslovi.Add(new Posao
            {
                Ime = p.Folder != null ? "Nabavke" : "Osnovni",
                Folder = p.Folder,
                Vrste = vrste.Select(v => new VrstaPodesavanje
                {
                    Naziv = v,
                    Ukljuceno = !(p.IskljuceneVrste?.Contains(v, StringComparer.OrdinalIgnoreCase) ?? false),
                }).ToList(),
                Setovi = p.PoslednjiSetovi,
                Pretraga = p.PoslednjaPretraga,
                Stampac = p.Stampac,
                Kopije = Math.Max(1, p.Kopije),
                Slozeno = p.SlozeneKopije,
            });
            p.AktivniPosao = p.Poslovi[0].Ime;
        }
        p.Folder = null; p.RedosledVrsta = null; p.IskljuceneVrste = null;
        p.PoslednjiSetovi = null; p.PoslednjaPretraga = null; p.Stampac = null;
        return p;
    }

    public void Sacuvaj()
    {
        try
        {
            Directory.CreateDirectory(FolderPodesavanja);
            File.WriteAllText(Putanja, JsonSerializer.Serialize(this, new JsonSerializerOptions
            {
                WriteIndented = true,
                DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
            }));
        }
        catch { /* nije kriticno */ }
    }
}
