using System.IO;
using System.Text.Json;

namespace StampaZ;

public class Podesavanja
{
    public string? Folder { get; set; }
    public List<string> RedosledVrsta { get; set; } = new() { "Istrazivanje", "Narudzbenica", "Zapisnik" };
    public List<string> IskljuceneVrste { get; set; } = new();
    public string? Stampac { get; set; }
    public int Kopije { get; set; } = 1;
    public bool SlozeneKopije { get; set; } = true;
    public bool PredjiNaSledeci { get; set; } = true;
    public bool SetoviOtvoreni { get; set; } = true;
    public string? PoslednjiSetovi { get; set; }
    public string? PoslednjaPretraga { get; set; }

    public static string FolderPodesavanja => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "StampaZ");

    static string Putanja => Path.Combine(FolderPodesavanja, "podesavanja.json");

    public static Podesavanja Ucitaj()
    {
        try
        {
            if (File.Exists(Putanja))
                return JsonSerializer.Deserialize<Podesavanja>(File.ReadAllText(Putanja)) ?? new();
        }
        catch { /* ostecena podesavanja - krece se od pocetka */ }
        return new();
    }

    public void Sacuvaj()
    {
        try
        {
            Directory.CreateDirectory(FolderPodesavanja);
            File.WriteAllText(Putanja, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch { /* nije kriticno */ }
    }
}
