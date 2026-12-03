using System.IO;
using System.Text.Json;

namespace StampaZ;

public class Podesavanja
{
    public string? Folder { get; set; }
    public List<string> Redosled { get; set; } = new() { "Istrazivanje", "Narudzbenica", "Zapisnik" };
    public string? Stampac { get; set; }
    public int Kopije { get; set; } = 1;
    public string? PoslednjiSetovi { get; set; }

    static string Putanja => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "StampaZ", "podesavanja.json");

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
            Directory.CreateDirectory(Path.GetDirectoryName(Putanja)!);
            File.WriteAllText(Putanja, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
        }
        catch { /* nije kriticno */ }
    }
}
