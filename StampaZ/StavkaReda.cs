using System.ComponentModel;
using System.IO;

namespace StampaZ;

public enum VrstaFajla { Word, Excel, Pdf, Slika, Nepodrzano }

public class StavkaReda : INotifyPropertyChanged
{
    public StavkaReda(string putanja)
    {
        Putanja = putanja;
        Vrsta = OdrediVrstu(putanja);
    }

    public string Putanja { get; }
    public VrstaFajla Vrsta { get; }
    public string Naziv => Path.GetFileName(Putanja);
    public string Folder => Path.GetFileName(Path.GetDirectoryName(Putanja)) ?? "";
    public string Tip => Vrsta switch
    {
        VrstaFajla.Word => "Word",
        VrstaFajla.Excel => "Excel",
        VrstaFajla.Pdf => "PDF",
        VrstaFajla.Slika => "Slika",
        _ => "?",
    };

    int _redni;
    public int Redni { get => _redni; set { _redni = value; Javi(nameof(Redni)); } }

    bool _pruga;
    public bool Pruga { get => _pruga; set { _pruga = value; Javi(nameof(Pruga)); } }

    string _status = "";
    public string Status
    {
        get => _status;
        set { _status = value; Javi(nameof(Status)); Javi(nameof(Stanje)); }
    }

    /// <summary>Za prikaz kruga: ceka / stampa / gotovo / greska.</summary>
    public string Stanje => _status switch
    {
        "" => "ceka",
        "✓" => "gotovo",
        "✗" => "greska",
        _ when _status.StartsWith("…") => "stampa",
        _ => "ceka", // "✓ 1/3" (slozene kopije) - ceka sledeci krug
    };

    public static readonly string[] PodrzaneEkstenzije =
    {
        ".doc", ".docx", ".docm", ".dot", ".dotx", ".rtf", ".odt", ".txt",
        ".xls", ".xlsx", ".xlsm", ".ods", ".csv",
        ".pdf",
        ".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff",
    };

    public static VrstaFajla OdrediVrstu(string putanja) => Path.GetExtension(putanja).ToLowerInvariant() switch
    {
        ".doc" or ".docx" or ".docm" or ".dot" or ".dotx" or ".rtf" or ".odt" or ".txt" => VrstaFajla.Word,
        ".xls" or ".xlsx" or ".xlsm" or ".ods" or ".csv" => VrstaFajla.Excel,
        ".pdf" => VrstaFajla.Pdf,
        ".jpg" or ".jpeg" or ".png" or ".bmp" or ".gif" or ".tif" or ".tiff" => VrstaFajla.Slika,
        _ => VrstaFajla.Nepodrzano,
    };

    public static bool JePodrzan(string putanja) =>
        OdrediVrstu(putanja) != VrstaFajla.Nepodrzano && !Path.GetFileName(putanja).StartsWith("~$");

    public event PropertyChangedEventHandler? PropertyChanged;
    void Javi(string p) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(p));
}
