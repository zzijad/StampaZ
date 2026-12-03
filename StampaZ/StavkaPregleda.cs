using System.ComponentModel;
using System.IO;

namespace StampaZ;

public class StavkaPregleda : INotifyPropertyChanged
{
    public StavkaPregleda(int set, string vrsta, string? putanja)
    {
        Set = set;
        Vrsta = vrsta;
        Putanja = putanja;
    }

    public int Set { get; }
    public string Vrsta { get; }
    public string? Putanja { get; }
    public bool Nedostaje => Putanja == null;

    string _status = "";
    public string Status
    {
        get => _status;
        set
        {
            _status = value;
            PropertyChanged?.Invoke(this, new(nameof(Status)));
            PropertyChanged?.Invoke(this, new(nameof(Prikaz)));
        }
    }

    public string Prikaz =>
        $"{(Status == "" ? " " : Status),-2} {Set:000}  {Vrsta,-13} " +
        (Putanja == null ? "⚠ NEMA FAJLA" : Path.GetFileName(Putanja));

    public event PropertyChangedEventHandler? PropertyChanged;
}
