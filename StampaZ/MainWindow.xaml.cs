using System.Collections.ObjectModel;
using System.IO;
using System.Printing;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Input;
using Microsoft.Win32;

namespace StampaZ;

public partial class MainWindow : Window
{
    // Interni kljuc (kako pise u nazivu fajla) -> naziv za prikaz
    public static readonly Dictionary<string, string> Vrste = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Istrazivanje"] = "Istraživanje",
        ["Narudzbenica"] = "Narudžbenica",
        ["Zapisnik"] = "Zapisnik",
    };

    static readonly Regex NazivRx = new(
        @"^(Istrazivanje|Narudzbenica|Zapisnik)_(\d+)(?:_.*)?\.docx?$",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    // set -> vrsta -> putanja
    Dictionary<int, Dictionary<string, string>> _indeks = new();
    readonly ObservableCollection<string> _redosled = new();
    readonly ObservableCollection<StavkaPregleda> _pregled = new();
    Podesavanja _pod = Podesavanja.Ucitaj();
    CancellationTokenSource? _cts;

    public MainWindow()
    {
        InitializeComponent();

        RedosledList.ItemsSource = _redosled;
        PregledList.ItemsSource = _pregled;

        foreach (var v in _pod.Redosled.Where(Vrste.ContainsKey)) _redosled.Add(Vrste[v]);
        foreach (var v in Vrste.Values) if (!_redosled.Contains(v)) _redosled.Add(v);
        RedosledList.SelectedIndex = 0;

        UcitajStampace();
        KopijeBox.Text = Math.Max(1, _pod.Kopije).ToString();

        if (!string.IsNullOrEmpty(_pod.Folder) && Directory.Exists(_pod.Folder))
        {
            FolderBox.Text = _pod.Folder;
            Indeksiraj();
        }
        SetoviBox.Text = _pod.PoslednjiSetovi ?? "";
        Loaded += (_, _) => { SetoviBox.Focus(); SetoviBox.SelectAll(); };
        Closing += (_, _) => Sacuvaj();
    }

    // ---------------- Stampaci ----------------

    void UcitajStampace()
    {
        var imena = new List<string>();
        string? podrazumevani = null;
        try
        {
            using var server = new LocalPrintServer();
            podrazumevani = LocalPrintServer.GetDefaultPrintQueue()?.FullName;
            foreach (var q in server.GetPrintQueues(new[]
                     { EnumeratedPrintQueueTypes.Local, EnumeratedPrintQueueTypes.Connections }))
                imena.Add(q.FullName);
        }
        catch { /* bez liste stampaca - koristi se podrazumevani */ }

        StampacCombo.ItemsSource = imena;
        var izbor = imena.FirstOrDefault(i => i == _pod.Stampac) ?? podrazumevani ?? imena.FirstOrDefault();
        StampacCombo.SelectedItem = izbor;
    }

    // ---------------- Folder i indeks ----------------

    void IzaberiFolder_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog { Title = "Izaberi folder sa dokumentima" };
        if (Directory.Exists(FolderBox.Text)) dlg.InitialDirectory = FolderBox.Text;
        if (dlg.ShowDialog(this) == true)
        {
            FolderBox.Text = dlg.FolderName;
            Indeksiraj();
            Sacuvaj();
        }
    }

    void Osvezi_Click(object sender, RoutedEventArgs e) => Indeksiraj();

    void Indeksiraj()
    {
        _indeks = new();
        var duplikati = 0;
        var folder = FolderBox.Text;
        if (!Directory.Exists(folder)) { FolderInfo.Text = "Folder ne postoji."; return; }

        IEnumerable<string> fajlovi;
        try
        {
            fajlovi = Directory.EnumerateFiles(folder, "*.doc*", new EnumerationOptions
                { RecurseSubdirectories = true, IgnoreInaccessible = true }).ToList();
        }
        catch (Exception ex) { FolderInfo.Text = "Ne mogu da pročitam folder: " + ex.Message; return; }

        foreach (var putanja in fajlovi)
        {
            var ime = Path.GetFileName(putanja);
            if (ime.StartsWith("~$")) continue; // Word privremeni fajlovi
            var m = NazivRx.Match(ime);
            if (!m.Success) continue;
            var vrsta = Vrste.Keys.First(k => k.Equals(m.Groups[1].Value, StringComparison.OrdinalIgnoreCase));
            var set = int.Parse(m.Groups[2].Value);
            if (!_indeks.TryGetValue(set, out var po)) _indeks[set] = po = new(StringComparer.OrdinalIgnoreCase);
            if (po.ContainsKey(vrsta)) { duplikati++; continue; }
            po[vrsta] = putanja;
        }

        if (_indeks.Count == 0)
            FolderInfo.Text = "Nema fajlova oblika Istrazivanje_073_..., Zapisnik_073_..., Narudzbenica_073_...";
        else
            FolderInfo.Text = $"Pronađeno setova: {_indeks.Count}  (od {_indeks.Keys.Min():000} do {_indeks.Keys.Max():000})"
                              + (duplikati > 0 ? $"  –  {duplikati} duplikata preskočeno" : "");
        OsveziPregled();
    }

    // ---------------- Setovi ----------------

    /// <summary>Parsira "73, 75, 80-90" u listu setova, redom kako su upisani.</summary>
    static List<int> ParsirajSetove(string tekst, out string? greska)
    {
        greska = null;
        var lista = new List<int>();
        tekst = Regex.Replace(tekst, @"\s*-\s*", "-");
        foreach (var deo in tekst.Split(new[] { ',', ';', ' ' }, StringSplitOptions.RemoveEmptyEntries))
        {
            var m = Regex.Match(deo, @"^(\d+)(?:-(\d+))?$");
            if (!m.Success) { greska = $"Ne razumem „{deo}“"; return new(); }
            var a = int.Parse(m.Groups[1].Value);
            var b = m.Groups[2].Success ? int.Parse(m.Groups[2].Value) : a;
            if (Math.Abs(b - a) > 2000) { greska = "Prevelik opseg"; return new(); }
            var korak = b >= a ? 1 : -1;
            for (var i = a; ; i += korak) { if (!lista.Contains(i)) lista.Add(i); if (i == b) break; }
        }
        return lista;
    }

    void SetoviBox_TextChanged(object sender, System.Windows.Controls.TextChangedEventArgs e) => OsveziPregled();

    void SetoviBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter && StampajBtn.IsEnabled) Stampaj_Click(sender, e);
        else if (e.Key == Key.Up) { Pomeri(+1); e.Handled = true; }
        else if (e.Key == Key.Down) { Pomeri(-1); e.Handled = true; }
    }

    void Sledeci_Click(object sender, RoutedEventArgs e) => Pomeri(+1);
    void Prethodni_Click(object sender, RoutedEventArgs e) => Pomeri(-1);

    /// <summary>Pomera na sledeci/prethodni postojeci set (u odnosu na poslednji upisani).</summary>
    void Pomeri(int smer)
    {
        var setovi = ParsirajSetove(SetoviBox.Text, out _);
        var sviSetovi = _indeks.Keys.OrderBy(k => k).ToList();
        int? novi;
        if (setovi.Count == 0) novi = sviSetovi.FirstOrDefault();
        else
        {
            var od = smer > 0 ? setovi.Max() : setovi.Min();
            novi = smer > 0
                ? sviSetovi.Where(s => s > od).Cast<int?>().FirstOrDefault() ?? od + 1
                : sviSetovi.Where(s => s < od).Cast<int?>().LastOrDefault() ?? Math.Max(1, od - 1);
        }
        SetoviBox.Text = $"{novi:000}";
        SetoviBox.CaretIndex = SetoviBox.Text.Length;
    }

    // ---------------- Redosled vrsta ----------------

    void Gore_Click(object sender, RoutedEventArgs e) => PomeriVrstu(-1);
    void Dole_Click(object sender, RoutedEventArgs e) => PomeriVrstu(+1);

    void PomeriVrstu(int smer)
    {
        var i = RedosledList.SelectedIndex;
        var j = i + smer;
        if (i < 0 || j < 0 || j >= _redosled.Count) return;
        _redosled.Move(i, j);
        RedosledList.SelectedIndex = j;
        OsveziPregled();
        Sacuvaj();
    }

    // ---------------- Pregled ----------------

    List<StavkaPregleda> NapraviSpisak()
    {
        var spisak = new List<StavkaPregleda>();
        var setovi = ParsirajSetove(SetoviBox.Text, out _);
        var kljucevi = _redosled.Select(p => Vrste.First(v => v.Value == p).Key).ToList();
        foreach (var set in setovi)
        {
            _indeks.TryGetValue(set, out var po);
            foreach (var k in kljucevi)
            {
                string? put = null;
                po?.TryGetValue(k, out put);
                spisak.Add(new StavkaPregleda(set, Vrste[k], put));
            }
        }
        return spisak;
    }

    void OsveziPregled()
    {
        if (_cts != null) return; // ne diraj spisak dok stampa traje
        _pregled.Clear();
        var setovi = ParsirajSetove(SetoviBox.Text, out var greska);
        if (greska != null) { PregledNaslov.Text = "Redosled štampe – " + greska; return; }

        foreach (var s in NapraviSpisak()) _pregled.Add(s);
        var ima = _pregled.Count(s => s.Putanja != null);
        var nema = _pregled.Count - ima;
        PregledNaslov.Text = setovi.Count == 0
            ? "Redosled štampe"
            : $"Redosled štampe – {ima} dokumenata iz {setovi.Count} set(ova)" + (nema > 0 ? $", {nema} nedostaje" : "");
        StampajBtn.IsEnabled = ima > 0;
    }

    // ---------------- Stampa ----------------

    async void Stampaj_Click(object sender, RoutedEventArgs e)
    {
        var zaStampu = _pregled.Where(s => s.Putanja != null).ToList();
        if (zaStampu.Count == 0) return;

        var nema = _pregled.Count - zaStampu.Count;
        if (nema > 0 && MessageBox.Show(this,
                $"{nema} dokument(a) nedostaje u folderu. Štampati ostale?",
                "StampaZ", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return;

        if (!int.TryParse(KopijeBox.Text, out var kopije) || kopije < 1 || kopije > 99)
        {
            MessageBox.Show(this, "Broj kopija mora biti od 1 do 99.", "StampaZ");
            return;
        }

        var stampac = StampacCombo.SelectedItem as string;
        Sacuvaj();

        _cts = new CancellationTokenSource();
        PostaviStampanje(true);
        Napredak.Maximum = zaStampu.Count;
        Napredak.Value = 0;

        var progres = new Progress<(StavkaPregleda stavka, string status)>(p =>
        {
            p.stavka.Status = p.status;
            if (p.status == "✓") Napredak.Value++;
        });

        string? greska = null;
        try
        {
            await WordStampa.StampajAsync(zaStampu, stampac, kopije, progres, _cts.Token);
        }
        catch (Exception ex)
        {
            greska = ex.Message;
        }
        finally
        {
            var otkazano = _cts.IsCancellationRequested;
            _cts = null;
            PostaviStampanje(false);
            if (greska != null)
                MessageBox.Show(this, greska, "StampaZ – greška", MessageBoxButton.OK, MessageBoxImage.Error);
            else
                PregledNaslov.Text = otkazano
                    ? $"Zaustavljeno – poslato {Napredak.Value} od {zaStampu.Count}"
                    : $"Gotovo – poslato na štampu {zaStampu.Count} dokumenata, redom.";
        }
    }

    void Zaustavi_Click(object sender, RoutedEventArgs e)
    {
        _cts?.Cancel();
        ZaustaviBtn.IsEnabled = false;
        PregledNaslov.Text = "Zaustavljam posle tekućeg dokumenta...";
    }

    void PostaviStampanje(bool traje)
    {
        StampajBtn.IsEnabled = !traje;
        ProveriBtn.IsEnabled = !traje;
        ZaustaviBtn.IsEnabled = traje;
        SetoviBox.IsReadOnly = traje;
        if (traje) PregledNaslov.Text = "Štampam...";
    }

    // ---------------- Podesavanja ----------------

    void Sacuvaj()
    {
        _pod.Folder = FolderBox.Text;
        _pod.Redosled = _redosled.Select(p => Vrste.First(v => v.Value == p).Key).ToList();
        _pod.Stampac = StampacCombo.SelectedItem as string;
        _pod.Kopije = int.TryParse(KopijeBox.Text, out var k) && k > 0 ? k : 1;
        _pod.PoslednjiSetovi = SetoviBox.Text;
        _pod.Sacuvaj();
    }
}
