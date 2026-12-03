using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Printing;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using Microsoft.Win32;

namespace StampaZ;

public class VrstaStavka : INotifyPropertyChanged
{
    public VrstaStavka(string naziv, bool ukljuceno) { Naziv = naziv; _ukljuceno = ukljuceno; }
    public string Naziv { get; }
    bool _ukljuceno;
    public bool Ukljuceno
    {
        get => _ukljuceno;
        set { _ukljuceno = value; PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(nameof(Ukljuceno))); }
    }
    public event PropertyChangedEventHandler? PropertyChanged;
}

public partial class MainWindow : Window
{
    readonly ObservableCollection<StavkaReda> _red = new();
    readonly ObservableCollection<VrstaStavka> _vrste = new();
    readonly Podesavanja _pod = Podesavanja.Ucitaj();
    Setovi? _setovi;
    CancellationTokenSource? _cts;

    public MainWindow()
    {
        InitializeComponent();

        RedList.ItemsSource = _red;
        VrsteList.ItemsSource = _vrste;
        _red.CollectionChanged += (_, _) => Prenumerisi();

        UcitajStampace();
        KopijeBox.Text = Math.Max(1, _pod.Kopije).ToString();
        SlozenoCheck.IsChecked = _pod.SlozeneKopije;
        SledeciCheck.IsChecked = _pod.PredjiNaSledeci;
        SetoviExpander.IsExpanded = _pod.SetoviOtvoreni;

        if (!string.IsNullOrEmpty(_pod.Folder) && Directory.Exists(_pod.Folder))
        {
            FolderBox.Text = _pod.Folder;
            UcitajSetove();
        }
        else FolderInfo.Text = "Izaberi folder u kome su fajlovi sa brojem u nazivu (npr. Zapisnik_073_....docx).";

        SetoviBox.Text = _pod.PoslednjiSetovi ?? "";
        Prenumerisi();
        Loaded += (_, _) => { if (SetoviExpander.IsExpanded) { SetoviBox.Focus(); SetoviBox.SelectAll(); } };
        Closing += (_, e) =>
        {
            if (_cts != null && MessageBox.Show(this, "Štampa je u toku. Zatvoriti ipak?", "StampaZ",
                    MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            { e.Cancel = true; return; }
            _cts?.Cancel();
            Sacuvaj();
        };
    }

    // ================================================================ Stampaci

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
        catch { /* koristi se podrazumevani */ }

        StampacCombo.ItemsSource = imena;
        StampacCombo.SelectedItem = imena.FirstOrDefault(i => i == _pod.Stampac) ?? podrazumevani ?? imena.FirstOrDefault();
    }

    // ================================================================ Red za stampu

    public void DodajFajlove(IEnumerable<string> putanje, bool sortiraj)
    {
        if (_cts != null) { StatusText.Text = "Štampa je u toku – sačekaj pa dodaj ponovo."; return; }
        var lista = putanje.ToList();
        var novi = new List<string>();
        var preskoceno = 0;
        foreach (var p in lista)
        {
            if (Directory.Exists(p))
            {
                novi.AddRange(Directory.EnumerateFiles(p, "*", new EnumerationOptions
                        { RecurseSubdirectories = true, IgnoreInaccessible = true })
                    .Where(StavkaReda.JePodrzan)
                    .OrderBy(f => Path.GetRelativePath(p, f), Prirodno.Poredjenje));
            }
            else if (File.Exists(p))
            {
                if (StavkaReda.JePodrzan(p)) novi.Add(p); else preskoceno++;
            }
        }
        // vise pojedinacnih fajlova (Explorer ih salje nasumicno) -> po nazivu
        if (sortiraj && lista.All(File.Exists))
            novi.Sort((a, b) => Prirodno.Poredjenje.Compare(Path.GetFileName(a), Path.GetFileName(b)));

        foreach (var f in novi) _red.Add(new StavkaReda(f));
        StatusText.Text = $"Dodato {novi.Count} fajl(ova)." +
                          (preskoceno > 0 ? $"  Preskočeno {preskoceno} (vrsta fajla nije podržana)." : "");
    }

    void Prenumerisi()
    {
        for (var i = 0; i < _red.Count; i++) _red[i].Redni = i + 1;
        PrazanRed.Visibility = _red.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        if (_cts == null) StampajBtn.IsEnabled = _red.Count > 0;
    }

    void DodajFajlove_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Title = "Dodaj fajlove u red",
            Multiselect = true,
            Filter = "Podržani fajlovi|" + string.Join(";", StavkaReda.PodrzaneEkstenzije.Select(x => "*" + x)) +
                     "|Word|*.doc;*.docx;*.rtf;*.odt;*.txt|Excel|*.xls;*.xlsx;*.csv;*.ods|PDF|*.pdf|Slike|*.jpg;*.jpeg;*.png;*.bmp;*.gif;*.tif;*.tiff",
        };
        if (dlg.ShowDialog(this) == true) DodajFajlove(dlg.FileNames, sortiraj: true);
    }

    void DodajFolder_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog { Title = "Dodaj sve fajlove iz foldera (i podfoldera)", Multiselect = true };
        if (dlg.ShowDialog(this) == true) DodajFajlove(dlg.FolderNames, sortiraj: false);
    }

    void Red_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) && _cts == null ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    void Red_Drop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(DataFormats.FileDrop) is string[] fajlovi) DodajFajlove(fajlovi, sortiraj: true);
    }

    void Red_KeyDown(object sender, KeyEventArgs e)
    {
        if (_cts != null) return;
        if (e.Key == Key.Delete) { UkloniIzabrane(); e.Handled = true; }
        else if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.Up) { PomeriIzabrane(-1); e.Handled = true; }
        else if (Keyboard.Modifiers == ModifierKeys.Control && e.Key == Key.Down) { PomeriIzabrane(+1); e.Handled = true; }
    }

    void Gore_Click(object sender, RoutedEventArgs e) => PomeriIzabrane(-1);
    void Dole_Click(object sender, RoutedEventArgs e) => PomeriIzabrane(+1);

    void PomeriIzabrane(int smer)
    {
        if (_cts != null) return;
        var izabrani = RedList.SelectedItems.Cast<StavkaReda>().OrderBy(s => _red.IndexOf(s)).ToList();
        if (izabrani.Count == 0) return;
        if (smer < 0 && _red.IndexOf(izabrani[0]) == 0) return;
        if (smer > 0 && _red.IndexOf(izabrani[^1]) == _red.Count - 1) return;
        if (smer > 0) izabrani.Reverse();
        foreach (var s in izabrani)
        {
            var i = _red.IndexOf(s);
            _red.Move(i, i + smer);
        }
        RedList.SelectedItems.Clear();
        foreach (var s in izabrani) RedList.SelectedItems.Add(s);
        RedList.ScrollIntoView(izabrani[0]);
    }

    void Sortiraj_Click(object sender, RoutedEventArgs e)
    {
        if (_cts != null) return;
        var sortirano = _red.OrderBy(s => s.Naziv, Prirodno.Poredjenje).ToList();
        _red.Clear();
        foreach (var s in sortirano) _red.Add(s);
    }

    void Ukloni_Click(object sender, RoutedEventArgs e) => UkloniIzabrane();

    void UkloniIzabrane()
    {
        if (_cts != null) return;
        foreach (var s in RedList.SelectedItems.Cast<StavkaReda>().ToList()) _red.Remove(s);
    }

    void Ocisti_Click(object sender, RoutedEventArgs e)
    {
        if (_cts == null) _red.Clear();
    }

    // ================================================================ Liste i "Posalji u"

    void Liste_Click(object sender, RoutedEventArgs e)
    {
        ListeBtn.ContextMenu.PlacementTarget = ListeBtn;
        ListeBtn.ContextMenu.Placement = System.Windows.Controls.Primitives.PlacementMode.Bottom;
        ListeBtn.ContextMenu.IsOpen = true;
    }

    void SacuvajListu_Click(object sender, RoutedEventArgs e)
    {
        if (_red.Count == 0) { StatusText.Text = "Red je prazan – nema šta da se sačuva."; return; }
        var dlg = new SaveFileDialog { Title = "Sačuvaj listu", Filter = "StampaZ lista|*.txt", FileName = "lista.txt" };
        if (dlg.ShowDialog(this) != true) return;
        File.WriteAllLines(dlg.FileName, _red.Select(s => s.Putanja));
        StatusText.Text = $"Lista sačuvana: {Path.GetFileName(dlg.FileName)} ({_red.Count} fajlova)";
    }

    void UcitajListu_Click(object sender, RoutedEventArgs e)
    {
        if (_cts != null) return;
        var dlg = new OpenFileDialog { Title = "Učitaj listu", Filter = "StampaZ lista|*.txt|Svi fajlovi|*.*" };
        if (dlg.ShowDialog(this) != true) return;
        var linije = File.ReadAllLines(dlg.FileName).Select(l => l.Trim()).Where(l => l != "").ToList();
        var nema = linije.Where(l => !File.Exists(l)).ToList();
        foreach (var l in linije.Where(File.Exists).Where(StavkaReda.JePodrzan)) _red.Add(new StavkaReda(l));
        StatusText.Text = $"Učitano {linije.Count - nema.Count} fajlova iz liste." +
                          (nema.Count > 0 ? $"  {nema.Count} više ne postoji: {string.Join(", ", nema.Take(3).Select(Path.GetFileName))}" : "");
    }

    void PosaljiU_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            var lnk = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.SendTo), "StampaZ.lnk");
            var tip = Type.GetTypeFromProgID("WScript.Shell")!;
            dynamic shell = Activator.CreateInstance(tip)!;
            dynamic precica = shell.CreateShortcut(lnk);
            precica.TargetPath = Environment.ProcessPath;
            precica.Description = "Dodaj u red za štampu (StampaZ)";
            precica.Save();
            MessageBox.Show(this,
                "Gotovo. U Explorer-u izaberi fajlove, desni klik → Pošalji u (Send to) → StampaZ.\n\n" +
                "Fajlovi se dodaju u red (i u već otvoren prozor).\n\n" +
                "Ako premestiš StampaZ.exe na drugo mesto, ponovi ovo.", "StampaZ");
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "Ne mogu da napravim prečicu:\n" + ex.Message, "StampaZ");
        }
    }

    // ================================================================ Setovi po broju

    void IzaberiFolder_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog { Title = "Folder sa numerisanim fajlovima" };
        if (Directory.Exists(FolderBox.Text)) dlg.InitialDirectory = FolderBox.Text;
        if (dlg.ShowDialog(this) == true)
        {
            FolderBox.Text = dlg.FolderName;
            UcitajSetove();
            Sacuvaj();
        }
    }

    void Osvezi_Click(object sender, RoutedEventArgs e) => UcitajSetove();

    void UcitajSetove()
    {
        if (_vrste.Count > 0) Sacuvaj(); // zapamti redosled pre osvezavanja
        _setovi = null;
        _vrste.Clear();
        try
        {
            _setovi = Setovi.Ucitaj(FolderBox.Text);
        }
        catch (Exception ex) { FolderInfo.Text = "Ne mogu da pročitam folder: " + ex.Message; return; }

        FolderInfo.Text = _setovi.Brojevi.Count == 0
            ? "U folderu nema fajlova sa brojem u nazivu."
            : $"{_setovi.BrojFajlova} fajlova, {_setovi.Brojevi.Count} setova " +
              $"(od {_setovi.Brojevi.Min():000} do {_setovi.Brojevi.Max():000}), vrsta: {_setovi.Vrste.Count}";

        // sacuvani redosled vrsta, pa nove (abecedno)
        var vrste = _pod.RedosledVrsta.Where(v => _setovi.Vrste.Contains(v, StringComparer.OrdinalIgnoreCase)).ToList();
        vrste.AddRange(_setovi.Vrste.Where(v => !vrste.Contains(v, StringComparer.OrdinalIgnoreCase)));
        foreach (var v in vrste)
            _vrste.Add(new VrstaStavka(v, !_pod.IskljuceneVrste.Contains(v, StringComparer.OrdinalIgnoreCase)));
        if (_vrste.Count > 0) VrsteList.SelectedIndex = 0;
        OsveziInfoSetova();
    }

    void VrstaGore_Click(object sender, RoutedEventArgs e) => PomeriVrstu(-1);
    void VrstaDole_Click(object sender, RoutedEventArgs e) => PomeriVrstu(+1);

    void PomeriVrstu(int smer)
    {
        var i = VrsteList.SelectedIndex;
        var j = i + smer;
        if (i < 0 || j < 0 || j >= _vrste.Count) return;
        _vrste.Move(i, j);
        VrsteList.SelectedIndex = j;
        Sacuvaj();
        OsveziInfoSetova();
    }

    void Vrsta_Promena(object sender, RoutedEventArgs e)
    {
        Sacuvaj();
        OsveziInfoSetova();
    }

    List<string> FajloviIzSetova(out List<string> nedostaje, out string? greska)
    {
        nedostaje = new List<string>();
        var fajlovi = new List<string>();
        var brojevi = Setovi.Parsiraj(SetoviBox.Text, out greska);
        if (_setovi == null || greska != null) return fajlovi;
        var redosled = _vrste.Select(v => v.Naziv).ToList();
        var ukljucene = _vrste.Where(v => v.Ukljuceno).Select(v => v.Naziv).ToList();
        foreach (var b in brojevi) fajlovi.AddRange(_setovi.FajloviSeta(b, redosled, ukljucene, nedostaje));
        return fajlovi;
    }

    void SetoviBox_TextChanged(object sender, TextChangedEventArgs e) => OsveziInfoSetova();

    void OsveziInfoSetova()
    {
        if (SetoviInfo == null) return;
        if (_setovi == null) { SetoviInfo.Text = ""; return; }
        var fajlovi = FajloviIzSetova(out var nedostaje, out var greska);
        if (greska != null)
        {
            SetoviInfo.Foreground = System.Windows.Media.Brushes.Firebrick;
            SetoviInfo.Text = greska;
            return;
        }
        if (nedostaje.Count > 0)
        {
            SetoviInfo.Foreground = System.Windows.Media.Brushes.Firebrick;
            SetoviInfo.Text = "⚠ " + string.Join(";  ", nedostaje.Take(4)) +
                              (nedostaje.Count > 4 ? $"  … (još {nedostaje.Count - 4})" : "");
        }
        else
        {
            SetoviInfo.Foreground = System.Windows.Media.Brushes.Gray;
            SetoviInfo.Text = fajlovi.Count > 0 ? $"{fajlovi.Count} fajl(ova) spremno za štampu." : "";
        }
    }

    void SetoviBox_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) { StampajSet_Click(sender, e); e.Handled = true; }
        else if (e.Key == Key.Up) { PomeriSet(+1); e.Handled = true; }
        else if (e.Key == Key.Down) { PomeriSet(-1); e.Handled = true; }
    }

    void Sledeci_Click(object sender, RoutedEventArgs e) => PomeriSet(+1);
    void Prethodni_Click(object sender, RoutedEventArgs e) => PomeriSet(-1);

    void PomeriSet(int smer)
    {
        if (_cts != null) return;
        var setovi = Setovi.Parsiraj(SetoviBox.Text, out _);
        var svi = _setovi?.Brojevi.OrderBy(k => k).ToList() ?? new List<int>();
        int novi;
        if (setovi.Count == 0) novi = svi.Count > 0 ? svi[0] : 1;
        else
        {
            var od = smer > 0 ? setovi.Max() : setovi.Min();
            novi = smer > 0
                ? svi.Where(s => s > od).Cast<int?>().FirstOrDefault() ?? od + 1
                : svi.Where(s => s < od).Cast<int?>().LastOrDefault() ?? Math.Max(0, od - 1);
        }
        SetoviBox.Text = $"{novi:000}";
        SetoviBox.CaretIndex = SetoviBox.Text.Length;
    }

    bool DodajSetUred(bool zameni)
    {
        if (_setovi == null) { SetoviInfo.Text = "Prvo izaberi folder."; return false; }
        var fajlovi = FajloviIzSetova(out var nedostaje, out var greska);
        if (greska != null) { SetoviInfo.Text = greska; return false; }
        if (fajlovi.Count == 0) { SetoviInfo.Text = "Nema fajlova za upisane setove."; return false; }
        if (nedostaje.Count > 0 && MessageBox.Show(this,
                "Nedostaje:\n" + string.Join("\n", nedostaje.Take(15)) + (nedostaje.Count > 15 ? "\n…" : "") +
                "\n\nNastaviti sa ostalim fajlovima?", "StampaZ",
                MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return false;
        if (zameni) _red.Clear();
        foreach (var f in fajlovi) _red.Add(new StavkaReda(f));
        return true;
    }

    void DodajSet_Click(object sender, RoutedEventArgs e)
    {
        if (_cts != null) return;
        if (DodajSetUred(zameni: false)) StatusText.Text = "Set dodat u red.";
    }

    async void StampajSet_Click(object sender, RoutedEventArgs e)
    {
        if (_cts != null) return;
        if (!DodajSetUred(zameni: true)) return;
        var uspeh = await StampajAsync();
        if (uspeh && SledeciCheck.IsChecked == true) PomeriSet(+1);
        SetoviBox.Focus();
        SetoviBox.SelectAll();
    }

    // ================================================================ Stampa

    async void StampajSve_Click(object sender, RoutedEventArgs e)
    {
        if (_cts == null) await StampajAsync();
    }

    async Task<bool> StampajAsync()
    {
        var stavke = _red.ToList();
        if (stavke.Count == 0) return false;

        if (!int.TryParse(KopijeBox.Text, out var kopije) || kopije < 1 || kopije > 99)
        {
            MessageBox.Show(this, "Broj kopija mora biti od 1 do 99.", "StampaZ");
            return false;
        }

        var op = new OpcijeStampe(StampacCombo.SelectedItem as string, kopije, SlozenoCheck.IsChecked == true);
        Sacuvaj();

        foreach (var s in stavke) s.Status = "";
        var cts = new CancellationTokenSource();
        _cts = cts;
        PostaviStampanje(true);
        Napredak.Maximum = op.Slozeno ? stavke.Count * kopije : stavke.Count;
        Napredak.Value = 0;
        StatusText.Text = $"Štampam {stavke.Count} dokument(a)...";

        var progres = new Progress<(StavkaReda stavka, string status)>(p =>
        {
            p.stavka.Status = p.status;
            if (p.status.StartsWith("✓")) Napredak.Value++;
            if (p.status.StartsWith("…")) RedList.ScrollIntoView(p.stavka);
        });

        string? greska = null;
        try
        {
            await Stampa.PokreniAsync(stavke, op, progres, cts.Token);
        }
        catch (Exception ex) { greska = ex.Message; }

        var otkazano = cts.IsCancellationRequested;
        _cts = null;
        PostaviStampanje(false);

        if (greska != null)
        {
            StatusText.Text = "Štampa prekinuta zbog greške.";
            MessageBox.Show(this, greska, "StampaZ – greška", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }
        StatusText.Text = otkazano
            ? "Zaustavljeno."
            : $"Gotovo – {stavke.Count} dokument(a) poslato na štampu, redom.";
        return !otkazano;
    }

    void Zaustavi_Click(object sender, RoutedEventArgs e)
    {
        _cts?.Cancel();
        ZaustaviBtn.IsEnabled = false;
        StatusText.Text = "Zaustavljam posle tekućeg dokumenta...";
    }

    void PostaviStampanje(bool traje)
    {
        StampajBtn.IsEnabled = !traje && _red.Count > 0;
        ZaustaviBtn.IsEnabled = traje;
        SetoviExpander.IsEnabled = !traje;
    }

    // ================================================================ Podesavanja

    void Sacuvaj()
    {
        _pod.Folder = FolderBox.Text;
        if (_vrste.Count > 0)
        {
            // zadrzi redosled i za vrste kojih trenutno nema u folderu
            var sada = _vrste.Select(v => v.Naziv).ToList();
            _pod.RedosledVrsta = sada
                .Concat(_pod.RedosledVrsta.Where(v => !sada.Contains(v, StringComparer.OrdinalIgnoreCase))).ToList();
            _pod.IskljuceneVrste = _vrste.Where(v => !v.Ukljuceno).Select(v => v.Naziv)
                .Concat(_pod.IskljuceneVrste.Where(v => !sada.Contains(v, StringComparer.OrdinalIgnoreCase))).ToList();
        }
        _pod.Stampac = StampacCombo.SelectedItem as string;
        _pod.Kopije = int.TryParse(KopijeBox.Text, out var k) && k > 0 ? k : 1;
        _pod.SlozeneKopije = SlozenoCheck.IsChecked == true;
        _pod.PredjiNaSledeci = SledeciCheck.IsChecked == true;
        _pod.SetoviOtvoreni = SetoviExpander.IsExpanded;
        _pod.PoslednjiSetovi = SetoviBox.Text;
        _pod.Sacuvaj();
    }
}
