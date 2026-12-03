using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Printing;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using Microsoft.Win32;

namespace StampaZ;

public abstract class Obavestava : INotifyPropertyChanged
{
    public event PropertyChangedEventHandler? PropertyChanged;
    protected void Javi(string p) => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(p));
}

public class VrstaStavka : Obavestava
{
    public VrstaStavka(string naziv, bool ukljuceno) { Naziv = naziv; _ukljuceno = ukljuceno; }
    public string Naziv { get; }
    bool _ukljuceno;
    public bool Ukljuceno { get => _ukljuceno; set { _ukljuceno = value; Javi(nameof(Ukljuceno)); } }
}

public class Rezultat : Obavestava
{
    public Rezultat(InfoFajla info, string koren, bool pruga)
    {
        Putanja = info.Putanja;
        SetTekst = info.Set is int s ? s.ToString("000") : "";
        var rel = Path.GetRelativePath(koren, Path.GetDirectoryName(Putanja) ?? koren);
        Folder = rel == "." ? "" : rel;
        Pruga = pruga;
    }
    public string Putanja { get; }
    public string Naziv => Path.GetFileName(Putanja);
    public string Folder { get; }
    public string SetTekst { get; }
    public bool Pruga { get; }
    bool _oznacen = true;
    public bool Oznacen { get => _oznacen; set { _oznacen = value; Javi(nameof(Oznacen)); } }
}

public partial class MainWindow : Window
{
    const int MaxRezultata = 3000;

    readonly ObservableCollection<StavkaReda> _red = new();
    readonly ObservableCollection<VrstaStavka> _vrste = new();
    readonly ObservableCollection<Rezultat> _rez = new();
    readonly Podesavanja _pod = Podesavanja.Ucitaj();
    List<string> _sviFajlovi = new();
    List<string> _nedostaje = new();
    CancellationTokenSource? _cts;
    bool _ucitavanje;

    public MainWindow()
    {
        InitializeComponent();

        RedList.ItemsSource = _red;
        VrsteChips.ItemsSource = _vrste;
        RezultatiList.ItemsSource = _rez;
        _red.CollectionChanged += (_, _) => Prenumerisi();


        UcitajStampace();
        PitajCheck.IsChecked = _pod.PitajPreStampe;
        OsveziPoslove();
        PrimeniPosao(_pod.Aktivni);
        Prenumerisi();

        PreviewKeyDown += (_, e) => { if (e.Key == Key.F5 && _cts == null) { UcitajFolder(); e.Handled = true; } };
        Loaded += (_, _) => { PretragaBox.Focus(); PretragaBox.SelectAll(); };
        Closing += (_, e) =>
        {
            if (_cts != null && MessageBox.Show(this, "Štampa je u toku. Zatvoriti ipak?", "StampaZ",
                    MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            { e.Cancel = true; return; }
            _cts?.Cancel();
            ZapamtiPosao();
        };
    }

    // ================================================================ Poslovi stampe

    void OsveziPoslove()
    {
        _ucitavanje = true;
        PosaoCombo.ItemsSource = _pod.Poslovi.Select(p => p.Ime).ToList();
        PosaoCombo.SelectedItem = _pod.Aktivni.Ime;
        _ucitavanje = false;
    }

    void PrimeniPosao(Posao p)
    {
        _ucitavanje = true;
        FolderBox.Text = p.Folder ?? "";
        _vrste.Clear();
        foreach (var v in p.Vrste) _vrste.Add(new VrstaStavka(v.Naziv, v.Ukljuceno));
        (p.Redjanje switch { NacinRedjanja.PoNazivu => RedNaziv, NacinRedjanja.PoDatumu => RedDatum, _ => RedSetovi }).IsChecked = true;
        SetoviBox.Text = p.Setovi ?? "";
        PretragaBox.Text = p.Pretraga ?? "";
        var stampaci = (StampacCombo.ItemsSource as List<string>) ?? new();
        if (p.Stampac != null && stampaci.Contains(p.Stampac)) StampacCombo.SelectedItem = p.Stampac;
        KopijeBox.Text = Math.Max(1, p.Kopije).ToString();
        SlozenoCheck.IsChecked = p.Slozeno;
        SledeciCheck.IsChecked = p.PredjiNaSledeci;
        _ucitavanje = false;
        OsveziHintove();
        UcitajFolder();
    }

    void ZapamtiPosao()
    {
        var p = _pod.Aktivni;
        p.Folder = FolderBox.Text;
        p.Vrste = _vrste.Select(v => new VrstaPodesavanje { Naziv = v.Naziv, Ukljuceno = v.Ukljuceno }).ToList();
        p.Redjanje = Nacin();
        p.Setovi = SetoviBox.Text;
        p.Pretraga = PretragaBox.Text;
        p.Stampac = StampacCombo.SelectedItem as string;
        p.Kopije = int.TryParse(KopijeBox.Text, out var k) && k > 0 ? k : 1;
        p.Slozeno = SlozenoCheck.IsChecked == true;
        p.PredjiNaSledeci = SledeciCheck.IsChecked == true;
        _pod.PitajPreStampe = PitajCheck.IsChecked == true;
        _pod.Sacuvaj();
    }

    void Posao_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_ucitavanje || _cts != null) return;
        if (PosaoCombo.SelectedItem is not string ime || ime == _pod.AktivniPosao) return;
        ZapamtiPosao();
        _pod.AktivniPosao = ime;
        _pod.Sacuvaj();
        PrimeniPosao(_pod.Aktivni);
        OsveziPoslove();
        StatusText.Text = $"Posao „{ime}“ učitan.";
    }

    string? UpisanoIme(string naslov, string pocetno)
    {
        var ime = ImeDijalog.Pitaj(this, naslov, pocetno);
        if (ime == null) return null;
        ime = ime.Trim();
        if (ime == "") return null;
        if (_pod.Poslovi.Any(p => p.Ime.Equals(ime, StringComparison.OrdinalIgnoreCase) && p != _pod.Aktivni))
        {
            MessageBox.Show(this, $"Posao „{ime}“ već postoji.", "StampaZ", MessageBoxButton.OK, MessageBoxImage.Information);
            return null;
        }
        return ime;
    }

    void PosaoMeni_Click(object sender, RoutedEventArgs e)
    {
        PosaoMeniBtn.ContextMenu.PlacementTarget = PosaoMeniBtn;
        PosaoMeniBtn.ContextMenu.Placement = PlacementMode.Bottom;
        PosaoMeniBtn.ContextMenu.IsOpen = true;
    }

    void NoviPosao_Click(object sender, RoutedEventArgs e)
    {
        if (_cts != null || UpisanoIme("Ime novog posla (npr. Svedočanstva, Računi):", "") is not { } ime) return;
        if (_pod.Poslovi.Any(p => p.Ime.Equals(ime, StringComparison.OrdinalIgnoreCase)))
        {
            MessageBox.Show(this, $"Posao „{ime}“ već postoji.", "StampaZ");
            return;
        }
        ZapamtiPosao();
        var kopija = JsonSerializer.Deserialize<Posao>(JsonSerializer.Serialize(_pod.Aktivni))!;
        kopija.Ime = ime;
        _pod.Poslovi.Add(kopija);
        _pod.AktivniPosao = ime;
        _pod.Sacuvaj();
        OsveziPoslove();
        StatusText.Text = $"Napravljen posao „{ime}“ (kopija prethodnog) – sad mu izaberi folder, vrste i redosled.";
    }

    void PreimenujPosao_Click(object sender, RoutedEventArgs e)
    {
        if (_cts != null || UpisanoIme("Novo ime posla:", _pod.Aktivni.Ime) is not { } ime) return;
        _pod.Aktivni.Ime = ime;
        _pod.AktivniPosao = ime;
        ZapamtiPosao();
        OsveziPoslove();
    }

    void ObrisiPosao_Click(object sender, RoutedEventArgs e)
    {
        if (_cts != null) return;
        if (_pod.Poslovi.Count == 1)
        {
            MessageBox.Show(this, "Ovo je jedini posao – ne može da se obriše.", "StampaZ");
            return;
        }
        var ime = _pod.Aktivni.Ime;
        if (MessageBox.Show(this, $"Obrisati posao „{ime}“?\n(Fajlovi se ne brišu, samo podešavanja posla.)", "StampaZ",
                MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes) return;
        _pod.Poslovi.Remove(_pod.Aktivni);
        _pod.AktivniPosao = _pod.Poslovi[0].Ime;
        _pod.Sacuvaj();
        PrimeniPosao(_pod.Aktivni);
        OsveziPoslove();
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
        StampacCombo.SelectedItem = podrazumevani != null && imena.Contains(podrazumevani) ? podrazumevani : imena.FirstOrDefault();
    }

    // ================================================================ Folder, vrste, rezultati

    void IzaberiFolder_Click(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFolderDialog { Title = "Folder sa dokumentima" };
        if (Directory.Exists(FolderBox.Text)) dlg.InitialDirectory = FolderBox.Text;
        if (dlg.ShowDialog(this) != true) return;
        FolderBox.Text = dlg.FolderName;
        UcitajFolder();
        ZapamtiPosao();
    }

    void Osvezi_Click(object sender, RoutedEventArgs e) => UcitajFolder();

    void UcitajFolder()
    {
        _sviFajlovi = new();
        var folder = FolderBox.Text;
        if (string.IsNullOrWhiteSpace(folder)) { FolderInfo.Text = "Izaberi folder sa dokumentima."; OsveziRezultate(); return; }
        if (!Directory.Exists(folder)) { FolderInfo.Text = "Folder ne postoji (možda je fleš isključen?)."; OsveziRezultate(); return; }
        try
        {
            _sviFajlovi = Directory.EnumerateFiles(folder, "*", new EnumerationOptions
                    { RecurseSubdirectories = true, IgnoreInaccessible = true })
                .Where(StavkaReda.JePodrzan)
                .OrderBy(f => Path.GetFileName(f), Prirodno.Poredjenje)
                .ToList();
        }
        catch (Exception ex) { FolderInfo.Text = "Ne mogu da pročitam folder: " + ex.Message; OsveziRezultate(); return; }

        if (_vrste.Count == 0)
            foreach (var v in Rasporedjivac.PrepoznajVrste(_sviFajlovi)) _vrste.Add(new VrstaStavka(v, true));

        var r = Napravi();
        var setovi = _sviFajlovi.Select(r.Analiziraj).Where(i => i.Set != null).Select(i => i.Set!.Value).Distinct().ToList();
        FolderInfo.Text = $"{_sviFajlovi.Count} fajlova" +
                          (setovi.Count > 0 ? $", setovi od {setovi.Min():000} do {setovi.Max():000}" : "") +
                          "   (F5 = ponovo učitaj)";
        OsveziRezultate();
    }

    NacinRedjanja Nacin() =>
        RedNaziv.IsChecked == true ? NacinRedjanja.PoNazivu :
        RedDatum.IsChecked == true ? NacinRedjanja.PoDatumu : NacinRedjanja.PoSetovima;

    string NazivNacina() => Nacin() switch
    {
        NacinRedjanja.PoNazivu => "po nazivu",
        NacinRedjanja.PoDatumu => "po datumu izmene",
        _ => "po setovima",
    };

    void OsveziHintove()
    {
        PretragaHint.Visibility = PretragaBox.Text == "" ? Visibility.Visible : Visibility.Collapsed;
        SetoviHint.Visibility = SetoviBox.Text == "" ? Visibility.Visible : Visibility.Collapsed;
        NovaVrstaHint.Visibility = NovaVrstaBox.Text == "" ? Visibility.Visible : Visibility.Collapsed;
    }

    void NovaVrsta_TextChanged(object sender, TextChangedEventArgs e) => OsveziHintove();

    void FolderOkvir_Click(object sender, MouseButtonEventArgs e)
    {
        if (e.OriginalSource is DependencyObject d && NadjiRoditelja<Button>(d) != null) return; // klik na ⟳
        e.Handled = true;
        IzaberiFolder_Click(sender, e);
    }

    static T? NadjiRoditelja<T>(DependencyObject d) where T : DependencyObject
    {
        while (d != null)
        {
            if (d is T t) return t;
            d = d is System.Windows.Media.Visual or System.Windows.Media.Media3D.Visual3D
                ? System.Windows.Media.VisualTreeHelper.GetParent(d)
                : LogicalTreeHelper.GetParent(d);
        }
        return null;
    }

    void KopijeManje_Click(object sender, RoutedEventArgs e) => PromeniKopije(-1);
    void KopijeVise_Click(object sender, RoutedEventArgs e) => PromeniKopije(+1);

    void PromeniKopije(int d)
    {
        var k = int.TryParse(KopijeBox.Text, out var x) ? x : 1;
        KopijeBox.Text = Math.Clamp(k + d, 1, 99).ToString();
    }

    Rasporedjivac Napravi() => new(_vrste.Select(v => (v.Naziv, v.Ukljuceno)), Nacin());

    void Kriterijum_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (PretragaHint == null) return;
        OsveziHintove();
        if (!_ucitavanje) OsveziRezultate();
    }

    void Redjanje_Changed(object sender, RoutedEventArgs e)
    {
        if (_ucitavanje || RezultatiInfo == null) return;
        OsveziRezultate();
        ZapamtiPosao();
    }

    void ObrisiPretragu_Click(object sender, RoutedEventArgs e)
    {
        PretragaBox.Clear();
        PretragaBox.Focus();
    }

    /// <summary>Izlistava fajlove po pretrazi i/ili setovima, poredjane izabranim redosledom.</summary>
    void OsveziRezultate()
    {
        if (RezultatiInfo == null || _ucitavanje) return;
        _rez.Clear();
        _nedostaje = new List<string>();
        RezultatiInfo.Foreground = System.Windows.Media.Brushes.Gray;

        try
        {
            if (_sviFajlovi.Count == 0) { RezultatiInfo.Text = "Nema fajlova – izaberi folder."; return; }

            var brojevi = Tekst.ParsirajSetove(SetoviBox.Text, out var greska);
            if (greska != null)
            {
                RezultatiInfo.Foreground = System.Windows.Media.Brushes.Firebrick;
                RezultatiInfo.Text = "Setovi: " + greska;
                return;
            }
            var reci = Tekst.Reci(PretragaBox.Text);
            if (brojevi.Count == 0 && reci.Count == 0)
            {
                RezultatiInfo.Text = "Upiši pretragu i/ili setove – odgovarajući fajlovi se izlistavaju ovde.";
                return;
            }

            var r = Napravi();
            var skup = brojevi.ToHashSet();
            var infos = _sviFajlovi.Select(r.Analiziraj).Where(r.Dozvoljen);
            if (reci.Count > 0) infos = infos.Where(i => Tekst.Odgovara(Path.GetFileNameWithoutExtension(i.Putanja), reci));
            if (skup.Count > 0) infos = infos.Where(i => i.Set is int s && skup.Contains(s));
            var lista = r.Poredjaj(infos, brojevi);

            // sta nedostaje u trazenim setovima (samo bez pretrage, po setovima)
            if (brojevi.Count > 0 && reci.Count == 0 && Nacin() == NacinRedjanja.PoSetovima)
            {
                foreach (var b in brojevi)
                {
                    var uSetu = lista.Where(i => i.Set == b).ToList();
                    if (uSetu.Count == 0) { _nedostaje.Add($"{b:000}: nema fajlova"); continue; }
                    if (r.BrojVrsta > 12) continue;
                    for (var k = 0; k < r.BrojVrsta; k++)
                        if (r.VrstaUkljucena(k) && !uSetu.Any(i => i.Vrsta == k))
                            _nedostaje.Add($"{b:000}: nema „{_vrste[k].Naziv}“");
                }
            }

            var poSetovima = Nacin() == NacinRedjanja.PoSetovima;
            var pruga = false;
            string? grupa = null;
            foreach (var i in lista.Take(MaxRezultata))
            {
                if (poSetovima && i.Grupa != grupa) { if (grupa != null) pruga = !pruga; grupa = i.Grupa; }
                _rez.Add(new Rezultat(i, FolderBox.Text, poSetovima && pruga));
            }

            var brojGrupa = poSetovima ? lista.Select(i => i.Grupa).Distinct().Count() : 0;
            var opis = $"{lista.Count} fajl(ova)" + (poSetovima ? $" u {brojGrupa} set(ova)" : "") +
                       (lista.Count > MaxRezultata ? $" – prikazano prvih {MaxRezultata}" : "");
            if (_nedostaje.Count > 0)
            {
                RezultatiInfo.Foreground = System.Windows.Media.Brushes.Firebrick;
                RezultatiInfo.Text = opis + ".  ⚠ " + string.Join(";  ", _nedostaje.Take(3)) +
                                     (_nedostaje.Count > 3 ? $"  … (još {_nedostaje.Count - 3})" : "");
            }
            else RezultatiInfo.Text = lista.Count == 0 ? "Nema fajlova koji odgovaraju." : opis + " – svi označeni";
        }
        finally { OsveziDugmad(); }
    }

    void Oznaka_Promena(object sender, RoutedEventArgs e)
    {
        if (_nedostaje.Count == 0 && _rez.Count > 0)
            RezultatiInfo.Text = $"{_rez.Count} fajl(ova), označeno {_rez.Count(r => r.Oznacen)}";
        OsveziDugmad();
    }

    void OsveziDugmad()
    {
        var ima = _rez.Any(r => r.Oznacen);
        StampajOznaceneBtn.IsEnabled = ima && _cts == null;
        DodajOznaceneBtn.IsEnabled = ima && _cts == null;
    }

    void OznaciSve_Click(object sender, RoutedEventArgs e)
    {
        foreach (var r in _rez) r.Oznacen = true;
        Oznaka_Promena(sender, e);
    }

    void Ponisti_Click(object sender, RoutedEventArgs e)
    {
        foreach (var r in _rez) r.Oznacen = false;
        Oznaka_Promena(sender, e);
    }

    void Rezultati_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Space)
        {
            var izabrani = RezultatiList.SelectedItems.Cast<Rezultat>().ToList();
            if (izabrani.Count == 0) return;
            var novo = !izabrani.All(r => r.Oznacen);
            foreach (var r in izabrani) r.Oznacen = novo;
            Oznaka_Promena(sender, e);
            e.Handled = true;
        }
        else if (e.Key == Key.Enter) { StampajOznacene_Click(sender, e); e.Handled = true; }
    }

    void Rezultati_DoubleClick(object sender, MouseButtonEventArgs e)
    {
        if (RezultatiList.SelectedItem is not Rezultat r) return;
        r.Oznacen = !r.Oznacen;
        Oznaka_Promena(sender, e);
    }

    void Kriterijum_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) { StampajOznacene_Click(sender, e); e.Handled = true; }
        else if (sender == SetoviBox && e.Key == Key.Up) { PomeriSet(+1); e.Handled = true; }
        else if (sender == SetoviBox && e.Key == Key.Down) { PomeriSet(-1); e.Handled = true; }
        else if (sender == PretragaBox && e.Key == Key.Down && _rez.Count > 0)
        {
            RezultatiList.SelectedIndex = 0;
            RezultatiList.UpdateLayout();
            (RezultatiList.ItemContainerGenerator.ContainerFromIndex(0) as ListBoxItem)?.Focus();
            e.Handled = true;
        }
    }

    void Sledeci_Click(object sender, RoutedEventArgs e) => PomeriSet(+1);
    void Prethodni_Click(object sender, RoutedEventArgs e) => PomeriSet(-1);

    /// <summary>Prelazi na sledeci/prethodni postojeci set (medju fajlovima koji odgovaraju pretrazi).</summary>
    void PomeriSet(int smer)
    {
        if (_cts != null) return;
        var r = Napravi();
        var reci = Tekst.Reci(PretragaBox.Text);
        var svi = _sviFajlovi.Select(r.Analiziraj)
            .Where(i => i.Set != null && (reci.Count == 0 || Tekst.Odgovara(Path.GetFileNameWithoutExtension(i.Putanja), reci)))
            .Select(i => i.Set!.Value).Distinct().OrderBy(s => s).ToList();
        var setovi = Tekst.ParsirajSetove(SetoviBox.Text, out _);
        int novi;
        if (setovi.Count == 0) novi = svi.Count > 0 ? (smer > 0 ? svi[0] : svi[^1]) : 1;
        else
        {
            var od = smer > 0 ? setovi.Max() : setovi.Min();
            novi = smer > 0
                ? svi.Where(s => s > od).Cast<int?>().FirstOrDefault() ?? od
                : svi.Where(s => s < od).Cast<int?>().LastOrDefault() ?? od;
        }
        SetoviBox.Text = $"{novi:000}";
        SetoviBox.CaretIndex = SetoviBox.Text.Length;
    }

    // ---------------- vrste

    void Vrsta_Promena(object sender, RoutedEventArgs e)
    {
        if (_ucitavanje) return;
        OsveziRezultate();
        ZapamtiPosao();
    }

    // prevlacenje cipova za redosled
    Point _cipStart;
    VrstaStavka? _cipVuce;

    void Cip_MouseDown(object sender, MouseButtonEventArgs e)
    {
        _cipStart = e.GetPosition(this);
        _cipVuce = (sender as FrameworkElement)?.DataContext as VrstaStavka;
    }

    void Cip_MouseMove(object sender, MouseEventArgs e)
    {
        if (_cipVuce == null || e.LeftButton != MouseButtonState.Pressed) return;
        var p = e.GetPosition(this);
        if (Math.Abs(p.X - _cipStart.X) < 6 && Math.Abs(p.Y - _cipStart.Y) < 6) return;
        var v = _cipVuce;
        _cipVuce = null;
        DragDrop.DoDragDrop((DependencyObject)sender, new DataObject(typeof(VrstaStavka), v), DragDropEffects.Move);
    }

    void Cip_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(typeof(VrstaStavka)) ? DragDropEffects.Move : DragDropEffects.None;
        e.Handled = true;
    }

    void Cip_Drop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(typeof(VrstaStavka)) is not VrstaStavka v) return;
        if ((sender as FrameworkElement)?.DataContext is not VrstaStavka cilj || cilj == v) return;
        _vrste.Move(_vrste.IndexOf(v), _vrste.IndexOf(cilj));
        e.Handled = true;
        OsveziRezultate();
        ZapamtiPosao();
    }

    void DodajVrstu_Click(object sender, RoutedEventArgs e)
    {
        var v = NovaVrstaBox.Text.Trim();
        if (v == "") { NovaVrstaBox.Focus(); return; }
        if (_vrste.Any(x => Tekst.Normalizuj(x.Naziv) == Tekst.Normalizuj(v)))
        {
            StatusText.Text = $"Vrsta „{v}“ već postoji.";
            return;
        }
        _vrste.Add(new VrstaStavka(v, true));
        NovaVrstaBox.Clear();
        OsveziRezultate();
        ZapamtiPosao();
    }

    void NovaVrsta_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Enter) { DodajVrstu_Click(sender, e); e.Handled = true; }
    }

    void UkloniVrstu_Click(object sender, RoutedEventArgs e)
    {
        if ((sender as FrameworkElement)?.DataContext is not VrstaStavka v) return;
        _vrste.Remove(v);
        OsveziRezultate();
        ZapamtiPosao();
    }

    void PrepoznajVrste_Click(object sender, RoutedEventArgs e)
    {
        var predlog = Rasporedjivac.PrepoznajVrste(_sviFajlovi);
        if (predlog.Count == 0)
        {
            MessageBox.Show(this, "Iz naziva fajlova nisam mogao da prepoznam vrste.\nDodaj ih ručno (polje „nova vrsta“ + „+“).", "StampaZ");
            return;
        }
        if (_vrste.Count > 0 && MessageBox.Show(this,
                "Prepoznate vrste:\n  " + string.Join("\n  ", predlog) + "\n\nZameniti trenutnu listu vrsta?", "StampaZ",
                MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes) return;
        _vrste.Clear();
        foreach (var v in predlog) _vrste.Add(new VrstaStavka(v, true));
        OsveziRezultate();
        ZapamtiPosao();
    }

    // ---------------- prenos u red i stampa

    bool DodajOznaceneUred(bool zameni)
    {
        var fajlovi = _rez.Where(r => r.Oznacen).Select(r => r.Putanja).ToList();
        if (fajlovi.Count == 0) { StatusText.Text = "Ništa nije označeno."; return false; }
        if (_nedostaje.Count > 0 && MessageBox.Show(this,
                "Nedostaje:\n" + string.Join("\n", _nedostaje.Take(15)) + (_nedostaje.Count > 15 ? "\n…" : "") +
                "\n\nNastaviti sa ostalim fajlovima?", "StampaZ",
                MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes)
            return false;
        if (zameni) _red.Clear();
        foreach (var f in fajlovi) _red.Add(new StavkaReda(f));
        return true;
    }

    void DodajOznacene_Click(object sender, RoutedEventArgs e)
    {
        if (_cts != null) return;
        var n = _rez.Count(r => r.Oznacen);
        if (DodajOznaceneUred(zameni: false)) StatusText.Text = $"Dodato u red: {n} fajl(ova).";
    }

    async void StampajOznacene_Click(object sender, RoutedEventArgs e)
    {
        if (_cts != null || !StampajOznaceneBtn.IsEnabled) return;
        var poSetovima = Tekst.ParsirajSetove(SetoviBox.Text, out _).Count > 0;
        var izvor = sender;
        if (!DodajOznaceneUred(zameni: true)) return;
        var uspeh = await StampajAsync();
        if (uspeh && poSetovima && SledeciCheck.IsChecked == true) PomeriSet(+1);
        if (izvor == SetoviBox) { SetoviBox.Focus(); SetoviBox.SelectAll(); }
        else { PretragaBox.Focus(); PretragaBox.SelectAll(); }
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
                    .Where(StavkaReda.JePodrzan));
            }
            else if (File.Exists(p))
            {
                if (StavkaReda.JePodrzan(p)) novi.Add(p); else preskoceno++;
            }
        }
        // Explorer salje fajlove nasumicno -> poredjaj izabranim redosledom
        if (sortiraj || lista.Any(Directory.Exists))
        {
            var r = Napravi();
            novi = r.Poredjaj(novi.Select(r.Analiziraj)).Select(i => i.Putanja).ToList();
        }

        foreach (var f in novi) _red.Add(new StavkaReda(f));
        StatusText.Text = $"Dodato {novi.Count} fajl(ova)." +
                          (preskoceno > 0 ? $"  Preskočeno {preskoceno} (vrsta fajla nije podržana)." : "");
    }

    void Prenumerisi()
    {
        var r = Napravi();
        var pruga = false;
        string? grupa = null;
        var poSetovima = Nacin() == NacinRedjanja.PoSetovima;
        for (var i = 0; i < _red.Count; i++)
        {
            _red[i].Redni = i + 1;
            var g = r.Analiziraj(_red[i].Putanja).Grupa;
            if (poSetovima && g != grupa) { if (grupa != null) pruga = !pruga; grupa = g; }
            _red[i].Pruga = poSetovima && pruga;
        }
        PrazanRed.Visibility = _red.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        RedBroj.Text = _red.Count.ToString();
        RedBrojCip.Visibility = _red.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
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
        if (dlg.ShowDialog(this) == true) DodajFajlove(dlg.FolderNames, sortiraj: true);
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
        if (_cts != null || _red.Count == 0) return;
        var r = Napravi();
        var poStavci = _red.ToDictionary(s => s, s => r.Analiziraj(s.Putanja));
        var poredjano = r.Poredjaj(poStavci.Values).ToList();
        var redosled = poredjano.Select(i => poStavci.First(kv => ReferenceEquals(kv.Value, i)).Key).ToList();
        _red.Clear();
        foreach (var s in redosled) _red.Add(s);
        StatusText.Text = "Red poređan " + NazivNacina() + ".";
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
        ListeBtn.ContextMenu.Placement = PlacementMode.Bottom;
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
                "Fajlovi se dodaju u red (i u već otvoren prozor), poređani izabranim redosledom.\n\n" +
                "Ako premestiš StampaZ.exe na drugo mesto, ponovi ovo.", "StampaZ");
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, "Ne mogu da napravim prečicu:\n" + ex.Message, "StampaZ");
        }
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
        ZapamtiPosao();

        // potvrda (slucajni Enter) i provera da li je stampac ukljucen
        var stanje = StanjeStampaca(op.Stampac);
        if (PitajCheck.IsChecked == true || stanje != null)
        {
            var listova = op.Slozeno ? $"{stavke.Count} dokument(a) × {kopije}" : $"{stavke.Count} dokument(a)" + (kopije > 1 ? $", po {kopije} kopije" : "");
            var poruka = $"Poslati na štampu {listova}?\n\nŠtampač: {op.Stampac ?? "podrazumevani"}";
            if (stanje != null)
                poruka += $"\n\n⚠ {stanje}\nAko nastaviš, poslovi čekaju u redu štampača i izaći će kad ga uključiš.";
            if (MessageBox.Show(this, poruka, "StampaZ – štampa", MessageBoxButton.YesNo,
                    stanje != null ? MessageBoxImage.Warning : MessageBoxImage.Question,
                    stanje != null ? MessageBoxResult.No : MessageBoxResult.Yes) != MessageBoxResult.Yes)
            {
                StatusText.Text = "Štampa otkazana.";
                return false;
            }
        }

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

    /// <summary>Opis problema sa stampacem (iskljucen, nema papira...) ili null ako je sve u redu.</summary>
    static string? StanjeStampaca(string? ime)
    {
        try
        {
            using var server = new LocalPrintServer();
            using var q = string.IsNullOrEmpty(ime)
                ? LocalPrintServer.GetDefaultPrintQueue()
                : server.GetPrintQueues(new[] { EnumeratedPrintQueueTypes.Local, EnumeratedPrintQueueTypes.Connections })
                        .FirstOrDefault(x => x.FullName == ime);
            if (q == null) return "Štampač nije pronađen.";
            q.Refresh();
            if (q.IsOffline) return "Štampač je isključen ili nije povezan (offline).";
            if (q.IsNotAvailable) return "Štampač nije dostupan.";
            if (q.IsPaused) return "Štampač je pauziran u Windows-u.";
            if (q.IsOutOfPaper) return "U štampaču nema papira.";
            if (q.IsPaperJammed) return "U štampaču je zaglavljen papir.";
            if (q.IsDoorOpened) return "Štampač je otvoren.";
            if (q.IsInError) return "Štampač javlja grešku.";
            return null;
        }
        catch { return null; } // ne mozemo da proverimo - ne smetamo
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
        LeviPanel.IsEnabled = !traje;
        PosaoCombo.IsEnabled = !traje;
        OsveziDugmad();
    }
}
