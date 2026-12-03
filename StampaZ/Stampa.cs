using System.IO;
using System.Printing;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Xps;
using Microsoft.Win32;
using Windows.Data.Pdf;
using Windows.Storage;
using Windows.Storage.Streams;

namespace StampaZ;

public record OpcijeStampe(string? Stampac, int Kopije, bool Slozeno);

/// <summary>
/// Salje dokumente stampacu jedan po jedan. Sledeci dokument krece tek kada je prethodni
/// u celosti predat redu stampaca, pa izlaze tacno redom.
///  - Word (doc, docx, rtf, odt, txt) i Excel (xls, xlsx, csv, ods) stampaju se preko Office-a
///  - PDF i slike stampa sam program (bez Adobe Reader-a)
/// </summary>
public sealed class Stampa : IDisposable
{
    readonly OpcijeStampe _op;
    dynamic? _word;
    dynamic? _excel;
    readonly string? _stariPodrazumevani;
    PrintQueue? _red;
    LocalPrintServer? _server;

    Stampa(OpcijeStampe op)
    {
        _op = op;
        _stariPodrazumevani = PodrazumevaniStampac();
    }

    public static Task PokreniAsync(IReadOnlyList<StavkaReda> stavke, OpcijeStampe op,
        IProgress<(StavkaReda stavka, string status)> progres, CancellationToken ct)
    {
        var tcs = new TaskCompletionSource();
        var nit = new Thread(() =>
        {
            try
            {
                using var s = new Stampa(op);
                s.Radi(stavke, progres, ct);
                tcs.SetResult();
            }
            catch (Exception ex) { tcs.SetException(ex); }
        });
        nit.SetApartmentState(ApartmentState.STA); // Office COM i WPF stampa traze STA nit
        nit.IsBackground = true;
        nit.Start();
        return tcs.Task;
    }

    void Radi(IReadOnlyList<StavkaReda> stavke, IProgress<(StavkaReda, string)> progres, CancellationToken ct)
    {
        // Slozene kopije: ceo red pa ponovo (1,2,3,1,2,3); inace svaki dokument N puta (1,1,2,2,3,3)
        var krugova = _op.Slozeno ? _op.Kopije : 1;
        var kopijaPoDok = _op.Slozeno ? 1 : _op.Kopije;

        for (var krug = 1; krug <= krugova; krug++)
        {
            foreach (var s in stavke)
            {
                if (ct.IsCancellationRequested) return;
                progres.Report((s, krugova > 1 ? $"… {krug}/{krugova}" : "…"));
                try
                {
                    StampajJedan(s, kopijaPoDok);
                }
                catch (Exception ex)
                {
                    progres.Report((s, "✗"));
                    var poruka = ex is TargetInvocationException { InnerException: { } inner } ? inner.Message : ex.Message;
                    throw new InvalidOperationException(
                        $"Greška pri štampi fajla:\n{s.Naziv}\n\n{poruka}\n\n" +
                        "Štampa je zaustavljena da se ne poremeti redosled.", ex);
                }
                progres.Report((s, krugova > 1 ? (krug == krugova ? "✓" : $"✓ {krug}/{krugova}") : "✓"));
            }
        }
    }

    void StampajJedan(StavkaReda s, int kopije)
    {
        if (!File.Exists(s.Putanja)) throw new FileNotFoundException("Fajl više ne postoji.");
        switch (s.Vrsta)
        {
            case VrstaFajla.Word: StampajWord(s.Putanja, kopije); break;
            case VrstaFajla.Excel: StampajExcel(s.Putanja, kopije); break;
            case VrstaFajla.Pdf: StampajPdf(s.Putanja, kopije); break;
            case VrstaFajla.Slika: StampajSliku(s.Putanja, kopije); break;
            default: throw new NotSupportedException("Ova vrsta fajla nije podržana.");
        }
    }

    // ------------------------------------------------------------------ Word

    bool _wordStampacPostavljen;

    void StampajWord(string putanja, int kopije)
    {
        if (_word == null)
        {
            var tip = Type.GetTypeFromProgID("Word.Application")
                      ?? throw new InvalidOperationException("Microsoft Word nije instaliran.");
            _word = Activator.CreateInstance(tip)!;
            _word.Visible = false; // ceo Word ostaje skriven
            _word.DisplayAlerts = 0;
        }

        object? docObj = null;
        try
        {
            // Dokument mora imati svoj prozor (Visible: true) - inace Word odbija PrintOut
            // ("document window is not active"). Sam Word je skriven, pa se nista ne vidi.
            docObj = _word.Documents.Open(FileName: putanja, ConfirmConversions: false, ReadOnly: true,
                AddToRecentFiles: false, Visible: true);
            dynamic doc = docObj!;
            try { doc.Activate(); } catch { }

            // stampac se bira tek kada postoji aktivan dokument
            if (!_wordStampacPostavljen && !string.IsNullOrEmpty(_op.Stampac))
            {
                PostaviWordStampac();
                _wordStampacPostavljen = true;
            }

            doc.PrintOut(Background: false, Copies: kopije); // ceka da posao ode stampacu
        }
        finally
        {
            if (docObj is not null)
            {
                try { ((dynamic)docObj).Close(SaveChanges: 0); } catch { }
                Marshal.FinalReleaseComObject(docObj);
            }
        }
    }

    void PostaviWordStampac()
    {
        try
        {
            // bira stampac samo za Word, bez menjanja podrazumevanog u Windows-u
            object wb = _word!.WordBasic;
            wb.GetType().InvokeMember("FilePrintSetup", BindingFlags.InvokeMethod, null, wb,
                new object[] { _op.Stampac!, 1 }, null, null, new[] { "Printer", "DoNotSetAsSysDefault" });
            return;
        }
        catch { }
        try
        {
            // rezervna varijanta (menja i podrazumevani, koji se na kraju vraca)
            _word!.ActivePrinter = _op.Stampac;
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException($"Word ne može da izabere štampač „{_op.Stampac}“: {ex.Message}", ex);
        }
    }

    // ------------------------------------------------------------------ Excel

    void StampajExcel(string putanja, int kopije)
    {
        if (_excel == null)
        {
            var tip = Type.GetTypeFromProgID("Excel.Application")
                      ?? throw new InvalidOperationException("Microsoft Excel nije instaliran.");
            _excel = Activator.CreateInstance(tip)!;
            _excel.Visible = false;
            _excel.DisplayAlerts = false;
            if (!string.IsNullOrEmpty(_op.Stampac))
            {
                try { _excel.ActivePrinter = ExcelNazivStampaca(_op.Stampac); }
                catch { throw new InvalidOperationException($"Excel ne može da izabere štampač „{_op.Stampac}“."); }
            }
        }

        object? wbObj = null;
        try
        {
            wbObj = _excel.Workbooks.Open(Filename: putanja, UpdateLinks: 0, ReadOnly: true, AddToMru: false);
            dynamic wb = wbObj!;
            wb.PrintOut(Copies: kopije, Collate: true);
        }
        finally
        {
            if (wbObj is not null)
            {
                try { ((dynamic)wbObj).Close(SaveChanges: false); } catch { }
                Marshal.FinalReleaseComObject(wbObj);
            }
        }
    }

    /// <summary>Excel trazi naziv oblika "HP LaserJet on Ne01:".</summary>
    static string ExcelNazivStampaca(string stampac)
    {
        try
        {
            using var k = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows NT\CurrentVersion\Devices");
            if (k?.GetValue(stampac) is string v)
            {
                var delovi = v.Split(',');
                if (delovi.Length > 1) return $"{stampac} on {delovi[1]}";
            }
        }
        catch { }
        return stampac;
    }

    // ------------------------------------------------------------------ PDF i slike (WPF)

    PrintQueue Red()
    {
        if (_red != null) return _red;
        _server = new LocalPrintServer();
        if (string.IsNullOrEmpty(_op.Stampac))
            return _red = LocalPrintServer.GetDefaultPrintQueue();
        _red = _server.GetPrintQueues(new[] { EnumeratedPrintQueueTypes.Local, EnumeratedPrintQueueTypes.Connections })
                   .FirstOrDefault(q => q.FullName == _op.Stampac)
               ?? throw new InvalidOperationException($"Štampač „{_op.Stampac}“ nije pronađen.");
        return _red;
    }

    void Posalji(DocumentPaginator stranice, int kopije, string naziv)
    {
        var red = Red();
        var tiket = (red.UserPrintTicket ?? red.DefaultPrintTicket).Clone();
        tiket.CopyCount = kopije;
        var pisac = PrintQueue.CreateXpsDocumentWriter(red);
        red.CurrentJobSettings.Description = naziv;
        pisac.Write(stranice, tiket); // sinhrono: vraca se kada je posao predat stampacu
    }

    Size Papir()
    {
        var red = Red();
        var t = red.UserPrintTicket ?? red.DefaultPrintTicket;
        double w = t.PageMediaSize?.Width ?? 793.7, h = t.PageMediaSize?.Height ?? 1122.5; // A4
        return new Size(Math.Min(w, h), Math.Max(w, h));
    }

    void StampajPdf(string putanja, int kopije)
    {
        var fajl = StorageFile.GetFileFromPathAsync(putanja).AsTask().GetAwaiter().GetResult();
        var pdf = PdfDocument.LoadFromFileAsync(fajl).AsTask().GetAwaiter().GetResult();
        var papir = Papir();
        var stranice = new Stranice((int)pdf.PageCount, papir, 0,
            i =>
            {
                using var strana = pdf.GetPage((uint)i);
                return (strana.Size.Width, strana.Size.Height);
            },
            (i, sirinaPx) =>
            {
                using var strana = pdf.GetPage((uint)i);
                using var ms = new InMemoryRandomAccessStream();
                strana.RenderToStreamAsync(ms, new PdfPageRenderOptions { DestinationWidth = (uint)sirinaPx })
                      .AsTask().GetAwaiter().GetResult();
                ms.Seek(0);
                return UcitajBitmap(ms.AsStreamForRead());
            });
        Posalji(stranice, kopije, Path.GetFileName(putanja));
    }

    void StampajSliku(string putanja, int kopije)
    {
        using var fs = File.OpenRead(putanja);
        var bmp = UcitajBitmap(fs);
        var papir = Papir();
        var margina = 96 * 10 / 25.4; // 10 mm
        var stranice = new Stranice(1, papir, margina,
            _ => (bmp.PixelWidth, bmp.PixelHeight),
            (_, _) => bmp);
        Posalji(stranice, kopije, Path.GetFileName(putanja));
    }

    static BitmapSource UcitajBitmap(Stream s)
    {
        var b = new BitmapImage();
        b.BeginInit();
        b.CacheOption = BitmapCacheOption.OnLoad;
        b.StreamSource = s;
        b.EndInit();
        b.Freeze();
        return b;
    }

    /// <summary>
    /// Pravi stranice na zahtev (jednu po jednu), pa ni dugacak PDF ne puni memoriju.
    /// Svaka strana se uklapa u papir; polozene strane se rotiraju.
    /// </summary>
    sealed class Stranice : DocumentPaginator
    {
        const double Dpi = 300;
        readonly int _broj;
        readonly Size _papir;
        readonly double _margina;
        readonly Func<int, (double w, double h)> _velicina;
        readonly Func<int, double, BitmapSource> _crtaj;

        public Stranice(int broj, Size papir, double margina,
            Func<int, (double w, double h)> velicina, Func<int, double, BitmapSource> crtaj)
        {
            _broj = broj; _papir = papir; _margina = margina; _velicina = velicina; _crtaj = crtaj;
        }

        public override DocumentPage GetPage(int i)
        {
            var (w, h) = _velicina(i);
            var rotiraj = w > h; // polozena strana na uspravnom papiru
            double sirina = _papir.Width - 2 * _margina, visina = _papir.Height - 2 * _margina;
            if (rotiraj) (sirina, visina) = (visina, sirina);
            var skala = Math.Min(sirina / w, visina / h);
            double rw = w * skala, rh = h * skala;

            var slika = _crtaj(i, Math.Max(1, rw / 96 * Dpi));

            var vizual = new DrawingVisual();
            using (var dc = vizual.RenderOpen())
            {
                dc.DrawRectangle(Brushes.White, null, new Rect(_papir));
                dc.PushTransform(new TranslateTransform(_papir.Width / 2, _papir.Height / 2));
                if (rotiraj) dc.PushTransform(new RotateTransform(90));
                dc.DrawImage(slika, new Rect(-rw / 2, -rh / 2, rw, rh));
                if (rotiraj) dc.Pop();
                dc.Pop();
            }
            var r = new Rect(_papir);
            return new DocumentPage(vizual, _papir, r, r);
        }

        public override bool IsPageCountValid => true;
        public override int PageCount => _broj;
        public override Size PageSize { get => _papir; set { } }
        public override IDocumentPaginatorSource? Source => null;
    }

    // ------------------------------------------------------------------ pomocno

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool GetDefaultPrinter(System.Text.StringBuilder? buf, ref int size);

    [DllImport("winspool.drv", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool SetDefaultPrinter(string name);

    static string? PodrazumevaniStampac()
    {
        var n = 0;
        GetDefaultPrinter(null, ref n);
        if (n <= 0) return null;
        var sb = new System.Text.StringBuilder(n);
        return GetDefaultPrinter(sb, ref n) ? sb.ToString() : null;
    }

    public void Dispose()
    {
        if (_word != null)
        {
            try
            {
                for (var i = 0; i < 600 && Convert.ToInt32(_word.BackgroundPrintingStatus) > 0; i++) Thread.Sleep(100);
                if (Convert.ToInt32(_word.Documents.Count) == 0) _word.Quit(SaveChanges: 0);
            }
            catch { }
            try { Marshal.FinalReleaseComObject((object)_word); } catch { }
            _word = null;
        }
        if (_excel != null)
        {
            try { if (Convert.ToInt32(_excel.Workbooks.Count) == 0) _excel.Quit(); } catch { }
            try { Marshal.FinalReleaseComObject((object)_excel); } catch { }
            _excel = null;
        }
        _red?.Dispose();
        _server?.Dispose();

        // Excel (i Word u rezervnoj varijanti) zna da promeni podrazumevani stampac - vrati ga
        try
        {
            if (_stariPodrazumevani != null && PodrazumevaniStampac() != _stariPodrazumevani)
                SetDefaultPrinter(_stariPodrazumevani);
        }
        catch { }
    }
}
