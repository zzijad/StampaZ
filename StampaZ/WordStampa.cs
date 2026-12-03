using System.Reflection;
using System.Runtime.InteropServices;

namespace StampaZ;

/// <summary>
/// Stampa .docx fajlove preko Microsoft Word-a, jedan po jedan.
/// Svaki dokument se salje tek kada je prethodni potpuno prosledjen stampacu
/// (PrintOut sa Background = false), pa stampac dobija poslove tacno ovim redom.
/// </summary>
public static class WordStampa
{
    const int wdDoNotSaveChanges = 0;
    const int wdAlertsNone = 0;

    public static Task StampajAsync(
        IReadOnlyList<StavkaPregleda> stavke, string? stampac, int kopije,
        IProgress<(StavkaPregleda, string)> progres, CancellationToken ct)
    {
        var tcs = new TaskCompletionSource();
        var nit = new Thread(() =>
        {
            try { Stampaj(stavke, stampac, kopije, progres, ct); tcs.SetResult(); }
            catch (Exception ex) { tcs.SetException(ex); }
        });
        nit.SetApartmentState(ApartmentState.STA); // COM (Word) trazi STA nit
        nit.IsBackground = true;
        nit.Start();
        return tcs.Task;
    }

    static void Stampaj(
        IReadOnlyList<StavkaPregleda> stavke, string? stampac, int kopije,
        IProgress<(StavkaPregleda, string)> progres, CancellationToken ct)
    {
        var tip = Type.GetTypeFromProgID("Word.Application")
                  ?? throw new InvalidOperationException("Microsoft Word nije instaliran na ovom računaru.");

        dynamic word = Activator.CreateInstance(tip)
                       ?? throw new InvalidOperationException("Ne mogu da pokrenem Microsoft Word.");
        try
        {
            word.Visible = false;
            word.DisplayAlerts = wdAlertsNone;

            if (!string.IsNullOrEmpty(stampac))
                PostaviStampac(word, stampac);

            foreach (var s in stavke)
            {
                if (ct.IsCancellationRequested) break;
                progres.Report((s, "…"));

                object? docObj = null;
                try
                {
                    docObj = word.Documents.Open(
                        FileName: s.Putanja,
                        ConfirmConversions: false,
                        ReadOnly: true,
                        AddToRecentFiles: false,
                        Visible: false);
                    dynamic doc = docObj!;

                    // Background:false -> Word ceka dok posao ne ode u red stampaca
                    doc.PrintOut(Background: false, Copies: kopije);
                    progres.Report((s, "✓"));
                }
                catch (Exception ex)
                {
                    progres.Report((s, "✗"));
                    throw new InvalidOperationException(
                        $"Greška pri štampi fajla:\n{System.IO.Path.GetFileName(s.Putanja)}\n\n{ex.Message}\n\n" +
                        "Štampa je zaustavljena da se ne poremeti redosled.", ex);
                }
                finally
                {
                    if (docObj is not null)
                    {
                        try { ((dynamic)docObj).Close(SaveChanges: wdDoNotSaveChanges); } catch { }
                        Marshal.FinalReleaseComObject(docObj);
                    }
                }
            }

            // sacekaj da Word zavrsi eventualno pozadinsko slanje
            for (var i = 0; i < 600 && SafeInt(() => word.BackgroundPrintingStatus) > 0; i++)
                Thread.Sleep(100);
        }
        finally
        {
            try
            {
                // Zatvori Word samo ako u njemu nema drugih otvorenih dokumenata
                if (SafeInt(() => word.Documents.Count) == 0)
                    word.Quit(SaveChanges: wdDoNotSaveChanges);
            }
            catch { }
            Marshal.FinalReleaseComObject((object)word);
        }
    }

    /// <summary>Bira stampac samo za ovu Word sesiju, bez menjanja podrazumevanog stampaca u Windows-u.</summary>
    static void PostaviStampac(dynamic word, string stampac)
    {
        try
        {
            object wb = word.WordBasic;
            wb.GetType().InvokeMember("FilePrintSetup", BindingFlags.InvokeMethod, null, wb,
                new object[] { stampac, 1 }, null, null, new[] { "Printer", "DoNotSetAsSysDefault" });
        }
        catch
        {
            word.ActivePrinter = stampac; // rezervna varijanta
        }
    }

    static int SafeInt(Func<object> f)
    {
        try { return Convert.ToInt32(f()); } catch { return 0; }
    }
}
