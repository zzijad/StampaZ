using System.IO;
using System.IO.Pipes;
using System.Windows;

namespace StampaZ;

/// <summary>
/// Jedna instanca: kada se StampaZ pokrene iz menija "Pošalji u" dok je vec otvoren,
/// fajlovi se prosledjuju otvorenom prozoru i dodaju u red.
/// </summary>
public partial class App : Application
{
    const string Ime = "StampaZ_7f3c2a";
    Mutex? _mutex;

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        _mutex = new Mutex(true, Ime, out var prva);
        if (!prva)
        {
            try
            {
                using var klijent = new NamedPipeClientStream(".", Ime, PipeDirection.Out);
                klijent.Connect(2000);
                using var w = new StreamWriter(klijent);
                foreach (var a in e.Args) w.WriteLine(Path.GetFullPath(a));
                w.WriteLine("<<prikazi>>");
            }
            catch { /* otvoreni prozor ne odgovara - ipak nista */ }
            Shutdown();
            return;
        }

        var prozor = new MainWindow();
        MainWindow = prozor;
        prozor.Show();
        if (e.Args.Length > 0) prozor.DodajFajlove(e.Args.Select(Path.GetFullPath), sortiraj: true);

        var nit = new Thread(() => Slusaj(prozor)) { IsBackground = true };
        nit.Start();
    }

    void Slusaj(MainWindow prozor)
    {
        while (true)
        {
            try
            {
                using var server = new NamedPipeServerStream(Ime, PipeDirection.In);
                server.WaitForConnection();
                using var r = new StreamReader(server);
                var fajlovi = new List<string>();
                string? linija;
                while ((linija = r.ReadLine()) != null && linija != "<<prikazi>>") fajlovi.Add(linija);
                Dispatcher.Invoke(() =>
                {
                    if (fajlovi.Count > 0) prozor.DodajFajlove(fajlovi, sortiraj: true);
                    if (prozor.WindowState == WindowState.Minimized) prozor.WindowState = WindowState.Normal;
                    prozor.Activate();
                });
            }
            catch { Thread.Sleep(500); }
        }
    }

    protected override void OnExit(ExitEventArgs e)
    {
        _mutex?.Dispose();
        base.OnExit(e);
    }
}
