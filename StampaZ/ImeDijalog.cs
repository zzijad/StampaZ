using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Effects;

namespace StampaZ;

/// <summary>Mali zaobljeni prozor za unos imena (posao stampe).</summary>
public static class ImeDijalog
{
    public static string? Pitaj(Window vlasnik, string pitanje, string pocetno)
    {
        string? rezultat = null;
        var app = Application.Current;

        var polje = new TextBox { Style = (Style)app.FindResource("Gola"), Text = pocetno, FontSize = 14 };
        var okvir = new Border { Style = (Style)app.FindResource("PilulaOkvir"), Child = polje, Margin = new Thickness(0, 12, 0, 18) };
        var ok = new Button { Content = "Sačuvaj", Style = (Style)app.FindResource("Primarno"), IsDefault = true, MinWidth = 120 };
        var otkazi = new Button { Content = "Otkaži", IsCancel = true, MinWidth = 100, Margin = new Thickness(0, 0, 8, 0) };

        var dugmad = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Center };
        dugmad.Children.Add(otkazi);
        dugmad.Children.Add(ok);

        var sadrzaj = new StackPanel();
        sadrzaj.Children.Add(new TextBlock { Text = pitanje, FontSize = 15, FontWeight = FontWeights.SemiBold, TextWrapping = TextWrapping.Wrap });
        sadrzaj.Children.Add(okvir);
        sadrzaj.Children.Add(dugmad);

        var kartica = new Border
        {
            Background = Brushes.White,
            CornerRadius = new CornerRadius(20),
            Padding = new Thickness(24, 20, 24, 20),
            Margin = new Thickness(20),
            Child = sadrzaj,
            Effect = new DropShadowEffect { BlurRadius = 30, ShadowDepth = 4, Direction = 270, Opacity = 0.18, Color = Color.FromRgb(0x1E, 0x2A, 0x50) },
        };

        var w = new Window
        {
            Owner = vlasnik,
            WindowStyle = WindowStyle.None,
            AllowsTransparency = true,
            Background = Brushes.Transparent,
            ResizeMode = ResizeMode.NoResize,
            ShowInTaskbar = false,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            Width = 440,
            SizeToContent = SizeToContent.Height,
            FontFamily = vlasnik.FontFamily,
            FontSize = 13,
            Content = kartica,
        };
        kartica.MouseLeftButtonDown += (_, e) => { if (e.ButtonState == MouseButtonState.Pressed) w.DragMove(); };
        ok.Click += (_, _) => { rezultat = polje.Text; w.DialogResult = true; };
        w.Loaded += (_, _) => { polje.Focus(); polje.SelectAll(); };

        return w.ShowDialog() == true ? rezultat : null;
    }
}
