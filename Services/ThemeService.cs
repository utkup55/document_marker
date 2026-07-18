using DocumentMarker_B_.Core;
using System;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;

namespace DocumentMarker_B_.Services
{
    public static class ThemeService
    {
        // Uygulamanın tüm dinamik renk paletini tema moduna göre baştan çizer.
        public static void ApplyThemeColors(bool isDarkTheme, Window window)
        {
            if (isDarkTheme)
            {
                window.Resources["BgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#11111B"));
                window.Resources["PanelBgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#1E1E2E"));
                window.Resources["CardBgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#181825"));
                window.Resources["TextBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#CDD6F4"));
                window.Resources["SubTextBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#A6ADC8"));
                window.Resources["BorderBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#313244"));
            }
            else
            {
                window.Resources["BgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F2F2F7"));
                window.Resources["PanelBgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FFFFFF"));
                window.Resources["CardBgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F9F9F9"));
                window.Resources["TextBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#1C1C1E"));
                window.Resources["SubTextBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#636366"));
                window.Resources["BorderBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#D1D1D6"));
            }
        }

        // Pencerenin en üstteki Windows barını (Title Bar) temaya göre koyu veya açık yapar.
        public static void ApplyDarkTitleBar(bool isDarkTheme, Window window)
        {
            try
            {
                IntPtr hwnd = new WindowInteropHelper(window).Handle;
                if (hwnd == IntPtr.Zero) return;

                int isDark = isDarkTheme ? 1 : 0;
                NativeMethods.DwmSetWindowAttribute(hwnd, 20, ref isDark, sizeof(int));
                NativeMethods.DwmSetWindowAttribute(hwnd, 19, ref isDark, sizeof(int));
            }
            catch { /* Hata yutulur (Windows eski sürümse) */ }
        }

        // Diyalog pencereleri yüklenirken title bar temasını uygulamak için olay (event) atar.
        public static void ApplyDarkTitleBarToDialog(bool isDarkTheme, Window dialog)
        {
            dialog.SourceInitialized += (s, e) => ApplyDarkTitleBar(isDarkTheme, dialog);
        }
    }
}