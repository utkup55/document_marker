using System;
using System.IO;
using System.Windows;
using System.Windows.Threading;

namespace DocumentMarker_B_
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            try
            {
                string exePath = System.Diagnostics.Process.GetCurrentProcess().MainModule.FileName;
                string exeDir = Path.GetDirectoryName(exePath);
                Environment.CurrentDirectory = exeDir;

                string[] extensions = { ".pdf", ".docx", ".doc", ".pptx", ".ppt" };

                foreach (string ext in extensions)
                {
                    // 1. Yöntem (Genel Dosyalar İçin)
                    using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey($@"Software\Classes\SystemFileAssociations\{ext}\shell\DocExplorerAdd"))
                    {
                        key.SetValue("", "Yeni Kayıt Ekle");
                        key.SetValue("Icon", exePath);
                        using (var cmd = key.CreateSubKey("command")) { cmd.SetValue("", $"\"{exePath}\" \"%1\""); }
                    }

                    // 2. Yöntem (PowerPoint Gibi İnatçı Dosyalar İçin Kök Zorlama)
                    using (var key2 = Microsoft.Win32.Registry.CurrentUser.CreateSubKey($@"Software\Classes\{ext}\shell\DocExplorerAdd"))
                    {
                        key2.SetValue("", "Yeni Kayıt Ekle");
                        key2.SetValue("Icon", exePath);
                        using (var cmd2 = key2.CreateSubKey("command")) { cmd2.SetValue("", $"\"{exePath}\" \"%1\""); }
                    }
                }
            }
            catch { }
        }

        private void Application_DispatcherUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            MessageBox.Show($"Beklenmeyen bir durum oluştu, ancak program çalışmaya devam ediyor.\n\nHata Detayı: {e.Exception.Message}",
                            "Kritik Hata", MessageBoxButton.OK, MessageBoxImage.Error);
            e.Handled = true;
        }
    }
}