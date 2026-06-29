using System.Windows;
using System.Windows.Threading;

namespace DocumentMarker_B_
{
    public partial class App : Application
    {
        // PROGRAMIN ÇÖKMESİNİ ENGELLEYEN GLOBAL KALKAN
        private void Application_DispatcherUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
        {
            MessageBox.Show($"Beklenmeyen bir durum oluştu, ancak program çalışmaya devam ediyor.\n\nHata Detayı: {e.Exception.Message}",
                            "Kritik Hata Kalkanı",
                            MessageBoxButton.OK,
                            MessageBoxImage.Error);

            // Bu satır Windows'a "Hatayı ben hallettim, programı kapatma!" der.
            e.Handled = true;
        }
    }
}