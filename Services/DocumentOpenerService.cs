using DocumentMarker_B_.Core;
using DocumentMarker_B_.Models;
using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using Word = Microsoft.Office.Interop.Word;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Core;

namespace DocumentMarker_B_.Services
{
    public static class DocumentOpenerService
    {
        private static Word.Application _wordApp = null;

        // Dosya açma işleminin beyni. Uzantıyı tespit eder, ilgili operasyonu tetikler.
        public static void OpenRecord(DocumentRecord record, Action onFileMissing)
        {
            if (!File.Exists(record.FilePath))
            {
                MessageBox.Show("Dosya bulunamadı:\n" + record.FilePath, "Hata", MessageBoxButton.OK, MessageBoxImage.Warning);
                onFileMissing?.Invoke(); // Arayüze "dosya kayıp, durumları güncelle" mesajı gönderir
                return;
            }

            string ext = Path.GetExtension(record.FilePath).ToLower();
            try
            {
                switch (ext)
                {
                    case ".pdf": OpenPdf(record.FilePath, record.PageNumber); break;
                    case ".docx":
                    case ".doc": OpenDocx(record.FilePath, record.PageNumber); break;
                    case ".pptx":
                    case ".ppt": OpenPptx(record.FilePath, record.PageNumber); break;
                    default: Process.Start(new ProcessStartInfo { FileName = record.FilePath, UseShellExecute = true }); break;
                }
            }
            catch (Exception ex) { MessageBox.Show("Hata oluştu:\n" + ex.Message, "Hata", MessageBoxButton.OK, MessageBoxImage.Error); }
        }

        private static async void OpenPdf(string filePath, int page)
        {
            string acrobat = FindExe(new[] {
                @"C:\Program Files\Adobe\Acrobat DC\Acrobat\Acrobat.exe",
                @"C:\Program Files (x86)\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
                @"C:\Program Files\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
                @"D:\Program Files\Adobe\Acrobat DC\Acrobat\Acrobat.exe",
                @"D:\Program Files (x86)\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe",
                @"D:\Program Files\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe"
            });

            if (!string.IsNullOrEmpty(acrobat))
            {
                Process.Start(new ProcessStartInfo { FileName = acrobat, Arguments = $"/A \"page={page}\" \"{filePath}\"", UseShellExecute = false });
                await Task.Delay(800);
                string fileName = Path.GetFileName(filePath);
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(filePath);
                Process[] processes = Process.GetProcesses().Where(p => p.ProcessName.IndexOf("acrobat", StringComparison.OrdinalIgnoreCase) >= 0 || p.ProcessName.IndexOf("acrord32", StringComparison.OrdinalIgnoreCase) >= 0).ToArray();
                Process openAcrobat = null;

                foreach (var p in processes)
                {
                    if (!string.IsNullOrEmpty(p.MainWindowTitle) && (p.MainWindowTitle.IndexOf(fileName, StringComparison.OrdinalIgnoreCase) >= 0 || p.MainWindowTitle.IndexOf(fileNameWithoutExt, StringComparison.OrdinalIgnoreCase) >= 0))
                    { openAcrobat = p; break; }
                }

                if (openAcrobat != null)
                {
                    // Acrobat'ı zorla öne getirip, klavye kısayollarıyla (SendKeys) sayfaya zıplatma hack'i
                    NativeMethods.ShowWindow(openAcrobat.MainWindowHandle, 9);
                    NativeMethods.SetForegroundWindow(openAcrobat.MainWindowHandle);
                    await Task.Delay(100); System.Windows.Forms.SendKeys.SendWait("^+n");
                    await Task.Delay(100); System.Windows.Forms.SendKeys.SendWait(page.ToString());
                    await Task.Delay(50); System.Windows.Forms.SendKeys.SendWait("{ENTER}");
                }
            }
            else
            {
                Process.Start(new ProcessStartInfo { FileName = $"{new Uri(filePath).AbsoluteUri}#page={page}", UseShellExecute = true });
            }
        }

        private static void OpenDocx(string filePath, int page)
        {
            if (_wordApp == null || !IsWordAlive()) _wordApp = new Word.Application { Visible = true, ScreenUpdating = true };
            Word.Document doc = null;
            string normalizedPath = Path.GetFullPath(filePath).ToLowerInvariant();

            foreach (Word.Document openDoc in _wordApp.Documents)
                if (Path.GetFullPath(openDoc.FullName).ToLowerInvariant() == normalizedPath) { doc = openDoc; break; }

            if (doc == null) doc = _wordApp.Documents.Open(filePath);

            doc.Activate();
            _wordApp.ActiveWindow.View.Type = Word.WdViewType.wdPrintView;
            try { _wordApp.ActiveWindow.ActivePane.VerticalPercentScrolled = 100; } catch { }

            var range = doc.GoTo(Word.WdGoToItem.wdGoToPage, Word.WdGoToDirection.wdGoToAbsolute, page);
            object collapseStart = Word.WdCollapseDirection.wdCollapseStart;
            range.Collapse(ref collapseStart);
            range.Select();
            _wordApp.ActiveWindow.ScrollIntoView(range, Start: true);
            _wordApp.Activate();
        }

        private static bool IsWordAlive() { try { var _ = _wordApp.Version; return true; } catch { _wordApp = null; return false; } }

        // VBScript motoru ile PowerPoint'e zorla slayt atlatan otomasyon
        private static void OpenPptx(string filePath, int slide)
        {
            if (slide <= 1) { Process.Start(new ProcessStartInfo { FileName = filePath, UseShellExecute = true }); return; }
            string vbsPath = Path.Combine(Path.GetTempPath(), "goto_slide.vbs");
            string vbsContent = "Dim ppApp\r\nDim ppPres\r\nSet ppApp = CreateObject(\"PowerPoint.Application\")\r\nppApp.Visible = True\r\nSet ppPres = ppApp.Presentations.Open(\"" + filePath.Replace("\\", "\\\\") + "\")\r\nppApp.ActiveWindow.View.GotoSlide " + slide + "\r\nSet ppPres = Nothing\r\nSet ppApp = Nothing\r\n";
            File.WriteAllText(vbsPath, vbsContent);
            Process.Start(new ProcessStartInfo { FileName = "wscript.exe", Arguments = $"\"{vbsPath}\"", UseShellExecute = false, CreateNoWindow = true });
        }

        private static string FindExe(string[] candidates) { foreach (var p in candidates) if (File.Exists(p)) return p; return null; }
    }
}