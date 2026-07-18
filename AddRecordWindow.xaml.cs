using DocumentMarker_B_.Models;
using PdfiumViewer;
using System;
using System.Diagnostics;
using System.IO;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Xml;

namespace DocumentMarker_B_
{
    public partial class AddRecordWindow : Window
    {
        public DocumentRecord Result { get; private set; }
        private string _selectedFilePath = "";
        private DocumentRecord _editRecord = null;

        public AddRecordWindow(string currentFolderId = null)
        {
            InitializeComponent();
            this.Title = "Yeni Kayıt Ekle";
        }

        public AddRecordWindow(string initialPath, string currentFolderId = null) : this(currentFolderId)
        {
            SetFile(initialPath);
        }

        public AddRecordWindow(DocumentRecord editRecord)
        {
            InitializeComponent();
            _editRecord = editRecord;
            this.Title = "Dosya Yolunu ve Bilgileri Değiştir";
            SetFile(editRecord.FilePath);
            NameBox.Text = editRecord.Name;
            PageBox.Text = editRecord.PageNumber.ToString();
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            if (e.Key == Key.Escape) this.Close();
            if (e.Key == Key.Back && !(Keyboard.FocusedElement is TextBox)) this.Close();
            if (e.Key == Key.Enter)
            {
                Save_Click(null, null);
                e.Handled = true;
            }
        }

        private void MainTabControl_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (MainTabControl.SelectedIndex == 1)
            {
                NameLabel.Text = "Kayıt Ön Eki (İsteğe Bağlı):";
                NameBox.ToolTip = "Yazacağınız isim, Python ile çekilen dosyanın adının başına (isim_dosya) şeklinde otomatik eklenir.";
            }
            else
            {
                NameLabel.Text = "Kayıt veya Klasör Adı:";
                NameBox.ToolTip = null;
            }
        }

        private void SetFile(string path)
        {
            _selectedFilePath = path;
            FilePathText.Text = path;

            // Klasik sekmedeysek ismi otomatik doldur, Python sekmesindeyse kullanıcının yazdığı ön eki koru
            if (MainTabControl.SelectedIndex == 0 && (string.IsNullOrWhiteSpace(NameBox.Text) || _editRecord == null))
            {
                NameBox.Text = Path.GetFileNameWithoutExtension(path);
            }

            if (_editRecord == null) PageBox.Text = "1";

            string ext = Path.GetExtension(path).ToLower();
            PageBox.IsEnabled = !(ext == ".txt" || ext == ".jpg" || ext == ".png" || ext == ".lnk");
        }

        private void SelectFile_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "Dökümanlar (*.pdf;*.docx;*.doc;*.pptx;*.txt;*.jpg;*.png;*.lnk)|*.pdf;*.docx;*.doc;*.pptx;*.txt;*.jpg;*.png;*.lnk"
            };
            if (dialog.ShowDialog() == true) SetFile(dialog.FileName);
        }

        private async void PythonFetch_Click(object sender, RoutedEventArgs e)
        {
            ErrorPanel.Visibility = Visibility.Collapsed;
            string docId = PythonIdBox.Text.Trim();
            string docVer = PythonVerBox.Text.Trim();

            // Sınır tamamen esnetildi, maksimum 20 hane kontrolü devrede
            if (string.IsNullOrWhiteSpace(docId) || docId.Length > 20)
            {
                ShowError("ID boş bırakılamaz ve maksimum 20 hane olabilir.", false);
                return;
            }

            if (!string.IsNullOrWhiteSpace(docVer))
            {
                if (!int.TryParse(docVer, out int parsedVer) || parsedVer <= 0)
                {
                    ShowError("Versiyon alanı sadece pozitif bir tam sayı olmalıdır.", false);
                    return;
                }
            }

            string pythonScriptPath = @"C:\Users\Administrator\source\repos\Document_Marker(B)\Python\Python.py";
            if (!File.Exists(pythonScriptPath))
            {
                ShowError($"Sistem hatası: Python betiği bulunamadı:\n{pythonScriptPath}", false);
                return;
            }

            try
            {
                PythonBtn.IsEnabled = false;
                PythonBtn.Content = "Aranıyor...";

                string args = $"-X utf8 \"{pythonScriptPath}\" \"{docId}\"";
                if (!string.IsNullOrWhiteSpace(docVer)) args += $" \"{docVer}\"";

                var processStartInfo = new ProcessStartInfo
                {
                    FileName = "python",
                    Arguments = args,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    UseShellExecute = false,
                    CreateNoWindow = true,
                    StandardOutputEncoding = System.Text.Encoding.UTF8,
                    StandardErrorEncoding = System.Text.Encoding.UTF8
                };
                processStartInfo.EnvironmentVariables["PYTHONIOENCODING"] = "utf-8";

                using (var process = new Process { StartInfo = processStartInfo })
                {
                    process.Start();
                    string output = await process.StandardOutput.ReadToEndAsync();
                    string error = await process.StandardError.ReadToEndAsync();
                    process.WaitForExit();

                    PythonBtn.IsEnabled = true;
                    PythonBtn.Content = "Sorgula";
                    output = output.Trim();

                    if (output.StartsWith("ERROR:"))
                    {
                        ShowError(output.Substring(6).Trim(), false);
                    }
                    else if (!string.IsNullOrWhiteSpace(output) && File.Exists(output))
                    {
                        // KÖK DEĞİŞİKLİK: NameBox.Text içeriği ezilmez! Sadece dosya yolu atanır.
                        SetFile(output);
                        ShowError($"Sistem Başarılı: {Path.GetFileName(output)} sisteme bağlandı.", true);
                    }
                    else
                    {
                        ShowError("Bilinmeyen bir hata oluştu veya dosya yolu geçersiz.\nDetay: " + error, false);
                    }
                }
            }
            catch (Exception ex)
            {
                PythonBtn.IsEnabled = true;
                PythonBtn.Content = "Sorgula";
                ShowError("Python işlemi başlatılamadı. Bilgisayarınızda Python yüklü mu?\nDetay: " + ex.Message, false);
            }
        }

        private void Save_Click(object sender, RoutedEventArgs e)
        {
            ErrorPanel.Visibility = Visibility.Collapsed;

            // Python sekmesinde dosya seçilmeden (boş) kayıt yapılması / bug üretilmesi engellenir
            if (MainTabControl.SelectedIndex == 1 && string.IsNullOrWhiteSpace(FilePathText.Text))
            {
                ShowError("Veritabanı sekmesinde klasör oluşturulamaz. Önce geçerli bir belge sorgulayın.", false);
                return;
            }

            if (string.IsNullOrWhiteSpace(FilePathText.Text) && string.IsNullOrWhiteSpace(NameBox.Text))
            {
                ShowError("Geçerli bir dosya yolu veya kayıt adı belirtilmelidir.", false);
                return;
            }

            _selectedFilePath = FilePathText.Text.Trim();
            if (!string.IsNullOrWhiteSpace(_selectedFilePath) && !File.Exists(_selectedFilePath))
            {
                ShowError("Girilen dosya konumda bulunamadı.", false);
                return;
            }

            if (!int.TryParse(PageBox.Text, out int pageNum) || pageNum <= 0)
            {
                ShowError("Sayfa verisi pozitif bir tam sayı formatında olmalıdır.", false);
                return;
            }

            if (!string.IsNullOrWhiteSpace(_selectedFilePath))
            {
                string ext = Path.GetExtension(_selectedFilePath).ToLower();
                int maxPage = GetPageCount(_selectedFilePath, ext);
                if (maxPage > 0 && pageNum > maxPage)
                {
                    ShowError($"Hedef dosya maksimum {maxPage} sınırına sahip.", false);
                    return;
                }
            }

            // KÖK ENTEGRASYON: Ön ek (Prefix) birleştirme mantığı sadece bu save anında çalışır
            string finalName = NameBox.Text.Trim();
            if (MainTabControl.SelectedIndex == 1) // Eğer veritabanı sekmesindeysek
            {
                string baseFileName = Path.GetFileNameWithoutExtension(_selectedFilePath);
                if (!string.IsNullOrWhiteSpace(finalName))
                {
                    finalName = $"{finalName}_{baseFileName}"; // babu_111-2 formatı üretilir
                }
                else
                {
                    finalName = baseFileName;
                }
            }
            else
            {
                if (string.IsNullOrWhiteSpace(finalName))
                {
                    finalName = Path.GetFileNameWithoutExtension(_selectedFilePath);
                }
            }

            if (_editRecord != null)
            {
                _editRecord.Name = finalName;
                _editRecord.FilePath = _selectedFilePath;
                _editRecord.PageNumber = pageNum;
                this.DialogResult = true;
                this.Close();
                return;
            }

            Result = new DocumentRecord
            {
                Name = finalName,
                FilePath = _selectedFilePath,
                PageNumber = pageNum
            };

            this.DialogResult = true;
            this.Close();
        }

        private void ShowError(string msg, bool isSuccess)
        {
            ErrorText.Text = msg;
            if (isSuccess)
            {
                ErrorPanel.Background = new SolidColorBrush(Color.FromArgb(0x44, 0xA6, 0xE3, 0xA1));
                ErrorPanel.BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#A6E3A1"));
                ErrorText.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#A6E3A1"));
            }
            else
            {
                ErrorPanel.Background = new SolidColorBrush(Color.FromArgb(0x44, 0xF3, 0x8B, 0xA8));
                ErrorPanel.BorderBrush = Application.Current.Resources["DangerBrush"] as Brush;
                ErrorText.Foreground = Application.Current.Resources["DangerBrush"] as Brush;
            }
            ErrorPanel.Visibility = Visibility.Visible;
        }

        private int GetPageCount(string filePath, string ext)
        {
            try
            {
                switch (ext)
                {
                    case ".pdf": return GetPdfPageCount(filePath);
                    case ".docx":
                    case ".doc": return GetDocxPageCount(filePath);
                    case ".pptx": return GetPptxSlideCount(filePath);
                    case ".txt":
                    case ".jpg":
                    case ".png":
                    case ".lnk": return 1;
                    default: return 0;
                }
            }
            catch { return 0; }
        }

        private int GetPdfPageCount(string filePath)
        {
            try { using (var pdfDoc = PdfDocument.Load(filePath)) return pdfDoc.PageCount; } catch { return 0; }
        }

        private int GetDocxPageCount(string filePath)
        {
            Microsoft.Office.Interop.Word.Application app = null;
            Microsoft.Office.Interop.Word.Document doc = null;
            try
            {
                app = new Microsoft.Office.Interop.Word.Application { Visible = false };
                doc = app.Documents.Open(filePath, ReadOnly: true, AddToRecentFiles: false, Visible: false);
                return doc.ComputeStatistics(Microsoft.Office.Interop.Word.WdStatistic.wdStatisticPages);
            }
            catch { return 0; }
            finally
            {
                if (doc != null) { doc.Close(false); System.Runtime.InteropServices.Marshal.ReleaseComObject(doc); }
                if (app != null) { app.Quit(); System.Runtime.InteropServices.Marshal.ReleaseComObject(app); }
            }
        }

        private int GetPptxSlideCount(string filePath)
        {
            int count = 0;
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = new System.IO.Compression.ZipArchive(fs, System.IO.Compression.ZipArchiveMode.Read))
            {
                foreach (var entry in zip.Entries)
                {
                    if (Regex.IsMatch(entry.FullName, @"^ppt/slides/slide\d+\.xml$", RegexOptions.IgnoreCase)) count++;
                }
            }
            return count;
        }
    }
}