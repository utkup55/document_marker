using DocumentMarker_B_.Models;
using System;
using System.IO;
using System.Text.RegularExpressions;
using System.Windows;
using PdfiumViewer;

namespace DocumentMarker_B_
{
    // kayıt ekleme penceresinin temel işlevleri tanımlandı
    public partial class AddRecordWindow : Window
    {
        public DocumentRecord Result { get; private set; }
        private string _selectedFilePath = "";

        public AddRecordWindow()
        {
            InitializeComponent();
        }

        // dışarıdan dosya yolu alındığında çalışacak başlangıç ayarlandı
        public AddRecordWindow(string initialPath) : this()
        {
            SetFile(initialPath);
        }

        private void SetFile(string path)
        {
            _selectedFilePath = path;
            FilePathText.Text = path;
            NameBox.Text = Path.GetFileNameWithoutExtension(path);
            PageBox.Text = "1";
        }

        // windows dosya seçici üzerinden filtreli döküman seçimi sağlandı
        private void SelectFile_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new Microsoft.Win32.OpenFileDialog
            {
                Filter = "Dökümanlar (*.pdf;*.docx;*.doc;*.pptx)|*.pdf;*.docx;*.doc;*.pptx"
            };

            if (dialog.ShowDialog() == true)
                SetFile(dialog.FileName);
        }

        // girilen verilerin doğruluğu kontrol edilip yeni kayıt nesnesi oluşturuldu
        private void Save_Click(object sender, RoutedEventArgs e)
        {
            ErrorPanel.Visibility = Visibility.Collapsed;

            if (string.IsNullOrEmpty(_selectedFilePath) || !File.Exists(_selectedFilePath))
            {
                ShowError("Lütfen geçerli bir dosya seçiniz!");
                return;
            }

            if (!int.TryParse(PageBox.Text, out int pageNum) || pageNum <= 0)
            {
                ShowError("Sayfa numarası geçersiz! Pozitif bir sayı giriniz.");
                return;
            }

            string ext = Path.GetExtension(_selectedFilePath).ToLower();
            int maxPage = GetPageCount(_selectedFilePath, ext);

            if (maxPage > 0 && pageNum > maxPage)
            {
                string label = ext == ".pptx" ? "slayt" : "sayfa";
                ShowError($"HATA: Bu dosyada toplam {maxPage} {label} var.\n{pageNum}. {label} mevcut değil!");
                return;
            }

            Result = new DocumentRecord
            {
                Name = string.IsNullOrWhiteSpace(NameBox.Text)
                    ? Path.GetFileNameWithoutExtension(_selectedFilePath)
                    : NameBox.Text,
                FilePath = _selectedFilePath,
                PageNumber = pageNum
            };

            this.DialogResult = true;
            this.Close();
        }

        private void ShowError(string msg)
        {
            ErrorText.Text = msg;
            ErrorPanel.Visibility = Visibility.Visible;
        }

        // dosya uzantısına göre sayfa hesaplama motorlarına yönlendirildi
        private int GetPageCount(string filePath, string ext)
        {
            try
            {
                switch (ext)
                {
                    case ".pdf": return GetPdfPageCount(filePath);
                    case ".docx":
                    case ".doc":
                        return GetDocxPageCount(filePath);
                    case ".pptx": return GetPptxSlideCount(filePath);
                    default: return 0;
                }
            }
            catch { return 0; }
        }

        // pdf dosyalarının sayfa sayısı pdfium kütüphanesi ile hesaplandı
        private int GetPdfPageCount(string filePath)
        {
            try
            {
                using (var pdfDoc = PdfDocument.Load(filePath))
                {
                    return pdfDoc.PageCount;
                }
            }
            catch { return 0; }
        }

        // word dosyaları arka planda görünmez olarak açılarak sayfa sayısı çekildi
        private int GetDocxPageCount(string filePath)
        {
            Microsoft.Office.Interop.Word.Application app = null;
            Microsoft.Office.Interop.Word.Document doc = null;
            try
            {
                app = new Microsoft.Office.Interop.Word.Application { Visible = false };
                doc = app.Documents.Open(
                    filePath,
                    ReadOnly: true,
                    AddToRecentFiles: false,
                    Visible: false
                );
                int pages = doc.ComputeStatistics(Microsoft.Office.Interop.Word.WdStatistic.wdStatisticPages);
                return pages;
            }
            catch { return 0; }
            finally
            {
                if (doc != null)
                {
                    doc.Close(false);
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(doc);
                }
                if (app != null)
                {
                    app.Quit();
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(app);
                }
            }
        }

        // powerpoint dosyaları zip olarak okunup içindeki xml yapılarından hızla sayıldı
        private int GetPptxSlideCount(string filePath)
        {
            int count = 0;
            using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = new System.IO.Compression.ZipArchive(fs, System.IO.Compression.ZipArchiveMode.Read))
            {
                foreach (var entry in zip.Entries)
                {
                    if (Regex.IsMatch(entry.FullName, @"^ppt/slides/slide\d+\.xml$", RegexOptions.IgnoreCase))
                        count++;
                }
            }
            return count;
        }
    }
}