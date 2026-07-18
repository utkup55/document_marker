using System;
using System.IO;
using System.Text.RegularExpressions;
using PdfiumViewer;
using Word = Microsoft.Office.Interop.Word;

namespace DocumentMarker_B_.Services
{
    public static class DocumentAnalyzerService
    {
        // Gönderdiğin dosyanın uzantısına bakar ve ilgili uzmana (metoda) yönlendirir.
        public static int GetPageCount(string filePath, string ext)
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

        // PDF dosyasını okuyup toplam sayfa sayısını döndürür.
        private static int GetPdfPageCount(string filePath)
        {
            try { using (var pdfDoc = PdfDocument.Load(filePath)) return pdfDoc.PageCount; } catch { return 0; }
        }

        // Word uygulamasını arka planda gizlice açar, sayfa sayısını hesaplar ve kapatır.
        private static int GetDocxPageCount(string filePath)
        {
            Word.Application app = null;
            Word.Document doc = null;
            try
            {
                app = new Word.Application { Visible = false };
                doc = app.Documents.Open(filePath, ReadOnly: true, AddToRecentFiles: false, Visible: false);
                return doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages);
            }
            catch { return 0; }
            finally
            {
                // Bellekte hayalet Word kalmaması için dükkanı temizleyip kilitler.
                if (doc != null) { doc.Close(false); System.Runtime.InteropServices.Marshal.ReleaseComObject(doc); }
                if (app != null) { app.Quit(); System.Runtime.InteropServices.Marshal.ReleaseComObject(app); }
            }
        }

        // PowerPoint'i açmadan (Zip mantığıyla) içindeki slayt dosyalarını (XML) sayarak roket hızında sonuç verir.
        private static int GetPptxSlideCount(string filePath)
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