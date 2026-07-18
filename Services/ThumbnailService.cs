using DocumentMarker_B_.Core;
using DocumentMarker_B_.Models;
using PdfiumViewer;
using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media.Imaging;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Core;

namespace DocumentMarker_B_.Services
{
    public static class ThumbnailService
    {
        // Dosyaların küçük resimlerini (Thumbnail) asenkron olarak arka planda yükler.
        public static async Task LoadThumbnailsAsync(List<DocumentRecord> records, bool isPreviewEnabled, string cacheDir)
        {
            foreach (var record in records)
            {
                if (!isPreviewEnabled) break;
                if (record.Thumbnail != null) continue; // Zaten yüklendiyse pas geç (Performans)

                string ext = Path.GetExtension(record.FilePath).ToLower();

                if (ext == ".docx" || ext == ".doc" || ext == ".txt" || ext == ".lnk")
                {
                    Application.Current.Dispatcher.Invoke(() =>
                    {
                        var iconSource = GetSystemIcon(record.FilePath);
                        if (iconSource != null) record.Thumbnail = iconSource;
                    });
                    continue;
                }

                if (ext == ".jpg" || ext == ".png")
                {
                    Application.Current.Dispatcher.Invoke(() =>
                    {
                        var bitmap = new BitmapImage();
                        bitmap.BeginInit();
                        bitmap.CacheOption = BitmapCacheOption.OnLoad; // Dosya kilitlemesini önler
                        bitmap.UriSource = new Uri(record.FilePath);
                        bitmap.EndInit();
                        bitmap.Freeze(); // RAM'de kilitler, thread'ler arası geçişi güvenli yapar
                        record.Thumbnail = bitmap;
                    });
                    continue;
                }

                string thumbPath = Path.Combine(cacheDir, $"{record.Id}_{record.PageNumber}.jpg");

                if (!File.Exists(thumbPath) && File.Exists(record.FilePath))
                    await GenerateThumbnailAsync(record, thumbPath);

                if (File.Exists(thumbPath))
                {
                    Application.Current.Dispatcher.Invoke(() =>
                    {
                        var bitmap = new BitmapImage();
                        bitmap.BeginInit();
                        bitmap.CacheOption = BitmapCacheOption.OnLoad;
                        bitmap.UriSource = new Uri(thumbPath);
                        bitmap.EndInit();
                        bitmap.Freeze();
                        record.Thumbnail = bitmap;
                    });
                }
            }
        }

        // NativeMethods üzerinden Windows Çekirdeğine inip uygulamanın orjinal ikonunu koparır
        private static BitmapSource GetSystemIcon(string path)
        {
            string ext = Path.GetExtension(path).ToLower();
            string exePath = null;

            try
            {
                uint pcchOut = 0;
                NativeMethods.AssocQueryString(0, 2, ext, null, null, ref pcchOut);
                if (pcchOut > 0)
                {
                    System.Text.StringBuilder sb = new System.Text.StringBuilder((int)pcchOut);
                    NativeMethods.AssocQueryString(0, 2, ext, null, sb, ref pcchOut);
                    exePath = sb.ToString();
                }
            }
            catch { }

            string targetPath = (!string.IsNullOrEmpty(exePath) && File.Exists(exePath)) ? exePath : path;

            try
            {
                Guid iid = typeof(IShellItemImageFactory).GUID;
                NativeMethods.SHCreateItemFromParsingName(targetPath, IntPtr.Zero, iid, out IShellItemImageFactory factory);
                if (factory != null)
                {
                    IntPtr hBitmap;
                    factory.GetImage(new SIZE(256, 256), SIIGBF.SIIGBF_ICONONLY, out hBitmap);
                    if (hBitmap != IntPtr.Zero)
                    {
                        BitmapSource icon = System.Windows.Interop.Imaging.CreateBitmapSourceFromHBitmap(
                            hBitmap, IntPtr.Zero, Int32Rect.Empty, BitmapSizeOptions.FromEmptyOptions());
                        NativeMethods.DeleteObject(hBitmap);
                        Marshal.ReleaseComObject(factory);
                        icon.Freeze();
                        return icon;
                    }
                    Marshal.ReleaseComObject(factory);
                }
            }
            catch { }

            return null;
        }

        // Ağır I/O işlemlerini Task.Run ile başka bir Thread'e atarak arayüzün (UI) donmasını engelleriz
        private static async Task GenerateThumbnailAsync(DocumentRecord record, string outPath)
        {
            string ext = Path.GetExtension(record.FilePath).ToLower();

            await Task.Run(() =>
            {
                try
                {
                    if (ext == ".pdf")
                    {
                        using (var pdfDoc = PdfDocument.Load(record.FilePath))
                        {
                            if (record.PageNumber <= pdfDoc.PageCount)
                            {
                                using (var image = pdfDoc.Render(record.PageNumber - 1, 300, 420, 300, 300, PdfRenderFlags.CorrectFromDpi))
                                {
                                    image.Save(outPath, System.Drawing.Imaging.ImageFormat.Jpeg);
                                }
                            }
                        }
                    }
                    else if (ext == ".pptx" || ext == ".ppt")
                    {
                        var pptApp = new PowerPoint.Application();
                        var pres = pptApp.Presentations.Open(record.FilePath, MsoTriState.msoTrue, MsoTriState.msoFalse, MsoTriState.msoFalse);
                        if (record.PageNumber <= pres.Slides.Count)
                        {
                            pres.Slides[record.PageNumber].Export(outPath, "JPG", 300, 220);
                        }
                        pres.Close();
                        pptApp.Quit();

                        Marshal.ReleaseComObject(pres);
                        Marshal.ReleaseComObject(pptApp);
                    }
                }
                catch { }
            });
        }
    }
}