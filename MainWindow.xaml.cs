using DocumentMarker_B_.Models;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Word = Microsoft.Office.Interop.Word;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Core;
using PdfiumViewer;

namespace DocumentMarker_B_
{
    public partial class MainWindow : Window
    {
        private ProjectData _data;
        private string _currentFolderId = null;
        private bool _isDarkTheme = true;
        private string _currentSort = "DateDesc";
        private Word.Application _wordApp = null;
        private string _cacheDir;

        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        // windows başlık çubuğu api tanımlamaları yapıldı
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        // ana pencere başlatılıp veriler belleğe yüklendi
        public MainWindow()
        {
            InitializeComponent();
            _data = RecordStorage.Load();
            RecordList.Tag = "List";

            _cacheDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Thumbnails");
            if (!Directory.Exists(_cacheDir)) Directory.CreateDirectory(_cacheDir);

            BuildFolderTree();
            this.Loaded += MainWindow_Loaded;
        }

        // dışarıdan argüman olarak gönderilen dosyalar işlendi
        private void MainWindow_Loaded(object sender, RoutedEventArgs e)
        {
            ApplyDarkTitleBar();
            RefreshExplorer();

            string[] args = Environment.GetCommandLineArgs();
            if (args.Length > 1)
            {
                string filePath = args[1];
                if (File.Exists(filePath))
                {
                    var win = new AddRecordWindow(filePath);
                    if (win.ShowDialog() == true && win.Result != null)
                    {
                        win.Result.FolderId = _currentFolderId;
                        win.Result.AddedDate = DateTime.Now;
                        _data.AllRecords.Add(win.Result);
                        RecordStorage.Save(_data);
                        RefreshExplorer();
                    }
                }
            }
        }

        // başlık çubuğu rengi seçili temaya göre güncellendi
        private void ApplyDarkTitleBar()
        {
            IntPtr hwnd = new System.Windows.Interop.WindowInteropHelper(this).Handle;
            int isDark = _isDarkTheme ? 1 : 0;
            DwmSetWindowAttribute(hwnd, 20, ref isDark, sizeof(int));
            DwmSetWindowAttribute(hwnd, 19, ref isDark, sizeof(int));
        }

        // özel tasarımlı silme onay penceresi oluşturuldu
        private bool ShowDarkConfirmDialog(string title, string message)
        {
            Window dialog = new Window
            {
                Title = title,
                Width = 400,
                Height = 200,
                WindowStartupLocation = WindowStartupLocation.CenterOwner,
                Owner = this,
                WindowStyle = WindowStyle.ToolWindow,
                ResizeMode = ResizeMode.NoResize,
                Background = Application.Current.Resources["PanelBgBrush"] as Brush,
                Foreground = Application.Current.Resources["TextBrush"] as Brush
            };

            StackPanel sp = new StackPanel { Margin = new Thickness(20), VerticalAlignment = VerticalAlignment.Center };
            sp.Children.Add(new TextBlock { Text = message, TextWrapping = TextWrapping.Wrap, FontSize = 14, Margin = new Thickness(0, 0, 0, 20) });

            StackPanel btnPanel = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };

            Button btnYes = new Button { Content = "Evet, Sil", Width = 90, Height = 35, Margin = new Thickness(0, 0, 10, 0), Background = Application.Current.Resources["DangerBrush"] as Brush, Foreground = Brushes.Black, FontWeight = FontWeights.Bold };
            btnYes.Click += (s, e) => { dialog.DialogResult = true; dialog.Close(); };

            Button btnNo = new Button { Content = "İptal", Width = 90, Height = 35, Background = Application.Current.Resources["CardBgBrush"] as Brush, Foreground = Application.Current.Resources["TextBrush"] as Brush };
            btnNo.Click += (s, e) => { dialog.DialogResult = false; dialog.Close(); };

            btnPanel.Children.Add(btnYes);
            btnPanel.Children.Add(btnNo);
            sp.Children.Add(btnPanel);
            dialog.Content = sp;

            ApplyDarkTitleBarToDialog(dialog);
            return dialog.ShowDialog() == true;
        }

        private void ApplyDarkTitleBarToDialog(Window win)
        {
            win.SourceInitialized += (s, e) => {
                IntPtr hwnd = new System.Windows.Interop.WindowInteropHelper(win).Handle;
                int isDark = _isDarkTheme ? 1 : 0;
                DwmSetWindowAttribute(hwnd, 20, ref isDark, sizeof(int));
                DwmSetWindowAttribute(hwnd, 19, ref isDark, sizeof(int));
            };
        }

        // klasör hiyerarşisi oluşturulup arayüze bağlandı
        private void BuildFolderTree()
        {
            var folderMap = new Dictionary<string, FolderModel>();
            var rootFolders = new List<FolderModel>();

            foreach (var f in _data.Folders) { f.SubFolders = new List<FolderModel>(); folderMap[f.Id] = f; }

            foreach (var f in _data.Folders)
            {
                if (string.IsNullOrEmpty(f.ParentFolderId)) rootFolders.Add(f);
                else if (folderMap.ContainsKey(f.ParentFolderId)) folderMap[f.ParentFolderId].SubFolders.Add(f);
            }
            FolderTreeView.ItemsSource = null;
            FolderTreeView.ItemsSource = rootFolders;
        }

        private HashSet<string> GetAllDescendantFolderIds(string folderId)
        {
            var result = new HashSet<string>();
            if (folderId == null) return result;
            var queue = new Queue<string>();
            queue.Enqueue(folderId);

            while (queue.Count > 0)
            {
                string current = queue.Dequeue();
                result.Add(current);
                foreach (var child in _data.Folders.Where(f => f.ParentFolderId == current))
                    queue.Enqueue(child.Id);
            }
            return result;
        }

        // kayıt listesi filtrelenip arayüz güncellendi
        private void RefreshExplorer()
        {
            List<DocumentRecord> records;

            if (_currentFolderId == null)
            {
                CurrentPathText.Text = "Ana Dizin (Tüm Kayıtlar)";
                BackBtn.Visibility = Visibility.Collapsed;
                DeleteFolderBtn.Visibility = Visibility.Collapsed;
                records = _data.AllRecords.ToList();
            }
            else
            {
                var currentFolder = _data.Folders.Find(x => x.Id == _currentFolderId);
                CurrentPathText.Text = currentFolder != null ? currentFolder.Name : "Bilinmeyen Klasör";
                BackBtn.Visibility = Visibility.Visible;
                DeleteFolderBtn.Visibility = Visibility.Visible;

                var allIds = GetAllDescendantFolderIds(_currentFolderId);
                records = _data.AllRecords.Where(x => x.FolderId != null && allIds.Contains(x.FolderId)).ToList();
            }

            if (SearchBox != null && !string.IsNullOrWhiteSpace(SearchBox.Text))
            {
                string query = SearchBox.Text.ToLower();
                records = records.Where(r => r.Name.ToLower().Contains(query)).ToList();
            }

            records = _currentSort switch
            {
                "DateDesc" => records.OrderByDescending(r => r.AddedDate).ToList(),
                "DateAsc" => records.OrderBy(r => r.AddedDate).ToList(),
                "NameAsc" => records.OrderBy(r => r.Name).ToList(),
                "NameDesc" => records.OrderByDescending(r => r.Name).ToList(),
                _ => records.OrderByDescending(r => r.AddedDate).ToList()
            };

            RecordList.ItemsSource = null;
            RecordList.ItemsSource = records;

            if (PreviewToggle.IsChecked == true)
            {
                _ = LoadThumbnailsAsync(records);
            }

            RecordList.UpdateLayout();
        }

        private void SearchBox_TextChanged(object sender, TextChangedEventArgs e) { RefreshExplorer(); }

        private void PreviewToggle_Click(object sender, RoutedEventArgs e) { RefreshExplorer(); }

        private async Task LoadThumbnailsAsync(List<DocumentRecord> records)
        {
            foreach (var record in records)
            {
                if (PreviewToggle.IsChecked != true) break;
                if (record.Thumbnail != null) continue;

                string thumbPath = Path.Combine(_cacheDir, $"{record.Id}_{record.PageNumber}.jpg");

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

        // pdf ve powerpoint dosyalarından asenkron olarak önizleme resimleri üretildi
        private async Task GenerateThumbnailAsync(DocumentRecord record, string outPath)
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

                        System.Runtime.InteropServices.Marshal.ReleaseComObject(pres);
                        System.Runtime.InteropServices.Marshal.ReleaseComObject(pptApp);
                    }
                }
                catch { }
            });
        }

        private void SortBtn_Click(object sender, RoutedEventArgs e) { if (SortBtn.ContextMenu != null) SortBtn.ContextMenu.IsOpen = true; }
        private void Sort_DateDesc_Click(object sender, RoutedEventArgs e) { _currentSort = "DateDesc"; RefreshExplorer(); }
        private void Sort_DateAsc_Click(object sender, RoutedEventArgs e) { _currentSort = "DateAsc"; RefreshExplorer(); }
        private void Sort_NameAsc_Click(object sender, RoutedEventArgs e) { _currentSort = "NameAsc"; RefreshExplorer(); }
        private void Sort_NameDesc_Click(object sender, RoutedEventArgs e) { _currentSort = "NameDesc"; RefreshExplorer(); }

        private void FolderTreeView_SelectedItemChanged(object sender, RoutedPropertyChangedEventArgs<object> e)
        {
            var selected = FolderTreeView.SelectedItem as FolderModel;
            if (selected != null) { _currentFolderId = selected.Id; RefreshExplorer(); }
        }

        private void BackBtn_Click(object sender, RoutedEventArgs e)
        {
            if (_currentFolderId == null) return;
            var currentFolder = _data.Folders.Find(x => x.Id == _currentFolderId);
            if (currentFolder != null) { _currentFolderId = currentFolder.ParentFolderId; RefreshExplorer(); }
        }

        private void AddFolder_Click(object sender, RoutedEventArgs e)
        {
            var inputWin = new NameInputDialog();
            if (inputWin.ShowDialog() == true && !string.IsNullOrWhiteSpace(inputWin.InputText))
            {
                var newFolder = new FolderModel { Name = inputWin.InputText, ParentFolderId = _currentFolderId };
                _data.Folders.Add(newFolder);
                RecordStorage.Save(_data);
                BuildFolderTree();
                _currentFolderId = newFolder.Id;
                RefreshExplorer();
            }
        }

        // seçilen klasör silinip içerisindeki dosyalar kök dizine alındı
        private void DeleteFolder_Click(object sender, RoutedEventArgs e)
        {
            if (_currentFolderId == null) return;
            var currentFolder = _data.Folders.Find(x => x.Id == _currentFolderId);
            if (currentFolder == null) return;

            if (ShowDarkConfirmDialog("Klasörü Sil", $"'{currentFolder.Name}' klasörünü silmek istiyor musunuz?\n\nİçindeki kayıtlar silinmez, ana dizine taşınır."))
            {
                var allIds = GetAllDescendantFolderIds(_currentFolderId);
                foreach (var rec in _data.AllRecords.Where(x => x.FolderId != null && allIds.Contains(x.FolderId))) rec.FolderId = null;

                _data.Folders.RemoveAll(f => allIds.Contains(f.Id));
                RecordStorage.Save(_data);
                _currentFolderId = currentFolder.ParentFolderId;
                BuildFolderTree();
                RefreshExplorer();
            }
        }

        private void GlobalAddRecord_Click(object sender, RoutedEventArgs e)
        {
            var win = new AddRecordWindow();
            if (win.ShowDialog() == true && win.Result != null)
            {
                win.Result.FolderId = _currentFolderId;
                win.Result.AddedDate = DateTime.Now;
                _data.AllRecords.Add(win.Result);
                RecordStorage.Save(_data);
                RefreshExplorer();
            }
        }

        private void ContextDelete_Click(object sender, RoutedEventArgs e)
        {
            var record = (sender as FrameworkElement)?.DataContext as DocumentRecord;
            if (record != null)
            {
                if (ShowDarkConfirmDialog("Kaydı Sil", $"'{record.Name}' kaydını silmek istediğinize emin misiniz?"))
                {
                    _data.AllRecords.Remove(record);
                    RecordStorage.Save(_data);
                    RefreshExplorer();
                }
            }
        }

        private void ViewList_Click(object sender, RoutedEventArgs e) { RecordList.Tag = "List"; RefreshExplorer(); }
        private void ViewGrid_Click(object sender, RoutedEventArgs e) { RecordList.Tag = "Grid"; RefreshExplorer(); }

        // tema değiştirilip renk paleti uygulandı
        private void ToggleTheme_Click(object sender, RoutedEventArgs e)
        {
            _isDarkTheme = !_isDarkTheme;
            ApplyDarkTitleBar();

            if (_isDarkTheme)
            {
                Application.Current.Resources["BgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#11111B"));
                Application.Current.Resources["PanelBgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#1E1E2E"));
                Application.Current.Resources["CardBgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#181825"));
                Application.Current.Resources["TextBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#CDD6F4"));
                Application.Current.Resources["SubTextBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#A6ADC8"));
                Application.Current.Resources["BorderBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#313244"));
            }
            else
            {
                Application.Current.Resources["BgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F2F2F7"));
                Application.Current.Resources["PanelBgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#FFFFFF"));
                Application.Current.Resources["CardBgBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F9F9F9"));
                Application.Current.Resources["TextBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#1C1C1E"));
                Application.Current.Resources["SubTextBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#636366"));
                Application.Current.Resources["BorderBrush"] = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#D1D1D6"));
            }
        }

        private void Window_DragOver(object sender, DragEventArgs e) { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effects = DragDropEffects.Copy; e.Handled = true; }

        // sürüklenen dosyalar listeye dahil edildi
        private void Window_Drop(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(DataFormats.FileDrop)) return;
            string[] paths = (string[])e.Data.GetData(DataFormats.FileDrop);
            string[] allowedExtensions = { ".pdf", ".docx", ".doc", ".pptx", ".ppt" };

            bool dataChanged = false;

            foreach (string path in paths)
            {
                if (Directory.Exists(path))
                {
                    var newFolder = new FolderModel { Name = Path.GetFileName(path), ParentFolderId = _currentFolderId };
                    _data.Folders.Add(newFolder);
                    foreach (string file in Directory.GetFiles(path, "*.*", SearchOption.AllDirectories))
                    {
                        string ext2 = Path.GetExtension(file).ToLower();
                        string fileName = Path.GetFileName(file);

                        if (fileName.StartsWith("~$")) continue;

                        if (Array.Exists(allowedExtensions, x => x == ext2))
                        {
                            _data.AllRecords.Add(new DocumentRecord { Name = Path.GetFileNameWithoutExtension(file), FilePath = file, PageNumber = 1, FolderId = newFolder.Id, AddedDate = DateTime.Now });
                            dataChanged = true;
                        }
                    }
                    _currentFolderId = newFolder.Id;
                }
                else if (File.Exists(path))
                {
                    if (Path.GetFileName(path).StartsWith("~$")) continue;

                    var win = new AddRecordWindow(path);
                    if (win.ShowDialog() == true && win.Result != null)
                    {
                        win.Result.FolderId = _currentFolderId;
                        win.Result.AddedDate = DateTime.Now;
                        _data.AllRecords.Add(win.Result);
                        dataChanged = true;
                    }
                }
            }

            if (dataChanged)
            {
                RecordStorage.Save(_data);
                BuildFolderTree();
                RefreshExplorer();
            }
        }

        private void RecordCard_MouseDown(object sender, MouseButtonEventArgs e)
        {
            if (e.ClickCount == 2)
            {
                var record = (sender as FrameworkElement)?.DataContext as DocumentRecord;
                if (record != null) OpenRecord(record);
            }
        }

        private void ContextOpen_Click(object sender, RoutedEventArgs e)
        {
            var record = (sender as FrameworkElement)?.DataContext as DocumentRecord;
            if (record != null) OpenRecord(record);
        }

        // dosya uzantısına göre hedef uygulamada açıldı
        private void OpenRecord(DocumentRecord record)
        {
            if (!File.Exists(record.FilePath))
            {
                MessageBox.Show("Dosya bulunamadı:\n" + record.FilePath, "Hata", MessageBoxButton.OK, MessageBoxImage.Warning);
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

        // pdf dosyası belirtilen sayfada açıldı
        private async void OpenPdf(string filePath, int page)
        {
            string acrobat = FindExe(new[] { @"C:\Program Files\Adobe\Acrobat DC\Acrobat\Acrobat.exe", @"C:\Program Files (x86)\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe", @"C:\Program Files\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe" });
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
                    ShowWindow(openAcrobat.MainWindowHandle, 9); SetForegroundWindow(openAcrobat.MainWindowHandle);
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

        // word belgesi belirtilen sayfaya kaydırıldı
        private void OpenDocx(string filePath, int page)
        {
            if (_wordApp == null || !IsWordAlive()) _wordApp = new Word.Application { Visible = true, ScreenUpdating = true };
            Word.Document doc = null;
            string normalizedPath = Path.GetFullPath(filePath).ToLowerInvariant();
            foreach (Word.Document openDoc in _wordApp.Documents) if (Path.GetFullPath(openDoc.FullName).ToLowerInvariant() == normalizedPath) { doc = openDoc; break; }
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

        private bool IsWordAlive() { try { var _ = _wordApp.Version; return true; } catch { _wordApp = null; return false; } }

        // powerpoint sunumu belirtilen slaytta başlatıldı
        private void OpenPptx(string filePath, int slide)
        {
            if (slide <= 1) { Process.Start(new ProcessStartInfo { FileName = filePath, UseShellExecute = true }); return; }
            string vbsPath = Path.Combine(Path.GetTempPath(), "goto_slide.vbs");
            string vbsContent = "Dim ppApp\r\nDim ppPres\r\nSet ppApp = CreateObject(\"PowerPoint.Application\")\r\nppApp.Visible = True\r\nSet ppPres = ppApp.Presentations.Open(\"" + filePath.Replace("\\", "\\\\") + "\")\r\nppApp.ActiveWindow.View.GotoSlide " + slide + "\r\nSet ppPres = Nothing\r\nSet ppApp = Nothing\r\n";
            File.WriteAllText(vbsPath, vbsContent);
            Process.Start(new ProcessStartInfo { FileName = "wscript.exe", Arguments = $"\"{vbsPath}\"", UseShellExecute = false, CreateNoWindow = true });
        }
        private string FindExe(string[] candidates) { foreach (var p in candidates) if (File.Exists(p)) return p; return null; }
    }
}