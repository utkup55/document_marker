using DocumentMarker_B_.Core;
using DocumentMarker_B_.Models;
using DocumentMarker_B_.Services;
using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;

namespace DocumentMarker_B_
{
    public partial class MainWindow : Window
    {
        private ProjectData _data;
        private string _currentFolderId = null;
        private bool _isDarkTheme = true;
        private string _currentSort = "DateDesc";
        private string _cacheDir;
        private DispatcherTimer _statusTimer;
        private bool _isLoaded = false;
        private NativeMethods.POINT _dragStartPoint; // Native namespace'ten alındı

        public MainWindow()
        {
            InitializeComponent();
            _data = RecordStorage.Load();

            RecordList.Tag = "Grid";
            ViewToggleBtn.Content = "𝄘";
            ViewToggleBtn.ToolTip = "Liste Görünümüne Geç";

            _cacheDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Thumbnails");
            if (!Directory.Exists(_cacheDir)) Directory.CreateDirectory(_cacheDir);

            LoadHafizaSettings();
            BuildRootFolders();
            RootFolderList.QueryContinueDrag += RootFolderList_QueryContinueDrag;

            this.Loaded += MainWindow_Loaded;

            _statusTimer = new DispatcherTimer();
            _statusTimer.Interval = TimeSpan.FromSeconds(2);
            _statusTimer.Tick += (s, e) => UpdateFileStatuses();
            _statusTimer.Start();
        }

        private void LoadHafizaSettings()
        {
            _isDarkTheme = _data.IsDarkTheme;
            _currentSort = _data.CurrentSort ?? "DateDesc";

            CB_Preview.IsChecked = _data.ShowPreview;
            CB_OriginalName.IsChecked = _data.ShowOriginalName;
            CB_Path.IsChecked = _data.ShowPath;
            CB_PageNo.IsChecked = _data.ShowPageNo;
            CB_AddDate.IsChecked = _data.ShowAddDate;
            CB_ModDate.IsChecked = _data.ShowModDate;

            ThemeService.ApplyThemeColors(_isDarkTheme, this); // Servise paslandı
        }

        private void SaveHafizaSettings()
        {
            if (!_isLoaded) return;

            _data.IsDarkTheme = _isDarkTheme;
            _data.CurrentSort = _currentSort;
            _data.ShowPreview = CB_Preview.IsChecked == true;
            _data.ShowOriginalName = CB_OriginalName.IsChecked == true;
            _data.ShowPath = CB_Path.IsChecked == true;
            _data.ShowPageNo = CB_PageNo.IsChecked == true;
            _data.ShowAddDate = CB_AddDate.IsChecked == true;
            _data.ShowModDate = CB_ModDate.IsChecked == true;

            RecordStorage.Save(_data);
        }

        private void UpdateFileStatuses()
        {
            if (_data?.AllRecords != null)
            {
                foreach (var r in _data.AllRecords)
                {
                    bool exists = File.Exists(r.FilePath);
                    r.IsMissing = !exists;
                    if (exists)
                    {
                        try { r.IsModified = File.GetLastWriteTime(r.FilePath) > r.LastOpenedDate; }
                        catch { r.IsModified = false; }
                    }
                    else { r.IsModified = false; }
                    r.UpdateStatus();
                }
            }
        }

        private void MainWindow_Loaded(object sender, RoutedEventArgs e)
        {
            _isLoaded = true;
            ThemeService.ApplyDarkTitleBar(_isDarkTheme, this); // Servise paslandı

            string[] args = Environment.GetCommandLineArgs();
            if (!string.IsNullOrEmpty(_data.LastFolderId)) _currentFolderId = _data.LastFolderId;

            RefreshExplorer();

            if (args.Length > 1 && !args.Contains("--startup"))
            {
                string filePath = args.Last();
                if (File.Exists(filePath))
                {
                    var win = new AddRecordWindow(_currentFolderId) { Owner = this };
                    if (win.ShowDialog() == true && win.Result != null) ProcessNewRecordWindowResult(win.Result);
                }
            }
        }

        private void BuildRootFolders()
        {
            var rootFolders = _data.Folders.Where(f => f.ParentFolderId == null).OrderByDescending(f => f.IsPinned).ToList();
            RootFolderList.ItemsSource = null;
            RootFolderList.ItemsSource = rootFolders;
            if (_currentFolderId != null && rootFolders.Any(f => f.Id == _currentFolderId)) RootFolderList.SelectedValue = _currentFolderId;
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
                foreach (var child in _data.Folders.Where(f => f.ParentFolderId == current)) queue.Enqueue(child.Id);
            }
            return result;
        }

        private void RefreshExplorer()
        {
            UpdateFileStatuses();
            _data.LastFolderId = _currentFolderId;
            List<object> items = new List<object>();

            if (_currentFolderId == null)
            {
                CurrentPathText.Text = "";
                BackBtn.Visibility = Visibility.Collapsed;
                RecordList.Visibility = Visibility.Collapsed;
                EmptyStatePanel.Visibility = Visibility.Visible;
                BottomAddRecordBtn.Visibility = Visibility.Collapsed;
                SearchBox.IsEnabled = false;
                SortBtn.IsEnabled = false;
            }
            else
            {
                var currentFolder = _data.Folders.Find(x => x.Id == _currentFolderId);
                CurrentPathText.Text = currentFolder != null ? currentFolder.Name : "Bilinmeyen Klasör";
                BackBtn.Visibility = (currentFolder != null && currentFolder.ParentFolderId != null) ? Visibility.Visible : Visibility.Collapsed;
                RecordList.Visibility = Visibility.Visible;
                EmptyStatePanel.Visibility = Visibility.Collapsed;
                BottomAddRecordBtn.Visibility = Visibility.Visible;
                SearchBox.IsEnabled = true;
                SortBtn.IsEnabled = true;

                var subFolders = _data.Folders.Where(x => x.ParentFolderId == _currentFolderId).OrderBy(x => x.Name).ToList();
                var records = _data.AllRecords.Where(x => x.FolderId == _currentFolderId).ToList();

                if (SearchBox != null && !string.IsNullOrWhiteSpace(SearchBox.Text))
                {
                    string query = SearchBox.Text.ToLower();
                    subFolders = subFolders.Where(f => f.Name.ToLower().Contains(query)).ToList();
                    records = records.Where(r => r.Name.ToLower().Contains(query)).ToList();
                }

                records = _currentSort switch
                {
                    "DateDesc" => records.OrderByDescending(r => r.AddedDate).ToList(),
                    "DateAsc" => records.OrderBy(r => r.AddedDate).ToList(),
                    "NameAsc" => records.OrderBy(r => r.Name).ToList(),
                    "NameDesc" => records.OrderByDescending(r => r.Name).ToList(),
                    "ModDesc" => records.OrderByDescending(r => File.Exists(r.FilePath) ? File.GetLastWriteTime(r.FilePath) : r.AddedDate).ToList(),
                    "ModAsc" => records.OrderBy(r => File.Exists(r.FilePath) ? File.GetLastWriteTime(r.FilePath) : r.AddedDate).ToList(),
                    _ => records.OrderByDescending(r => r.AddedDate).ToList()
                };

                items.AddRange(subFolders);
                items.AddRange(records);
            }

            RecordList.ItemsSource = null;
            RecordList.ItemsSource = items;

            if (CB_Preview.IsChecked == true && items.Count > 0)
            {
                var recordsOnly = items.OfType<DocumentRecord>().ToList();
                // İşlem artık arka plan servisinde çözülüyor
                _ = ThumbnailService.LoadThumbnailsAsync(recordsOnly, true, _cacheDir);
            }
            RecordList.UpdateLayout();
        }

        private void FolderScrollViewer_PreviewMouseWheel(object sender, MouseWheelEventArgs e)
        {
            var scrollViewer = (ScrollViewer)sender;
            if (e.Delta > 0) scrollViewer.LineLeft(); else scrollViewer.LineRight();
            e.Handled = true;
        }

        private void RootFolderList_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
        {
            var pos = e.GetPosition(null);
            _dragStartPoint = new NativeMethods.POINT { X = (int)pos.X, Y = (int)pos.Y };
        }

        private void RootFolderList_MouseMove(object sender, MouseEventArgs e)
        {
            if (e.LeftButton == MouseButtonState.Pressed)
            {
                Point mousePos = e.GetPosition(null);
                double diffX = _dragStartPoint.X - mousePos.X;
                double diffY = _dragStartPoint.Y - mousePos.Y;

                if (Math.Abs(diffX) > SystemParameters.MinimumHorizontalDragDistance || Math.Abs(diffY) > SystemParameters.MinimumVerticalDragDistance)
                {
                    ListBoxItem listBoxItem = FindAncestor<ListBoxItem>((DependencyObject)e.OriginalSource);
                    if (listBoxItem != null && listBoxItem.DataContext is FolderModel folder)
                    {
                        DragPopupText.Text = folder.Name;
                        DragPopup.IsOpen = true;
                        DragDrop.DoDragDrop(listBoxItem, folder, DragDropEffects.Move);
                        DragPopup.IsOpen = false;
                    }
                }
            }
        }

        private void RootFolderList_QueryContinueDrag(object sender, QueryContinueDragEventArgs e)
        {
            if (DragPopup.IsOpen)
            {
                NativeMethods.GetCursorPos(out NativeMethods.POINT p);
                DragPopup.HorizontalOffset = p.X + 15;
                DragPopup.VerticalOffset = p.Y + 15;
            }
        }

        private void RootFolderList_DragOver(object sender, DragEventArgs e)
        {
            if (!e.Data.GetDataPresent(typeof(FolderModel)) && !e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effects = DragDropEffects.None;
                e.Handled = true;
            }
        }

        private void RootFolderList_Drop(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(typeof(FolderModel)))
            {
                FolderModel source = (FolderModel)e.Data.GetData(typeof(FolderModel));
                var targetItem = FindAncestor<ListBoxItem>((DependencyObject)e.OriginalSource);
                if (targetItem?.DataContext is FolderModel target && source.Id != target.Id)
                {
                    if (source.ParentFolderId == null && target.ParentFolderId == null)
                    {
                        int sourceIndex = _data.Folders.IndexOf(source);
                        int targetIndex = _data.Folders.IndexOf(target);
                        if (sourceIndex >= 0 && targetIndex >= 0)
                        {
                            _data.Folders.RemoveAt(sourceIndex);
                            _data.Folders.Insert(targetIndex, source);
                            RecordStorage.Save(_data);
                            BuildRootFolders();
                        }
                    }
                }
                e.Handled = true;
            }
            else if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] paths = (string[])e.Data.GetData(DataFormats.FileDrop);
                bool changed = false;
                foreach (string path in paths)
                {
                    if (Directory.Exists(path)) { ProcessDroppedDirectory(path, null); changed = true; }
                }
                if (changed) { RecordStorage.Save(_data); BuildRootFolders(); RefreshExplorer(); }
                e.Handled = true;
            }
        }

        private void RecordList_Drop(object sender, DragEventArgs e)
        {
            if (_currentFolderId == null) return;

            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] paths = (string[])e.Data.GetData(DataFormats.FileDrop);
                bool changed = false;
                string[] allowedExtensions = { ".pdf", ".docx", ".doc", ".pptx", ".ppt", ".txt", ".jpg", ".png", ".lnk" };

                foreach (string path in paths)
                {
                    if (Directory.Exists(path)) { ProcessDroppedDirectory(path, _currentFolderId); changed = true; }
                    else if (File.Exists(path))
                    {
                        string ext = Path.GetExtension(path).ToLower();
                        if (Array.Exists(allowedExtensions, x => x == ext) && !Path.GetFileName(path).StartsWith("~$"))
                        {
                            string baseName = Path.GetFileNameWithoutExtension(path);
                            string finalName = GetUniqueRecordName(baseName, _currentFolderId);
                            _data.AllRecords.Add(new DocumentRecord { Name = finalName, FilePath = path, PageNumber = 1, FolderId = _currentFolderId, AddedDate = DateTime.Now });
                            changed = true;
                        }
                    }
                }
                if (changed) { RecordStorage.Save(_data); RefreshExplorer(); }
                e.Handled = true;
            }
        }

        private string GetUniqueRecordName(string baseName, string folderId)
        {
            string newName = baseName;
            int counter = 1;
            while (_data.AllRecords.Any(r => r.FolderId == folderId && r.Name.Equals(newName, StringComparison.OrdinalIgnoreCase)))
            {
                newName = $"{baseName} ({counter})";
                counter++;
            }
            return newName;
        }

        private void ProcessDroppedDirectory(string sourcePath, string parentId)
        {
            var newFolder = new FolderModel { Name = Path.GetFileName(sourcePath), ParentFolderId = parentId };
            _data.Folders.Add(newFolder);
            foreach (string dir in Directory.GetDirectories(sourcePath)) ProcessDroppedDirectory(dir, newFolder.Id);

            string[] allowedExtensions = { ".pdf", ".docx", ".doc", ".pptx", ".ppt", ".txt", ".jpg", ".png", ".lnk" };
            foreach (string file in Directory.GetFiles(sourcePath))
            {
                string ext = Path.GetExtension(file).ToLower();
                if (Array.Exists(allowedExtensions, x => x == ext) && !Path.GetFileName(file).StartsWith("~$"))
                {
                    string baseName = Path.GetFileNameWithoutExtension(file);
                    _data.AllRecords.Add(new DocumentRecord { Name = baseName, FilePath = file, PageNumber = 1, FolderId = newFolder.Id, AddedDate = DateTime.Now });
                }
            }
        }

        private static T FindAncestor<T>(DependencyObject current) where T : DependencyObject
        {
            if (current == null) return null;
            do
            {
                if (current is T ancestor) return ancestor;
                current = System.Windows.Media.VisualTreeHelper.GetParent(current);
            } while (current != null);
            return null;
        }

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
                Background = Application.Current.Resources["PanelBgBrush"] as System.Windows.Media.Brush,
                Foreground = Application.Current.Resources["TextBrush"] as System.Windows.Media.Brush
            };

            StackPanel sp = new StackPanel { Margin = new Thickness(20), VerticalAlignment = VerticalAlignment.Center };
            sp.Children.Add(new TextBlock { Text = message, TextWrapping = TextWrapping.Wrap, FontSize = 14, Margin = new Thickness(0, 0, 0, 20) });
            StackPanel btnPanel = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right };

            Button btnYes = new Button { Content = "Evet, Sil", Width = 90, Height = 35, Margin = new Thickness(0, 0, 10, 0), Style = (Style)FindResource("ModernButton"), Background = Application.Current.Resources["AccentBrush"] as System.Windows.Media.Brush, Foreground = System.Windows.Media.Brushes.Black };
            btnYes.Click += (s, e) => { dialog.DialogResult = true; dialog.Close(); };

            Button btnNo = new Button { Content = "İptal", Width = 90, Height = 35, Style = (Style)FindResource("ModernButton"), Background = Application.Current.Resources["CardBgBrush"] as System.Windows.Media.Brush, Foreground = Application.Current.Resources["TextBrush"] as System.Windows.Media.Brush };
            btnNo.Click += (s, e) => { dialog.DialogResult = false; dialog.Close(); };

            dialog.KeyDown += (s, ev) => {
                if (ev.Key == Key.Escape) { dialog.DialogResult = false; dialog.Close(); }
                if (ev.Key == Key.Back && !(Keyboard.FocusedElement is TextBox)) { dialog.DialogResult = false; dialog.Close(); }
                if (ev.Key == Key.Enter) { dialog.DialogResult = true; dialog.Close(); }
            };

            btnPanel.Children.Add(btnYes); btnPanel.Children.Add(btnNo); sp.Children.Add(btnPanel); dialog.Content = sp;
            ThemeService.ApplyDarkTitleBarToDialog(_isDarkTheme, dialog);
            return dialog.ShowDialog() == true;
        }

        private void ShowDarkInfoDialog(string title, string message)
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
                Background = Application.Current.Resources["PanelBgBrush"] as System.Windows.Media.Brush,
                Foreground = Application.Current.Resources["TextBrush"] as System.Windows.Media.Brush
            };

            StackPanel sp = new StackPanel { Margin = new Thickness(20), VerticalAlignment = VerticalAlignment.Center };
            sp.Children.Add(new TextBlock { Text = message, TextWrapping = TextWrapping.Wrap, FontSize = 14, Margin = new Thickness(0, 0, 0, 20) });

            Button btnOk = new Button { Content = "Tamam", Width = 90, Height = 35, HorizontalAlignment = HorizontalAlignment.Right, Style = (Style)FindResource("ModernButton"), Background = Application.Current.Resources["AccentBrush"] as System.Windows.Media.Brush, Foreground = System.Windows.Media.Brushes.Black };
            btnOk.Click += (s, e) => dialog.Close();

            dialog.KeyDown += (s, ev) => {
                if (ev.Key == Key.Escape || ev.Key == Key.Enter) dialog.Close();
                if (ev.Key == Key.Back && !(Keyboard.FocusedElement is TextBox)) dialog.Close();
            };

            sp.Children.Add(btnOk); dialog.Content = sp;
            ThemeService.ApplyDarkTitleBarToDialog(_isDarkTheme, dialog);
            dialog.ShowDialog();
        }

        private void SearchBox_TextChanged(object sender, TextChangedEventArgs e) { SearchPlaceholder.Visibility = string.IsNullOrEmpty(SearchBox.Text) ? Visibility.Visible : Visibility.Hidden; RefreshExplorer(); }
        private void SettingCheckbox_Changed(object sender, RoutedEventArgs e) { if (this.IsLoaded) { SaveHafizaSettings(); RefreshExplorer(); } }
        private void SettingsBtn_Click(object sender, RoutedEventArgs e) { SettingsSidePanel.Visibility = SettingsSidePanel.Visibility == Visibility.Visible ? Visibility.Collapsed : Visibility.Visible; }
        private void CloseSettings_Click(object sender, RoutedEventArgs e) { SettingsSidePanel.Visibility = Visibility.Collapsed; }
        private void SortBtn_Click(object sender, RoutedEventArgs e) { if (SortBtn.ContextMenu != null) SortBtn.ContextMenu.IsOpen = true; }
        private void Sort_DateDesc_Click(object sender, RoutedEventArgs e) { _currentSort = "DateDesc"; SaveHafizaSettings(); RefreshExplorer(); }
        private void Sort_DateAsc_Click(object sender, RoutedEventArgs e) { _currentSort = "DateAsc"; SaveHafizaSettings(); RefreshExplorer(); }
        private void Sort_NameAsc_Click(object sender, RoutedEventArgs e) { _currentSort = "NameAsc"; SaveHafizaSettings(); RefreshExplorer(); }
        private void Sort_NameDesc_Click(object sender, RoutedEventArgs e) { _currentSort = "NameDesc"; SaveHafizaSettings(); RefreshExplorer(); }
        private void Sort_ModDesc_Click(object sender, RoutedEventArgs e) { _currentSort = "ModDesc"; SaveHafizaSettings(); RefreshExplorer(); }
        private void Sort_ModAsc_Click(object sender, RoutedEventArgs e) { _currentSort = "ModAsc"; SaveHafizaSettings(); RefreshExplorer(); }

        private void RootFolderList_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (RootFolderList.SelectedItem is FolderModel selected)
            {
                _currentFolderId = selected.Id; _data.LastFolderId = _currentFolderId; RecordStorage.Save(_data); RefreshExplorer();
            }
        }

        private void AddFolder_Click(object sender, RoutedEventArgs e)
        {
            var inputWin = new NameInputDialog() { Owner = this };
            if (inputWin.ShowDialog() == true && !string.IsNullOrWhiteSpace(inputWin.InputText))
            {
                string finalName = inputWin.InputText;
                int counter = 1;
                while (_data.Folders.Any(f => f.ParentFolderId == null && f.Name.Equals(finalName, StringComparison.OrdinalIgnoreCase))) { finalName = $"{inputWin.InputText} ({counter})"; counter++; }
                if (finalName != inputWin.InputText) ShowDarkInfoDialog("Otomatik İsimlendirme", $"Aynı isimde ana klasör bulunduğu için '{finalName}' olarak oluşturuldu.");
                var newFolder = new FolderModel { Name = finalName, ParentFolderId = null };
                _data.Folders.Add(newFolder); RecordStorage.Save(_data); BuildRootFolders(); _currentFolderId = newFolder.Id; RefreshExplorer();
            }
        }

        private void RootContextOpen_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is FolderModel folder) { _currentFolderId = folder.Id; RootFolderList.SelectedItem = null; _data.LastFolderId = _currentFolderId; RecordStorage.Save(_data); RefreshExplorer(); }
        }

        private void RootContextPin_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is FolderModel folder) { folder.IsPinned = !folder.IsPinned; RecordStorage.Save(_data); BuildRootFolders(); }
        }

        private void RootContextDelete_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is FolderModel folder)
            {
                if (ShowDarkConfirmDialog("Klasörü Sil", $"'{folder.Name}' ana klasörünü silmek istiyor musunuz? İçindeki tüm alt veriler kalıcı olarak silinir!"))
                {
                    var allIds = GetAllDescendantFolderIds(folder.Id); allIds.Add(folder.Id);
                    _data.AllRecords.RemoveAll(x => x.FolderId != null && allIds.Contains(x.FolderId));
                    _data.Folders.RemoveAll(f => allIds.Contains(f.Id));
                    if (_currentFolderId != null && allIds.Contains(_currentFolderId)) _currentFolderId = null;
                    RecordStorage.Save(_data); BuildRootFolders(); RefreshExplorer();
                }
            }
        }

        private void ContextMakeRoot_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is FolderModel folder) { folder.ParentFolderId = null; RecordStorage.Save(_data); BuildRootFolders(); RefreshExplorer(); }
        }

        private void ContextDeleteFolder_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is FolderModel folder)
            {
                if (ShowDarkConfirmDialog("Klasörü Sil", $"'{folder.Name}' klasörünü silmek istiyor musunuz? İçindeki tüm alt veriler kalıcı olarak silinir!"))
                {
                    var allIds = GetAllDescendantFolderIds(folder.Id); allIds.Add(folder.Id);
                    _data.AllRecords.RemoveAll(x => x.FolderId != null && allIds.Contains(x.FolderId));
                    _data.Folders.RemoveAll(f => allIds.Contains(f.Id));
                    RecordStorage.Save(_data); BuildRootFolders(); RefreshExplorer();
                }
            }
        }

        private void GlobalAddRecord_Click(object sender, RoutedEventArgs e)
        {
            var win = new AddRecordWindow(_currentFolderId) { Owner = this };
            if (win.ShowDialog() == true && win.Result != null) ProcessNewRecordWindowResult(win.Result);
        }

        private void ProcessNewRecordWindowResult(DocumentRecord result)
        {
            if (string.IsNullOrWhiteSpace(result.FilePath))
            {
                string finalName = result.Name;
                int counter = 1;
                while (_data.Folders.Any(f => f.ParentFolderId == _currentFolderId && f.Name.Equals(finalName, StringComparison.OrdinalIgnoreCase))) { finalName = $"{result.Name} ({counter})"; counter++; }
                if (finalName != result.Name) ShowDarkInfoDialog("Kayıt Otomatik Düzenlendi", $"Aynı isimde bir klasör bulunduğu için '{finalName}' şeklinde isimlendirildi.");
                _data.Folders.Add(new FolderModel { Name = finalName, ParentFolderId = _currentFolderId });
            }
            else
            {
                string finalName = GetUniqueRecordName(result.Name, _currentFolderId);
                if (finalName != result.Name) { result.Name = finalName; ShowDarkInfoDialog("Kayıt Otomatik Düzenlendi", $"Mevcut bir isim olduğu için kayıt '{finalName}' şeklinde isimlendirildi."); }
                result.FolderId = _currentFolderId; result.AddedDate = DateTime.Now; _data.AllRecords.Add(result);
            }
            RecordStorage.Save(_data); RefreshExplorer();
        }

        private void ContextDelete_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is DocumentRecord record)
            {
                if (ShowDarkConfirmDialog("Kaydı Sil", $"'{record.Name}' kaydını silmek istediğinize emin misiniz?")) { _data.AllRecords.Remove(record); RecordStorage.Save(_data); RefreshExplorer(); }
            }
        }

        private void ContextChangePath_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is DocumentRecord record)
            {
                var win = new AddRecordWindow(record) { Owner = this };
                if (win.ShowDialog() == true) { RecordStorage.Save(_data); RefreshExplorer(); }
            }
        }

        private void ViewToggle_Click(object sender, RoutedEventArgs e)
        {
            if (RecordList.Tag.ToString() == "List") { RecordList.Tag = "Grid"; ViewToggleBtn.Content = "𝄘"; ViewToggleBtn.ToolTip = "Liste Görünümüne Geç"; }
            else { RecordList.Tag = "List"; ViewToggleBtn.Content = "⊞"; ViewToggleBtn.ToolTip = "Izgara Görünümüne Geç"; }
            RefreshExplorer();
        }

        private void ToggleTheme_Click(object sender, RoutedEventArgs e)
        {
            _isDarkTheme = !_isDarkTheme; ThemeService.ApplyDarkTitleBar(_isDarkTheme, this); ThemeService.ApplyThemeColors(_isDarkTheme, this); SaveHafizaSettings();
        }

        private void Window_DragOver(object sender, DragEventArgs e) { if (e.Data.GetDataPresent(DataFormats.FileDrop)) e.Effects = DragDropEffects.Copy; e.Handled = true; }
        private void Window_Drop(object sender, DragEventArgs e) { }

        private void FolderCard_MouseUp(object sender, MouseButtonEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is FolderModel folder) { _currentFolderId = folder.Id; RootFolderList.SelectedItem = null; _data.LastFolderId = _currentFolderId; RecordStorage.Save(_data); RefreshExplorer(); e.Handled = true; }
        }

        private void ContextOpenFolder_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is FolderModel folder) { _currentFolderId = folder.Id; RootFolderList.SelectedItem = null; _data.LastFolderId = _currentFolderId; RecordStorage.Save(_data); RefreshExplorer(); }
        }

        private void BackBtn_Click(object sender, RoutedEventArgs e)
        {
            if (_currentFolderId == null) return;
            var currentFolder = _data.Folders.Find(x => x.Id == _currentFolderId);
            _currentFolderId = currentFolder?.ParentFolderId;
            RootFolderList.SelectedItem = null;
            if (_currentFolderId == null) BuildRootFolders();
            _data.LastFolderId = _currentFolderId; RecordStorage.Save(_data); RefreshExplorer();
        }

        private void RecordCard_MouseUp(object sender, MouseButtonEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is DocumentRecord record) { OpenRecordWithService(record); e.Handled = true; }
        }

        private void ContextOpen_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is DocumentRecord record) OpenRecordWithService(record);
        }

        private void OpenRecordWithService(DocumentRecord record)
        {
            // İşi tamamen Servis Katmanına (Business Logic) devrettik!
            DocumentOpenerService.OpenRecord(record, UpdateFileStatuses);
            RecordStorage.Save(_data); // Açılma tarihini (LastOpenedDate) kaydet
        }

        private void ContextOpenWith_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is DocumentRecord record && File.Exists(record.FilePath))
            {
                try { Process.Start(new ProcessStartInfo("rundll32.exe") { Arguments = $"shell32.dll,OpenAs_RunDLL {record.FilePath}", UseShellExecute = true }); } catch { }
            }
        }

        private void ContextOpenLocation_Click(object sender, RoutedEventArgs e)
        {
            if ((sender as FrameworkElement)?.DataContext is DocumentRecord record)
            {
                string fullPath = Path.GetFullPath(record.FilePath);
                if (File.Exists(fullPath)) Process.Start(new ProcessStartInfo { FileName = "explorer.exe", Arguments = $"/select,\"{fullPath}\"", UseShellExecute = true });
                else MessageBox.Show("Dosya bulunamadı veya taşınmış:\n" + fullPath, "Hata", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }
    }
}