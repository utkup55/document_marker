using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Windows;
using System.Windows.Media;
using Newtonsoft.Json;

namespace DocumentMarker_B_.Models
{
    public class DocumentRecord : INotifyPropertyChanged
    {
        public string Id { get; set; } = Guid.NewGuid().ToString();
        public string Name { get; set; }
        public string FilePath { get; set; }
        public int PageNumber { get; set; }
        public string FolderId { get; set; }
        public DateTime AddedDate { get; set; } = DateTime.Now;
        public DateTime LastOpenedDate { get; set; } = DateTime.Now;

        private ImageSource _thumbnail;
        [JsonIgnore]
        public ImageSource Thumbnail
        {
            get => _thumbnail;
            set
            {
                _thumbnail = value;
                OnPropertyChanged(nameof(Thumbnail));
            }
        }

        [JsonIgnore]
        public string PageCountText
        {
            get
            {
                if (string.IsNullOrEmpty(FilePath)) return $"Sayfa: {PageNumber}";
                string ext = Path.GetExtension(FilePath).ToLower();
                if (ext == ".pptx" || ext == ".ppt") return $"Slayt: {PageNumber}";
                if (ext == ".txt" || ext == ".jpg" || ext == ".png" || ext == ".lnk") return "";
                return $"Sayfa: {PageNumber}";
            }
        }

        [JsonIgnore]
        public string OriginalFileName => string.IsNullOrEmpty(FilePath) ? "" : Path.GetFileName(FilePath);

        [JsonIgnore]
        public string AddedDateText => $"Eklenme: {AddedDate:dd.MM.yyyy HH:mm}";

        [JsonIgnore]
        public string ModifiedDateText
        {
            get
            {
                try { return $"Değiştirilme: {(File.Exists(FilePath) ? File.GetLastWriteTime(FilePath).ToString("dd.MM.yyyy HH:mm") : "-")}"; }
                catch { return "Değiştirilme: Hata"; }
            }
        }

        private bool _isMissing = false;
        [JsonIgnore]
        public bool IsMissing
        {
            get => _isMissing;
            set
            {
                if (_isMissing != value)
                {
                    _isMissing = value;
                    OnPropertyChanged(nameof(IsMissing));
                }
            }
        }

        private bool _isModified = false;
        [JsonIgnore]
        public bool IsModified
        {
            get => _isModified;
            set
            {
                if (_isModified != value)
                {
                    _isModified = value;
                    OnPropertyChanged(nameof(IsModified));
                }
            }
        }

        public void UpdateStatus()
        {
            OnPropertyChanged(nameof(IsMissing));
            OnPropertyChanged(nameof(IsModified));
            OnPropertyChanged(nameof(ModifiedDateText));
        }

        public event PropertyChangedEventHandler PropertyChanged;
        protected virtual void OnPropertyChanged(string propertyName)
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
        }
    }

    public class FolderModel
    {
        public string Id { get; set; } = Guid.NewGuid().ToString();
        public string Name { get; set; }
        public string ParentFolderId { get; set; } = null;
        public bool IsPinned { get; set; } = false;

        [JsonIgnore]
        public List<FolderModel> SubFolders { get; set; } = new List<FolderModel>();
    }

    public class ProjectData
    {
        public string LastFolderId { get; set; } = null;

        // C#'ın 30 hata vermesini engelleyen, ayarların kaydedildiği değişkenler
        public bool IsDarkTheme { get; set; } = true;
        public bool ShowPreview { get; set; } = true;
        public bool ShowOriginalName { get; set; } = false;
        public bool ShowPath { get; set; } = false;
        public bool ShowPageNo { get; set; } = false;
        public bool ShowAddDate { get; set; } = false;
        public bool ShowModDate { get; set; } = false;
        public string CurrentSort { get; set; } = "DateDesc";

        public List<DocumentRecord> AllRecords { get; set; } = new List<DocumentRecord>();
        public List<FolderModel> Folders { get; set; } = new List<FolderModel>();
    }
}