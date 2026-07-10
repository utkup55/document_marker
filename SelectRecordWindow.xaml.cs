using DocumentMarker_B_.Models;

using System.Collections.Generic;

using System.Windows;

namespace DocumentMarker_B_

{
    // kayıt seçme penceresi tanımlandı
    public partial class SelectRecordWindow : Window

    {

        public DocumentRecord SelectedRecord { get; private set; }

        public DocumentRecord NewRecord { get; private set; }

        // kullanılabilir kayıtlar arayüze aktarıldı
        public SelectRecordWindow(List<DocumentRecord> availableRecords)

        {

            InitializeComponent();

            AvailableList.ItemsSource = availableRecords;

        }

        // listeden var olan kaydın seçilmesi sağlandı
        private void SelectExisting_Click(object sender, RoutedEventArgs e)

        {

            var selected = AvailableList.SelectedItem as DocumentRecord;

            if (selected == null)

            {

                MessageBox.Show("Lütfen listeden bir kayıt seçin veya 'Sıfırdan Yeni Kayıt' butonunu kullanın.", "Uyarı", MessageBoxButton.OK, MessageBoxImage.Warning);

                return;

            }

            SelectedRecord = selected;

            DialogResult = true;

            Close();

        }

        // yeni kayıt ekleme penceresi çağrıldı
        private void CreateNew_Click(object sender, RoutedEventArgs e)

        {

            var addWin = new AddRecordWindow();

            if (addWin.ShowDialog() == true)

            {

                NewRecord = addWin.Result;

                DialogResult = true;

                Close();

            }

        }

    }

}