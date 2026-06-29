using System.Windows;

namespace DocumentMarker_B_

{

    public partial class NameInputDialog : Window

    {

        public string InputText => TxtInput.Text;

        public NameInputDialog() { InitializeComponent(); TxtInput.Focus(); }

        private void Ok_Click(object sender, RoutedEventArgs e) { this.DialogResult = true; this.Close(); }

    }

}

