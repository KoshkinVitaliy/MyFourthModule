using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;

namespace MyFourthModule
{
    /// <summary>
    /// Логика взаимодействия для MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }

        private async void GetDataButtonClick(object sender, RoutedEventArgs e)
        {
            string url = "http://localhost:4444/TransferSimulator/fullName";
            //ServerRequest request = new ServerRequest();
            string data = await new ServerRequest().GetRequestAsync(url);

            DataTextBlock.Text = GetFullName(data);
        }

        private string GetFullName(string data)
        {
            return data
                 .Substring(data.IndexOf(":") + 2)
                 .Replace("\"", "")
                 .Replace("}", "");
        }

        private void SendResultButtonClick(object sender, RoutedEventArgs e)
        {
            if(DataTextBlock.Text.Equals(""))
            {
                MessageBox.Show("Данные с сервера ещё не получены!");
            }
            else
            {
                string filePath = "C:\\Users\\admin\\source\\repos\\MyFourthModule\\ТестКейс.docx";
                int tableIndex = 1;
                int columnIndex = 1;
                string data = DataTextBlock.Text;

                WordWriter wordWriter = new WordWriter();

                wordWriter.WriteToWord(filePath, tableIndex, columnIndex, data);
            }
        }
    }
}
