using MahApps.Metro.Controls;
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
using System.Windows.Shapes;

namespace wpfAng_Mat
{
    /// <summary>
    /// Interaction logic for winPrinters.xaml
    /// </summary>
    public partial class winPrinters : MetroWindow
    {
        public string PrinterSel;

        public winPrinters()
        {
            InitializeComponent();
        }

        private void WPrinters_Loaded(object sender, RoutedEventArgs e)
        {
            foreach (string printer in System.Drawing.Printing.PrinterSettings.InstalledPrinters)
            {
                if (!printer.Contains("OneNote") && !printer.Contains("Microsoft") && !printer.Contains("Fax"))
                {
                    lbPrinters.Items.Add(printer);
                }
            }
        }

        private void lbPrinters_MouseDoubleClick(object sender, MouseButtonEventArgs e)
        {
            PrinterSel = lbPrinters.SelectedItem.ToString();
            this.Close();
        }
    }
}
