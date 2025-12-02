using MahApps.Metro.Controls;
using System;
using System.Collections.Generic;
using System.DirectoryServices.ActiveDirectory;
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
using wpfAng_Mat.Class;

namespace wpfAng_Mat
{
    /// <summary>
    /// Interaction logic for winMainMenu.xaml
    /// </summary>
    public partial class winMainMenu : MetroWindow
    {
        public winMainMenu()
        {
            InitializeComponent();
        }

        private void WMainMenu_Loaded(object sender, RoutedEventArgs e)
        {
            if (!System.IO.Directory.Exists($"{varCls.DATAFOLDER}\\DATA\\")) { System.IO.Directory.CreateDirectory($"{varCls.DATAFOLDER}\\DATA\\"); }
            if (!System.IO.Directory.Exists($"{varCls.DATAFOLDER}\\LOG\\")) { System.IO.Directory.CreateDirectory($"{varCls.DATAFOLDER}\\LOG\\"); }
            if (!System.IO.Directory.Exists($"{varCls.DATAFOLDER}\\LABELS\\")) { System.IO.Directory.CreateDirectory($"{varCls.DATAFOLDER}\\LABELS\\"); }
            if (!System.IO.Directory.Exists($"{varCls.DATAFOLDER}\\FILES\\")) { System.IO.Directory.CreateDirectory($"{varCls.DATAFOLDER}\\FILES\\"); }
            if (!System.IO.Directory.Exists($"{varCls.DATAFOLDER}\\LABELS\\PNG\\")) { System.IO.Directory.CreateDirectory($"{varCls.DATAFOLDER}\\LABELS\\PNG\\"); }
        }

        private void tlManufactura_Click(object sender, RoutedEventArgs e)
        {
            winMain MMain = new winMain();
            this.Hide();
            MMain.ShowDialog();
            this.Show();
        }

        private void tlAlmacen_Click(object sender, RoutedEventArgs e)
        {
            winWarehouse MWarehouse = new winWarehouse();
            this.Hide();
            MWarehouse.ShowDialog();
            this.Show();
        }

        private void btnConfig_Click(object sender, RoutedEventArgs e)
        {
            winConfig wwConfig = new winConfig();
            GlbCls.ApplyEffect(this);
            wwConfig.ShowDialog();
            GlbCls.ClearEffect(this);
        }


    }
}
