using System;
using System.Collections.Generic;
using System.Data;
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
using MahApps.Metro.Controls;
using wpfAng_Mat.Class;

namespace wpfAng_Mat.Shared
{
    /// <summary>
    /// Interaction logic for SelectionWindow.xaml
    /// </summary>
    public partial class SelectionWindow : MetroWindow
    {
        public string sSelectionType;
        public SelectionWindow()
        {
            InitializeComponent();
        }

        private void WSelectionWindow_Loaded(object sender, RoutedEventArgs e)
        {
            string sSQL = "";
            switch (sSelectionType)
            {
                case "Commodity":
                    sSQL = "SELECT DISTINCT(Descrip) FROM DR_Master";
                    break;
                default:
                    break;
            }

            DBCls dB = new DBCls();
            using (DataTable dt = dB.GetDataTable("SELECT DISTINCT(Descrip) FROM DR_Master;"))
            {
                if (dt.Rows.Count > 0)
                {
                    int iCnt = 0;
                    List<CommodityItem> items = new List<CommodityItem>();
                    foreach (DataRow Rw in dt.Rows)
                    {
                        System.Windows.Controls.CheckBox Chk = new System.Windows.Controls.CheckBox();
                        Chk.Name = "Chk_" + iCnt.ToString("00");
                        Chk.Content = Rw[0].ToString();
                        Chk.Margin = new Thickness(0, 2, 0, 0);
                        Chk.IsChecked = true;
                        //varCls.CHECKSSELECTION.Add(Chk);
                        items.Add(new CommodityItem() { Commodity = Rw[0].ToString(), IsSelected = true });
                    }
                }
            }

        }
    }
    public class CommodityItem
    {
        public string Commodity { get; set; }
        public bool IsSelected { get; set; }
    }
}
