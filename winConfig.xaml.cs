using MahApps.Metro.Controls;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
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
    /// Interaction logic for winConfig.xaml
    /// </summary>
    public partial class winConfig : MetroWindow
    {
        string sPath = varCls.DATAFOLDER + @"\DATA\";

        public winConfig()
        {
            InitializeComponent();
        }

        private void wConfig_Loaded(object sender, RoutedEventArgs e)
        {
            if (System.IO.File.Exists($"{sPath}Config.txt"))
            {
                string sZebra = "";
                StreamReader objReader = new System.IO.StreamReader($"{sPath}Config.txt");
                txtPlantCode.Text = objReader.ReadLine();
                objReader.Peek();
                txtHostNameIpServer.Text = objReader.ReadLine();
                objReader.Peek();
                txtSQLInstance.Text = objReader.ReadLine();
                objReader.Peek();
                //txtStation.Text = objReader.ReadLine();
                //objReader.Peek();
                sZebra = objReader.ReadLine();
                txtZebraLocal.Text = sZebra;
                objReader.Peek();
                objReader.Close();
                objReader.Dispose();
            }
        }

        private void SaveConfig()
        {
            //string sZebra = "";
            //string sRenglon = null;
            Stream strStreamW = null;
            StreamWriter strStreamWriter = null;
            //string ContenidoArchivo = null;
            if (!System.IO.Directory.Exists(sPath))
                System.IO.Directory.CreateDirectory(sPath);
            //try
            //{
                if (System.IO.File.Exists($"{sPath}Config.txt") == false)
                    strStreamW = File.Create($"{sPath}Config.txt"); // lo creamos
                else
                {
                    File.Delete($"{sPath}Config.txt"); // Abrimos el archivo
                    strStreamW = File.Create($"{sPath}Config.txt");
                }
                strStreamWriter = new StreamWriter(strStreamW, System.Text.Encoding.Default); // tipo de codificacion para escritura

                // escribimos en el archivo
                strStreamWriter.WriteLine(txtPlantCode.Text.ToUpper().Trim());
                strStreamWriter.WriteLine(txtHostNameIpServer.Text.ToUpper().Trim());
                strStreamWriter.WriteLine(txtSQLInstance.Text.ToUpper().Trim());
                strStreamWriter.WriteLine(txtZebraLocal.Text.ToUpper().Trim());
                strStreamWriter.Close(); // cerramos 
                strStreamWriter.Dispose();
                strStreamW.Dispose();

                try
                {
                    DBCls dB = new DBCls();
                } catch (Exception ex)
                {

                }
                
                //varCls.ZPLLABELORI = dB.ExecuteScaler($@"SELECT ZPL FROM Sy_Labels WHERE LabelName = 'DRKANBAN4X3ORI' AND Dpi = {varCls.ZEBRADPI};", CommandType.Text).ToString();
                //varCls.ZPLLABELALT = dB.ExecuteScaler($@"SELECT ZPL FROM Sy_Labels WHERE LabelName = 'DRKANBAN4X3SMA' AND Dpi = {varCls.ZEBRADPI};", CommandType.Text).ToString();
                //varCls.ZPLALTCONTAINERSBYLABELALT = dB.ExecuteScaler("SELECT ParamValue FROM Sy_Params WHERE ParamName = 'DRKANBANALT';", CommandType.Text).ToString();
            //}
            //catch (Exception ex)
            //{
            //    SaveConfig();
            //}
            this.Close();
        }

        private void btnPrinters_Click(object sender, RoutedEventArgs e)
        {
            string sPrinter = "";
            winPrinters frmP = new winPrinters();
            frmP.PrinterSel = sPrinter;
            frmP.ShowDialog();
            sPrinter = frmP.PrinterSel.Trim();
            if (sPrinter.Length > 0)
            {
                txtZebraLocal.Text = sPrinter;
            }
        }

        private void btnConfigMenu_Click(object sender, RoutedEventArgs e)
        {
            SaveConfig();
        }
    }
}
