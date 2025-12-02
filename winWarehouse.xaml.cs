using MahApps.Metro.Controls;
using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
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
    /// Interaction logic for winWarehouse.xaml
    /// </summary>
    public partial class winWarehouse : MetroWindow
    {
        System.Data.DataTable dT = new System.Data.DataTable();
        public winWarehouse()
        {
            InitializeComponent();
        }

        private void wWarehouse_Loaded(object sender, RoutedEventArgs e)
        {
            // habilitar hasta que exista la etiqueta de 200
            //if (!System.IO.File.Exists($"{varCls.DATAFOLDER + @"\DATA\"}ConfigDpi.json"))
            //{
            //    LoadSaveZebraDpi("SAVE");
            //}
            //LoadSaveZebraDpi("LOAD");

            DBCls dB = new DBCls();
            varCls.ZPLLABELORI = dB.ExecuteScaler($@"SELECT ZPL FROM Sy_Labels WHERE LabelName = 'NOREM4X3ORI' AND Dpi = 300;", CommandType.Text).ToString();
        }

        private void btnSearch_Click(object sender, RoutedEventArgs e)
        {
            DoSearch();
        }

        private void btnPrint_Click(object sender, RoutedEventArgs e)
        {
            GlbCls.PrintNoremLabels(dT);
        }

        private void txtPN_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                DoSearch();
            }
        }

        #region Misc
        /// <summary>
        /// 
        /// </summary>
        /// <param name="ActionType">LOAD o SAVE</param>
        private void LoadSaveZebraDpi(string ActionType)
        {
            string sPath = varCls.DATAFOLDER + @"\DATA\";
            if (ActionType == "LOAD")
            {
                if (System.IO.File.Exists($"{sPath}ConfigDpi.json"))
                {
                    string text = File.ReadAllText($"{sPath}ConfigDpi.json");
                    var jObj = JsonConvert.DeserializeObject<ZebraConfig>(text);
                    varCls.ZEBRADPI = jObj.Dpis;
                    if (varCls.ZEBRADPI == "300") { togZebraDpi.IsOn = true; } else { togZebraDpi.IsOn = false; }
                }
            }

            if (ActionType == "SAVE")
            {
                if (!System.IO.Directory.Exists(sPath)) { System.IO.Directory.CreateDirectory(sPath); }

                if (System.IO.File.Exists($"{sPath}ConfigDpi.json") == false)
                {
                    GlbCls.CreateJSONZebraConfig($"{sPath}ConfigDpi.json", "200");
                }
                else
                {
                    string sOnCont = togZebraDpi.OnContent.ToString();
                    string sOffCont = togZebraDpi.OffContent.ToString();
                    GlbCls.EditJSONZebraConfig($"{sPath}ConfigDpi.json", (togZebraDpi.IsOn) ? sOnCont : sOffCont);
                }
            }

            DBCls dB = new DBCls();
            varCls.ZPLLABELORI = dB.ExecuteScaler($@"SELECT ZPL FROM Sy_Labels WHERE LabelName = 'NOREM4X3ORI' AND Dpi = 300;", CommandType.Text).ToString();
        }
        private void togZebraDpi_Toggled(object sender, RoutedEventArgs e)
        {
            Thread.Sleep(1000);
            LoadSaveZebraDpi("SAVE");
            varCls.ZEBRADPI = (togZebraDpi.IsOn) ? "300" : "200";
        }
        #endregion

        private void DoSearch()
        {
            string sPN = txtPN.Text.Trim();
            string sR = txtRack.Text.Trim();
            string sS = txtSection.Text.Trim();
            string sL = txtLevel.Text.Trim();
            string sP = txtPosition.Text.Trim();

            string sPNCriteria = (sPN.Length > 0) ? $@"AND A.PN LIKE '%{sPN}%' " : "";
            string sRackCriteria = (sR.Length > 0) ? $@"AND R LIKE '%{sR}%' " : "";
            string sSectionCriteria = (sS.Length > 0) ? $@"AND S LIKE '%{sS}%' " : "";
            string sLevelCriteria = (sL.Length > 0) ? $@"AND L LIKE '%{sL}%' " : "";
            string sPositionCriteria = (sP.Length > 0) ? $@"AND P LIKE '%{sP}%' " : "";

            string sSQL = $@"SELECT A.PN, R, S, L, P, Maxx, Minn, A.InpDate, A.LastUpdate, COALESCE(Descrip,'ND') As Descrip, COALESCE(StdOrdQty,0) As StdPack " +
                          $@"FROM Sy_PartLocation A " + 
                          $@"LEFT JOIN Sy_MaxMinPart B On (A.PN = B.PN) " +
                          $@"LEFT JOIN Sy_PartList C ON (A.PN = C.PN) " +
                          $@"WHERE 1=1 {sPNCriteria}{sRackCriteria}{sSectionCriteria}{sLevelCriteria}{sPositionCriteria} ";

            DBCls dB = new DBCls();
            if (dT.Rows.Count > 0) { dT.Rows.Clear(); }
            dT = dB.GetDataTable(sSQL);
            int RwCnt = dT.Rows.Count;


            string input = DateTime.Now.ToString("dddd, dd MMMM, yyyy  HH:mm:ss");
            string format = "dddd, dd MMMM, yyyy  HH:mm:ss";
            var dt = DateTime.ParseExact(input, format, new CultureInfo("en-US"));
            Txt_Msg.Text = $@"Registros: {RwCnt.ToString()}       Busqueda: {dt.ToString(format, new CultureInfo("es-ES"))}";

            dgDetail.DataContext = dT;
        }

        private void btnPrintIndividual_Click(object sender, RoutedEventArgs e)
        {
            object ID = ((System.Windows.Controls.Button)sender).CommandParameter;
            if (ID != null)
            {
                System.Data.DataTable dtClone = dT.Clone();
                DataRow[] result = dT.Select($"PN = '{ID}'");
                foreach (DataRow row in result)
                {
                    dtClone.ImportRow(row);
                }
                GlbCls.PrintNoremLabels(dtClone);
            }
        }
    }
}
