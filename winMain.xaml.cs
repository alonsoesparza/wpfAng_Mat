using MahApps.Metro.Controls;
using MahApps.Metro.Controls.Dialogs;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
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
using static System.Runtime.CompilerServices.RuntimeHelpers;
using wpfAng_Mat.Shared;
using Microsoft.Office.Interop.Excel;
using System.Threading;
using ControlzEx.Standard;
using Microsoft.VisualBasic;
using Microsoft.Win32;
using MiniExcelLibs;
using Newtonsoft.Json;
using System.Globalization;

namespace wpfAng_Mat
{
    /// <summary>
    /// Interaction logic for winMain.xaml
    /// </summary>
    public partial class winMain : MetroWindow
    {
        System.Data.DataTable dT = new System.Data.DataTable();
        List<string> SuggestionsLines = new();
        public winMain()
        {
            InitializeComponent();
        }

        private void WMain_Loaded(object sender, RoutedEventArgs e)
        {
            if (!System.IO.File.Exists($"{varCls.DATAFOLDER + @"\DATA\"}ConfigDpi.json"))
            {
                LoadSaveZebraDpi("SAVE");
            }
            LoadSaveZebraDpi("LOAD");

            try
            {
                FillSuggestionList();
                txtLine.TextChanged += new TextChangedEventHandler(txtLineTextChanged);
            }
            catch (Exception Ex)
            {
                MessageBox.Show($@"Ha ocurrido un error en la aplicacion --> {Ex.Message.ToString()}.");
            }
            if (!System.IO.File.Exists($"{varCls.DATAFOLDER}\\DATA\\Config.txt"))
            {
                MessageBox.Show("Favor de configurar la aplicacion.");
            }

        }

        private void btnSearch_Click(object sender, RoutedEventArgs e)
        {
            DoSearch();
        }

        private void btnPrint_Click(object sender, RoutedEventArgs e)
        {
            //if(varCls.ZPLLABELORI.Trim().Length == 0)
            //{
                DBCls dB = new DBCls();
                varCls.ZPLLABELORI = dB.ExecuteScaler($@"SELECT ZPL FROM Sy_Labels WHERE LabelName = 'DRKANBAN4X3ORI' AND Dpi = {varCls.ZEBRADPI};", CommandType.Text).ToString();
                varCls.ZPLLABELALT = dB.ExecuteScaler($@"SELECT ZPL FROM Sy_Labels WHERE LabelName = 'DRKANBAN4X3SMA' AND Dpi = {varCls.ZEBRADPI};", CommandType.Text).ToString();
                varCls.ZPLALTCONTAINERSBYLABELALT = dB.ExecuteScaler("SELECT ParamValue FROM Sy_Params WHERE ParamName = 'DRKANBANALT';", CommandType.Text).ToString();
            //}
            GlbCls.PrintDRLabels(dT);
        }

        #region Local


        #endregion

        private void btnSelectCommoditys_Click(object sender, RoutedEventArgs e)
        {
            SelectionWindow fn = new SelectionWindow();
            GlbCls.ApplyEffect(this);
            fn.sSelectionType = "Commodity";
            fn.ShowDialog();
            GlbCls.ClearEffect(this);
        }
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
        }

        private void togZebraDpi_Toggled(object sender, RoutedEventArgs e)
        {
            Thread.Sleep(1000);
            LoadSaveZebraDpi("SAVE");
            varCls.ZEBRADPI = (togZebraDpi.IsOn) ? "300" : "200";
        }

        private void btnDownloadLayout_Click(object sender, RoutedEventArgs e)
        {
            string TempFileName = $@"{varCls.DATAFOLDER}\FILES\DRLayout.xlsx";

            FileStream fs = new(TempFileName, FileMode.Create, FileAccess.Write);

            BinaryWriter fsR = new(fs);

            fsR.Write(Properties.Resources.DRLayout, 0, Properties.Resources.DRLayout.Length);
            fsR.Close();
            fs.Close();

            string Source = TempFileName;

            SaveFileDialog file = new();

            file.Filter = "Excel .XLSX files (*.xlsx)|*.xlsx|All files (*.*)|*.*";
            file.FilterIndex = 1;
            file.RestoreDirectory = true;
            file.FileName = "DRLayout";
            file.DefaultExt = ".xlsx"; //Default file extension
            if (file.ShowDialog() == true)
            {
                string Destination = file.FileName;
                try {
                    System.IO.File.Copy(Source, Destination, true);
                } catch (Exception ex) {
                    MessageBox.Show(ex.Message.ToString());
                    return;
                }

                MessageBox.Show($@"El layout se descargo en: {Environment.NewLine}  {file.FileName}", "Mensaje de aplicacion");
                //System.Diagnostics.Process.Start(file.FileName);

            }
        }

        private void btnUploadData_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog Odlg = new OpenFileDialog();
            Odlg.Filter = "Excel Worksheets|*.xls;*.xlsx;";
            Odlg.ShowDialog();
            string strFilePath = Odlg.FileName.ToString().Trim();
            if(strFilePath.Length == 0)
            {
                return;
            }

            try
            {
                if (varCls.LOCALDATA.DR_Master.Rows.Count > 0) { varCls.LOCALDATA.DR_Master.Clear(); }
                var rows = MiniExcel.Query<drRow>(strFilePath).TakeWhile(row => row?.Num_Estacion != null && row?.Num_Parte != null).ToList();
                foreach (drRow row in rows)
                {
                    DataRow R = varCls.LOCALDATA.DR_Master.NewRow();
                    R["IdDR"] = 0;
                    R["IdStation"] = row.Num_Estacion;
                    R["LineMfa"] = row.Linea.ToUpper();
                    R["PN"] = row.Num_Parte.ToString().Trim().ToUpper();
                    R["Descrip"] = row.Descripcion.ToString().Trim();
                    R["PositionMfa"] = row.Posicion_Manufactura;
                    R["Container"] = (row.Contenedor == null)? "NA":row.Contenedor.ToString().ToUpper().Trim();
                    R["QtyUse"] = row.Cantidad_Unidades;
                    R["ContainersUse"] = row.Cantidad_Contenedores_Uso;
                    R["ContainersReserve"] = row.Cantidad_Contenedores_Reserva;
                    R["InpDate"] = DateTime.Now;
                    R["LastUpdate"] = DateTime.Now;
                    varCls.LOCALDATA.DR_Master.Rows.Add(R);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($@"Ha ocurrido un error al llenar los datos en memoria: {ex.Message.ToString()}");
            }

            try
            {
                DBCls dbConn = new();
                dbConn.Upsert(varCls.LOCALDATA.DR_Master, "DR_MasterTemp",
                    @"CREATE TABLE #DR_MasterTemp(" +
                    @"[IdDR] [int] IDENTITY(1,1) NOT NULL," +
                    @"[IdStation] [varchar](10) NULL," +
                    @"[LineMfa] [varchar](30) NULL ," +
                    @"[PN] [varchar](30) NULL," +
                    @"[Descrip] [varchar](100) NULL," +
                    @"[PositionMfa] [varchar](5) NULL," +
                    @"[Container] [varchar](10) NULL," +
                    @"[QtyUse] [decimal](18, 3) NULL," +
                    @"[ContainersUse] [int] NULL," +
                    @"[ContainersReserve] [int] NULL," +
                    @"[InpDate] [datetime] NULL," +
                    @"[LastUpdate] [datetime] NULL)",
                    @"MERGE DR_Master AS Tr USING #DR_MasterTemp AS Te " +
                    @"ON (Tr.IdStation = Te.IdStation AND Tr.LineMfa = Te.LineMfa AND Tr.Descrip = te.Descrip AND " +
                        @"Tr.PN = Te.PN AND Tr.PositionMfa = Te.PositionMfa AND " +
                        @"Tr.Container = Te.Container AND Tr.QtyUse = Te.QtyUse AND " +
                        @"Tr.ContainersUse = Te.ContainersUse AND Tr.ContainersReserve = Te.ContainersReserve) " +
                    @"WHEN MATCHED THEN " +
                    @"UPDATE SET IdStation = Te.IdStation, " +
                               @"LineMfa = Te.LineMfa," +
                               @"PN = Te.PN," +
                               @"Descrip = Te.Descrip," +
                               @"PositionMfa = Te.PositionMfa," +
                               @"Container = Te.Container," +
                               @"QtyUse = Te.QtyUse," +
                               @"ContainersUse = Te.ContainersUse," +
                               @"ContainersReserve = Te.ContainersReserve," +
                               @"LastUpdate = GETDATE() " +
                    @"WHEN NOT MATCHED THEN INSERT (IdStation,LineMfa,PN,Descrip,PositionMfa,Container,QtyUse,ContainersUse," +
                                                  @"ContainersReserve,InpDate,LastUpdate) " +
                    @"VALUES(Te.IdStation,Te.LineMfa,Te.PN,Te.Descrip,Te.PositionMfa,Te.Container,Te.QtyUse,Te.ContainersUse," +
                                                  @"Te.ContainersReserve,GETDATE(),GETDATE());");

                //await ShowMessageAsync("Informacion !", String.Format("Desea mover las transferencias al modulo de SAP?"), MessageDialogStyle.AffirmativeAndNegative);
                //ShowMessageAsync("Mover eventos a transferencias", "Finalizado");
                MessageBox.Show("Carga completa", "Finalizado");
                FillSuggestionList();

            }
            catch (Exception ex)
            {
                MessageBox.Show($@"Ha ocurrido un error al cargar los datos en la base de datos: {ex.Message.ToString()}");
            }
        }

        private void txtLineTextChanged(object sender, TextChangedEventArgs e)
        {
            string typedString = txtLine.Text.Trim();
            List<string> autoList = new List<string>();
            autoList.Clear();

            foreach (string item in SuggestionsLines)
            {
                if (!string.IsNullOrEmpty(txtLine.Text.Trim()))
                {
                    if (item.StartsWith(typedString)) { autoList.Add(item); }
                }
            }

            if (autoList.Count > 0)
            {
                lstLineSuggest.ItemsSource = autoList;
                lstLineSuggest.Visibility = Visibility.Visible;
            }
            else if (txtLine.Text.Equals(""))
            {
                lstLineSuggest.Visibility = Visibility.Collapsed;
                lstLineSuggest.ItemsSource = null;
            }
            else
            {
                lstLineSuggest.Visibility = Visibility.Collapsed;
                lstLineSuggest.ItemsSource = null;
            }

        }

        private void lstLineSuggest_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (lstLineSuggest.ItemsSource != null)
            {
                lstLineSuggest.Visibility = Visibility.Collapsed;
                txtLine.TextChanged -= new TextChangedEventHandler(txtLineTextChanged);
                if (lstLineSuggest.SelectedIndex != -1)
                {
                    txtLine.Text = lstLineSuggest.SelectedItem.ToString();
                }
                txtLine.TextChanged += new TextChangedEventHandler(txtLineTextChanged);
                txtLine.Focus();
            }
        }

        private void btnPrintIndividual_Click(object sender, RoutedEventArgs e)
        {
            object ID = ((System.Windows.Controls.Button)sender).CommandParameter;
            if (ID != null)
            {
                System.Data.DataTable dtClone = dT.Clone();
                DataRow[] result = dT.Select($"IdDR = {ID}");
                foreach (DataRow row in result)
                {
                    dtClone.ImportRow(row);
                }
                if(dtClone.Rows.Count > 0)
                {
                    DBCls dB = new DBCls();
                    varCls.ZPLLABELORI = dB.ExecuteScaler($@"SELECT ZPL FROM Sy_Labels WHERE LabelName = 'DRKANBAN4X3ORI' AND Dpi = {varCls.ZEBRADPI};", CommandType.Text).ToString();
                    varCls.ZPLLABELALT = dB.ExecuteScaler($@"SELECT ZPL FROM Sy_Labels WHERE LabelName = 'DRKANBAN4X3SMA' AND Dpi = {varCls.ZEBRADPI};", CommandType.Text).ToString();
                    varCls.ZPLALTCONTAINERSBYLABELALT = dB.ExecuteScaler("SELECT ParamValue FROM Sy_Params WHERE ParamName = 'DRKANBANALT';", CommandType.Text).ToString();
                    GlbCls.PrintDRLabels(dtClone);
                }
                
            }
        }

        private void txtLine_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                lstLineSuggest.Visibility = Visibility.Collapsed;
                lstLineSuggest.ItemsSource = null;
            }
            if(e.Key == Key.Enter)
            {
                DoSearch();
            }
        }

        private void DoSearch()
        {
            string lineCode = txtLine.Text.Trim();
            string sPN = txtPN.Text.Trim();
            string StationMfa = txtStationMfa.Text.Trim();
            //            string sDescrip = txtDescrip.Text.Trim();
            string sDescrip = "";

            string lineCodeCriteria = (lineCode.Length > 0) ? $@"AND LineMfa LIKE '%{lineCode}%' " : "";
            string sPNCriteria = (sPN.Length > 0) ? $@"AND PN LIKE '%{sPN}%' " : "";
            string StationMfaCriteria = (StationMfa.Length > 0) ? $@"AND IdStation = '{StationMfa}' " : "";
            string sDescripCriteria = (sDescrip.Length > 0) ? $@"AND Descrip LIKE '%{sDescrip}%' " : "";

            string sSQL = $@"SELECT * FROM vw_DRMasterList WHERE 1=1 {lineCodeCriteria}{sPNCriteria}{StationMfaCriteria}{sDescripCriteria} ";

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
    
        private void FillSuggestionList()
        {
            try
            {
                if (SuggestionsLines.Count > 0) { SuggestionsLines.Clear(); }
                DBCls dB = new DBCls();
                using (System.Data.DataTable dT = dB.GetDataTable($@"SELECT DISTINCT(LineMfa) FROM DR_Master;"))
                {
                    if (dT.Rows.Count > 0)
                    {
                        foreach (DataRow row in dT.Rows)
                        {
                            SuggestionsLines.Add(row[0].ToString());
                        }
                    }
                }
            }
            catch (Exception)
            {

                throw;
            }
        }

        private void txtPN_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                DoSearch();
            }
        }

        private void txtStationMfa_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                DoSearch();
            }
        }

        private async void btnDelete_Click(object sender, RoutedEventArgs e)
        {
            var result = await this.ShowInputAsync("Eliminar Linea de Manufactura", "Ingrese la linea a eliminar");
            if (result != null)
            {
                result = result.ToUpper().Trim();
                result = result.Substring(0,(result.Length < 30)? result.Length:30);
                DBCls dB = new DBCls();
                int getLineCount = (int)dB.ExecuteScaler($@"SELECT COUNT(*) FROM DR_Master WHERE UPPER(LineMfa) = '{result}';", CommandType.Text);

                if (getLineCount > 0)
                {
                    Thread.Sleep(2000);
                    var result2 = await this.ShowMessageAsync("Confirmación", $"¿Desea continuar con la eliminacion [LineaMfa: {result}]?", MessageDialogStyle.AffirmativeAndNegative);

                    if (result2 == MessageDialogResult.Affirmative)
                    {
                        int delCount = dB.ExecuteNonQuary($@"EXECUTE .dbo.spDeleteData @LineMfaToDelete = '{result}', @HostName = '{Environment.MachineName}';", CommandType.Text);
                        await this.ShowMessageAsync("Información", $"La linea {result} ,Eliminada!, registros afectados: {getLineCount}", MessageDialogStyle.Affirmative);
                    }
                }
                else
                {
                    await this.ShowMessageAsync("Información", $"La linea {result} ,NO EXISTE!", MessageDialogStyle.Affirmative);
                }
            }
        }
    }

    public class drRow
    {
        public int IdDR { get; set; }
        public string Num_Estacion { get; set; }
        public string Linea { get; set; }
        public string Num_Parte { get; set; }
        public string Descripcion { get; set; }
        public string Posicion_Manufactura { get; set; }
        public string Contenedor { get; set; }
        public decimal Cantidad_Unidades { get; set; }
        public int Cantidad_Contenedores_Uso { get; set; }
        public int Cantidad_Contenedores_Reserva { get; set; }
        public DateTime InpDate { get; set; }
        public DateTime LastUpdate { get; set; }
    }

    
}
