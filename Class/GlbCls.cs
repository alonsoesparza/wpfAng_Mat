using Microsoft.Office.Interop.Excel;
using Microsoft.VisualBasic;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using RawZPLPrint;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using static wpfAng_Mat.Class.varCls;
using DataTable = System.Data.DataTable;
using Excel = Microsoft.Office.Interop.Excel;

namespace wpfAng_Mat.Class
{
    public class GlbCls
    {
        public static void ApplyEffect(System.Windows.Window win)
        {
            System.Windows.Media.Effects.BlurEffect obj = new System.Windows.Media.Effects.BlurEffect();
            obj.Radius = 3;
            win.Effect = obj;
            win.Opacity = 0.8;
        }
        public static void ClearEffect(System.Windows.Window win)
        {
            win.Effect = null;
            win.Opacity = 1;
        }
        public static void AddLogMessage(string Msj)
        {
            string sPath = $"{DATAFOLDER}\\LOG\\";
            string file = string.Format(sPath + "ActivityLog_{0}.txt", DateTime.Today.ToString("dd-MMM-yyyy"));
            if (!System.IO.Directory.Exists(file)) { System.IO.Directory.CreateDirectory(sPath); }

            string filePath = string.Format(sPath + "ActivityLog_{0}.txt", DateTime.Today.ToString("dd-MMM-yyyy"));
            bool fileExists = System.IO.File.Exists(filePath);
            try
            {
                using (StreamWriter writer = new StreamWriter(filePath, true))
                {
                    if (!fileExists) { writer.WriteLine("Start Activity Log for today"); }
                    writer.WriteLine($"[{Msj}]: " + DateTime.Now);
                }
            }
            catch (Exception)
            {

                throw;
            }
        }
        public static string dejarNumerosPuntos(string cadenaTexto)
        {
            string cadenaTemporal = "";
            int i;

            string sLast = "";
            string sCurrent = "";

            cadenaTexto = cadenaTexto.Trim();

            if (cadenaTexto.Length == 0) { return null; }

            for (i = 1; i <= cadenaTexto.Length; i++)
            {
                sCurrent = Strings.Mid(cadenaTexto, i, 1);
                if (sCurrent == "." & Information.IsNumeric(sLast)) { cadenaTemporal += sCurrent; }

                if (Information.IsNumeric(sCurrent)) { cadenaTemporal += sCurrent; }

                sLast = sCurrent;
            }

            return Strings.Left(cadenaTemporal, 6);
        }
        public static string FormatSerial(string sText)
        {
            sText = sText.Replace("1S", "").Replace("2S", "").Replace("3S", "").Replace("4S", "").Replace("5S", "").Replace("6S", "");
            sText = sText.Replace("A", "").Replace("B", "").Replace("C", "").Replace("D", "").Replace("S", "");
            return sText;
        }
        //public static void PrintLabel(string pPN, string pUoM, string pSN, string ploc, decimal pInitQty, decimal pInQty, decimal pConsumption, bool isReprint)
        //{
        //    string ZPLFinal = "";
        //    //ZPLFinal = ZPLLABEL;
        //    ZPLFinal = "";

        //    ZPLFinal = ZPLFinal.Replace(".Reprint;", (isReprint == true)? "[REPRINT]": "");
        //    ZPLFinal = ZPLFinal.Replace(".PN;", pPN);
        //    ZPLFinal = ZPLFinal.Replace(".UoM;", pUoM);
        //    ZPLFinal = ZPLFinal.Replace(".SN;", $"3S{pSN}A");
        //    ZPLFinal = ZPLFinal.Replace(".Loc;", $"(88){ploc}");
        //    ZPLFinal = ZPLFinal.Replace(".Loc2;", $"88{ploc}");
        //    ZPLFinal = ZPLFinal.Replace(".OutQty;", pInitQty.ToString("0.000"));
        //    ZPLFinal = ZPLFinal.Replace(".InQty;", pInQty.ToString("0.000"));
        //    ZPLFinal = ZPLFinal.Replace(".Consumption;", pConsumption.ToString("0.000"));
        //    ZPLFinal = ZPLFinal.Replace(".Date;", DateTime.Now.ToString("yyyy-MMM-dd"));
        //    ZPLFinal = ZPLFinal.Replace(".Hour;", DateTime.Now.ToString("HH:mm"));

        //    string ZPLPath = $"{varCls.DATAFOLDER}\\LABELS\\ScaleLbl{DateTime.Now.ToString("yyyyMMddHHmmss")}.txt";

        //    Stream strStreamW = null;
        //    if (!System.IO.File.Exists(ZPLPath))
        //    {
        //        strStreamW = System.IO.File.Create(ZPLPath);
        //    }
        //    else
        //    {
        //        System.IO.File.Delete(ZPLPath);
        //        strStreamW = System.IO.File.Create(ZPLPath);
        //    }

        //    using (StreamWriter strStreamWriter = new StreamWriter(strStreamW, System.Text.Encoding.Default))
        //    {
        //        strStreamWriter.WriteLine(ZPLFinal);
        //        strStreamWriter.Close();
        //    }

        //    strStreamW.Dispose();
        //    try
        //    {
        //        RawHelper.SendFileToPrinter(ZEBRA, ZPLPath);
        //        varCls.ZPLLABELTMP = ZPLFinal;
        //    }
        //    catch (Exception)
        //    {
        //        MessageBox.Show("Compruebe la impresora.");
        //    }

        //}
        //public static void PrintServiceKanbanLabel(string pPN, string ploc, int pMaxSrv, int pActualSrv, int pToFill, bool isReprint)
        //{
        //    string ZPLFinal = "";
        //    ZPLFinal = ZPLLabelKanbanService4x6;

        //    ZPLFinal = ZPLFinal.Replace(".Reprint;", (isReprint == true) ? "[REPRINT]" : "");
        //    ZPLFinal = ZPLFinal.Replace(".PN;", pPN);
        //    ZPLFinal = ZPLFinal.Replace(".Loc;", $"(88){ploc}");
        //    ZPLFinal = ZPLFinal.Replace(".MaxSrv;", pMaxSrv.ToString());
        //    ZPLFinal = ZPLFinal.Replace(".ActualSrv;", pActualSrv.ToString());
        //    ZPLFinal = ZPLFinal.Replace(".ToFill;", pToFill.ToString());
        //    ZPLFinal = ZPLFinal.Replace(".Date;", DateTime.Now.ToString("yyyy-MMM-dd"));
        //    ZPLFinal = ZPLFinal.Replace(".Hour;", DateTime.Now.ToString("HH:mm"));

        //    string ZPLPath = $"{varCls.DATAFOLDER}\\LABELS\\KanbanScaleLbl{DateTime.Now.ToString("yyyyMMddHHmmss")}.txt";

        //    Stream strStreamW = null;
        //    if (!System.IO.File.Exists(ZPLPath))
        //    {
        //        strStreamW = System.IO.File.Create(ZPLPath);
        //    }
        //    else
        //    {
        //        System.IO.File.Delete(ZPLPath);
        //        strStreamW = System.IO.File.Create(ZPLPath);
        //    }

        //    using (StreamWriter strStreamWriter = new StreamWriter(strStreamW, System.Text.Encoding.Default))
        //    {
        //        strStreamWriter.WriteLine(ZPLFinal);
        //        strStreamWriter.Close();
        //    }

        //    strStreamW.Dispose();
        //    try
        //    {
        //        RawHelper.SendFileToPrinter(ZEBRA, ZPLPath);
        //        varCls.ZPLLABELTMP = ZPLFinal;
        //    }
        //    catch (Exception)
        //    {
        //        MessageBox.Show("Compruebe la impresora.");
        //    }
        //}
        public static void PrintNoremLabels(DataTable dtData)
        {
            string ZPLFinal = "";
            string ZPLAux = "";

            string sMax = "";
            string sMin = "";

            foreach (DataRow dR in dtData.Rows)
            {
                ZPLAux = varCls.ZPLLABELORI;
                ZPLAux = ZPLAux.Replace(".PN;", dR["PN"].ToString());
                ZPLAux = ZPLAux.Replace(".Rack;", dR["R"].ToString());
                ZPLAux = ZPLAux.Replace(".Section;", dR["S"].ToString());
                ZPLAux = ZPLAux.Replace(".Level;", dR["L"].ToString());
                ZPLAux = ZPLAux.Replace(".Position;", dR["P"].ToString());

                ZPLAux = ZPLAux.Replace(".Date;", DateTime.Now.ToString("yyyy-MMM-dd"));
                ZPLAux = ZPLAux.Replace(".Time;", DateTime.Now.ToString("HH:mm"));

                ZPLAux = ZPLAux.Replace(".Descrip;", dR["Descrip"].ToString());

                if (dR["Maxx"] != null)
                {
                    if ((decimal)dR["Maxx"] == 0) { sMax = "-"; } else { sMax = String.Format("{0:0.##}", dR["Maxx"]); }
                }
                else {  sMax = "-"; }

                if (dR["Minn"] != null)
                {
                    if ((decimal)dR["Minn"] == 0) { sMin = "-"; } else { sMin = String.Format("{0:0.##}", dR["Minn"]); }
                }
                else { sMin = "-"; }

                ZPLAux = ZPLAux.Replace(".Max;", sMax);
                ZPLAux = ZPLAux.Replace(".Min;", sMin);
                ZPLAux = ZPLAux.Replace(".StdPack;", string.Format("{0:#,0}", dR["StdPack"]));

                ZPLFinal += ZPLAux;
            }

            string ZPLPath = $"{varCls.DATAFOLDER}\\LABELS\\NoremLbl{DateTime.Now.ToString("yyyyMMddHHmmss")}.txt";

            Stream strStreamW = null;
            if (!System.IO.File.Exists(ZPLPath))
            {
                strStreamW = System.IO.File.Create(ZPLPath);
            }
            else
            {
                System.IO.File.Delete(ZPLPath);
                strStreamW = System.IO.File.Create(ZPLPath);
            }

            using (StreamWriter strStreamWriter = new StreamWriter(strStreamW, System.Text.Encoding.Default))
            {
                strStreamWriter.WriteLine(ZPLFinal);
                strStreamWriter.Close();
            }

            strStreamW.Dispose();

            try
            {
                RawHelper.SendFileToPrinter(ZEBRA, ZPLPath);
                //varCls.ZPLLABELTMP = ZPLFinal;
            }
            catch (Exception)
            {
                MessageBox.Show("Compruebe la impresora.");
            }
        }
        public static void PrintDRLabels(DataTable dtData)
        {
            string ZPLFinal = "";
            string ZPLAux = "";
            int totalCards = 0;
            string sDescrip = "";

            foreach (DataRow dR in dtData.Rows)
            {
                totalCards = (int)dR["TotalCards"];
                sDescrip = dR["Descrip"].ToString();

                if (!sDescrip.ToUpper().Contains("WIRE")) { 
                    for (int i = 0; i < totalCards; i++)
                    {
                        if (varCls.ZPLALTCONTAINERSBYLABELALT.Contains(dR["Container"].ToString())) { ZPLAux = varCls.ZPLLABELALT; } else { ZPLAux = varCls.ZPLLABELORI; }
                        ZPLAux = ZPLAux.Replace(".Code;", dR["LineMfa"].ToString());
                        ZPLAux = ZPLAux.Replace(".PN;", dR["PN"].ToString());
                        ZPLAux = ZPLAux.Replace(".Descrip;", sDescrip);
                        ZPLAux = ZPLAux.Replace(".StationMfa;", dR["Idstation"].ToString());
                        ZPLAux = ZPLAux.Replace(".PositionMfa;", dR["PositionMfa"].ToString());
                        ZPLAux = ZPLAux.Replace(".Qty;", string.Format("{0:#,0}", dR["QtyUse"]));
                        ZPLAux = ZPLAux.Replace(".ContainerMfa;", dR["Container"].ToString());
                        ZPLAux = ZPLAux.Replace(".RackSmk;", dR["R"].ToString());
                        ZPLAux = ZPLAux.Replace(".SectionSmk;", dR["S"].ToString());
                        ZPLAux = ZPLAux.Replace(".LevelSmk;", dR["L"].ToString());
                        ZPLAux = ZPLAux.Replace(".PositionSmk;", dR["P"].ToString());
                        ZPLAux = ZPLAux.Replace(".Date;", DateTime.Now.ToString("yyyy-MMM-dd"));
                        ZPLAux = ZPLAux.Replace(".Time;", DateTime.Now.ToString("HH:mm"));
                        ZPLAux = ZPLAux.Replace(".TotalCardNum;", totalCards.ToString());
                        ZPLAux = ZPLAux.Replace(".CardNum;", (i + 1).ToString());
                        ZPLFinal += ZPLAux;
                    }
                }
            }

            string ZPLPath = $"{varCls.DATAFOLDER}\\LABELS\\DRKanbanLbl{DateTime.Now.ToString("yyyyMMddHHmmss")}.txt";

            Stream strStreamW = null;
            if (!System.IO.File.Exists(ZPLPath))
            {
                strStreamW = System.IO.File.Create(ZPLPath);
            }
            else
            {
                System.IO.File.Delete(ZPLPath);
                strStreamW = System.IO.File.Create(ZPLPath);
            }

            using (StreamWriter strStreamWriter = new StreamWriter(strStreamW, System.Text.Encoding.Default))
            {
                strStreamWriter.WriteLine(ZPLFinal);
                strStreamWriter.Close();
            }

            strStreamW.Dispose();

            try
            {
                RawHelper.SendFileToPrinter(ZEBRA, ZPLPath);
                //varCls.ZPLLABELTMP = ZPLFinal;
            }
            catch (Exception)
            {
                MessageBox.Show("Compruebe la impresora.");
            }

        }
        public static int FormatBadge(string pTxt)
        {
            try
            {
                string caracter = pTxt.Trim();
                string gafete = "";
                for (var x = 1; x <= Strings.Len(Strings.Trim(pTxt)); x++)
                {
                    if ((Strings.Asc(Strings.Left(caracter, 1)) >= 48 & Strings.Asc(Strings.Left(caracter, 1)) <= 57))
                        gafete += Strings.Left(caracter, 1);
                    caracter = Strings.Right(caracter, Strings.Len(caracter) - 1);
                }
                return Convert.ToInt32(Strings.Left(gafete, 10));
            }
            catch (Exception ex)
            {
                return -1;
            }
        }
        //public static bool ExportToXLS(System.Data.DataTable dt, string fileNameWOExt)
        //{
        //    if ((dt.Rows.Count > 0))
        //    {
        //        try
        //        {

        //            string FLE = varCls.DATAFOLDER + @"FILES\" + $@"{fileNameWOExt}.xml";
        //            if (System.IO.File.Exists(FLE) == true) { System.IO.File.Delete(FLE); }
        //            DataSet DST = new DataSet();
        //            DST.Tables.Add(dt);
        //            dt.WriteXml(FLE);
        //            Interaction.Shell(Strings.Chr(34) + GetExcelPath() + Strings.Chr(34) + " " + Strings.Chr(34) + FLE + Strings.Chr(34), Constants.vbNormalFocus);
        //        }
        //        catch (Exception ex)
        //        {
        //            Interaction.MsgBox(ex.ToString());
        //        }
        //    }
        //    else
        //        Interaction.MsgBox("No Existe información disponible para exportar", MsgBoxStyle.Exclamation, "Exportar Excel");
        //    return true;
        //}
        //public static bool ExportToCSV(System.Data.DataTable dt, string fileNameWOExt)
        //{
        //    var lines = new List<string>();

        //    string[] columnNames = dt.Columns
        //        .Cast<DataColumn>()
        //        .Select(column => column.ColumnName)
        //        .ToArray();

        //    var header = string.Join(",", columnNames.Select(name => $"\"{name}\""));
        //    lines.Add(header);

        //    var valueLines = dt.AsEnumerable()
        //        .Select(row => string.Join(",", row.ItemArray.Select(val => $"\"{val}\"")));

        //    lines.AddRange(valueLines);

        //    File.WriteAllLines($@"{varCls.DATAFOLDER}FILES\{fileNameWOExt}.csv", lines);

        //    return true;
        //}
        //private static string GetExcelPath()
        //{
        //    string path = string.Empty;

        //    Process[] processlist = Process.GetProcesses();
        //    foreach (Process theprocess in processlist)
        //    {
        //        if (theprocess.ProcessName == "EXCEL")
        //        {
        //            path = theprocess.MainModule.FileName;
        //            break;
        //        }
        //    }

        //    if (path == string.Empty)
        //    {
        //        Type officeType = Type.GetTypeFromProgID("Excel.Application");
        //        dynamic xlApp = Activator.CreateInstance(officeType);
        //        xlApp.Visible = false;
        //        path = xlApp.Path + @"\Excel.exe";
        //        xlApp.Quit();
        //    }
        //    return path;
        //}
        public static bool ReleaseObject(object o)
        {
            try
            {
                while ((System.Runtime.InteropServices.Marshal.ReleaseComObject(o) > 0))
                {
                }
                return true;
            }
            catch
            {
                return false;
            }
            finally
            {
                o = null;
            }
        }
        public static bool EndExcelApp(DateTime datestart, DateTime dateEnd)
        {
            Process[] xlp = Process.GetProcessesByName("EXCEL");
            foreach (Process Process in xlp)
            {
                if (Process.StartTime >= datestart & Process.StartTime <= dateEnd)
                {
                    Process.Kill();
                    break;
                }
            }
            return true;
        }
        public static void OpenExcelFile(string FilePath)
        {
            Excel.Application XL = new Excel.Application(); // Crea el objeto excel 
            XL.Workbooks.Open(FilePath, null/* Conversion error: Set to default value for this argument */, true); // El true es para abrir el archivo en modo Solo lectura (False si lo quieres de otro modo) 
            XL.Visible = true;
            XL.WindowState = XlWindowState.xlMaximized; // Para que la ventana aparezca maximizada. 
            System.Runtime.InteropServices.Marshal.ReleaseComObject(XL);
        }
        public static string RemoveSpecialCharacters(string str)
        {
            StringBuilder sb = new StringBuilder();
            foreach (char c in str)
            {
                if ((c >= '0' && c <= '9') || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || c == '_')
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }
        public static System.Data.DataTable ConvertTxtToDataTable(string filePath, int numberOfColumns)
        {
            System.Data.DataTable tbl = new System.Data.DataTable();

            bool bFirstLineColumnHeader = true;

            string[] lines = System.IO.File.ReadAllLines(filePath);

            int delimeter = 9;

            // 9  ==> \t 
            // 10 ==> \n
            // 13 ==> \r

            char _delimeter = Convert.ToChar(delimeter);

            string sColName = "";

            foreach (string line in lines)
            {
                var cols = line.Split(_delimeter);

                if (cols.Length == numberOfColumns + 1)
                {

                    DataRow dr = tbl.NewRow();
                    if (bFirstLineColumnHeader == true)
                    {
                        for (int cIndex = 1; cIndex < numberOfColumns + 1; cIndex++)
                        {
                            sColName = RemoveSpecialCharacters(cols[cIndex].ToString().Trim());
                            tbl.Columns.Add(new DataColumn(sColName));
                        }
                        bFirstLineColumnHeader = false;
                    }
                    else
                    {
                        /*** Nos saltamos le primer columna por que esta vacia [cIndex = 1]****/
                        for (int cIndex = 1; cIndex < numberOfColumns + 1; cIndex++)
                        {
                            dr[cIndex - 1] = cols[cIndex].Trim();
                        }

                        tbl.Rows.Add(dr);
                    }

                }
            }

            return tbl;
        }
        public static bool CreateJSONZebraConfig(string sPath, string ZebraDpis)
        {
            try
            {
                ZebraConfig zbr = new ZebraConfig();
                zbr.Dpis = ZebraDpis;
                string JSONresult = JsonConvert.SerializeObject(zbr);
                using (var tw = new StreamWriter(sPath, true))
                {
                    tw.WriteLine(JSONresult.ToString());
                    tw.Close();
                }
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }
        public static bool EditJSONZebraConfig(string sPath, string ZebraDpis)
        {
            try
            {
                string jsonString = File.ReadAllText(sPath);

                //Deserialize from file to object:
                var rootObject = new ZebraConfig();
                JsonConvert.PopulateObject(jsonString, rootObject);

                //Change Value
                rootObject.Dpis = ZebraDpis;

                // serialize JSON directly to a file again
                using (StreamWriter file = File.CreateText(sPath))
                {
                    JsonSerializer serializer = new JsonSerializer();
                    serializer.Serialize(file, rootObject);
                }
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }
    }
    public class ZebraConfig
    {
        public string Dpis { get; set; }
    }
}
