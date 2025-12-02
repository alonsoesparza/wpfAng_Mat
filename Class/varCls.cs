using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using wpfAng_Mat.Data;

namespace wpfAng_Mat.Class
{
    public class varCls
    {
        public static string DATAFOLDER = $@"{Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)}\ITANGMX\MatEngineering";
        public static MatEng LOCALDATA  = new MatEng();
        public static string CONEX;
        public static string LOCALCONEX = $@"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename={DATAFOLDER}\DATA\Local.mdf;Integrated Security=False";
        //public static string LOCALCONEX = $@"Data Source=(LocalDB)\MSSQLLocalDB;AttachDbFilename={System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetEntryAssembly().Location)}\Data\Local.mdf;Integrated Security=False";
        public static string PLANT = "";
        public static string HOST = "";
        public static string SQLINSTANCE = "";
        public static string STATION = "";
        public static string ZEBRA = "";
        public static string ZEBRADPI = "";
        public static string PORT = "";
        public static string INPUTWEIGHT = "";        
        public static string MSJTODISPLAY = "";
        public static string ZPLLABELTMP = "";
        public static string ZPLLABELORI = "";
        public static string ZPLLABELALT = "";
        public static string ZPLALTCONTAINERSBYLABELALT = "";

        public static List<System.Windows.Controls.CheckBox> CHECKSSELECTION = new List<System.Windows.Controls.CheckBox>();

    }
}
