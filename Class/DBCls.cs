using System;
using System.Collections.Generic;
using System.Data.Odbc;
using System.Data.SqlClient;
using System.Data;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using static wpfAng_Mat.Class.GlbCls;
using static wpfAng_Mat.Class.varCls;


namespace wpfAng_Mat.Class
{
    public class DBCls
    {
        static SqlConnection objSqlConnection = new();
        string sPath = varCls.DATAFOLDER + @"\DATA\";
        public DBCls()
        {
            if (System.IO.File.Exists($"{sPath}Config.txt"))
            {
                StreamReader objReader = new System.IO.StreamReader($"{sPath}Config.txt");
                PLANT = objReader.ReadLine();
                objReader.Peek();
                HOST = objReader.ReadLine();
                objReader.Peek();
                SQLINSTANCE = objReader.ReadLine();
                objReader.Peek();
                //STATION = objReader.ReadLine();
                //objReader.Peek();
                ZEBRA = objReader.ReadLine();
                objReader.Peek();
                //INPUTWEIGHT = objReader.ReadLine();
                objReader.Close();
                objReader.Dispose();
               SetCurrentConnectionString(HOST, SQLINSTANCE, PLANT, "ANG01_MatEng", "Tenneco2023");
            }
            else
            {
                MessageBox.Show(@"No se encuentra el archivo de configuracion.");
            }

        }
        private void SetCurrentConnectionString(string host, string instance, string database, string uid, string password)
        {
            if (host.Length == 0 || database.Length == 0 || uid.Length == 0 || password.Length == 0)
            {
                CONEX = "[NOINIT]";
            }
            else
            {
                if (instance.Trim().Length == 0) { instance = ""; } else { instance = $@"\{instance}"; }
                CONEX = string.Format(@"Data Source={0}{1};Database={2};Uid={3};Pwd={4};MultipleActiveResultSets=true;", host, instance, database, uid, password);
                if (objSqlConnection != null)
                {
                    CloseConnection();
                    objSqlConnection.ConnectionString = CONEX;
                }
            }
        }
        private static void OpenConnection()
        {
            if (objSqlConnection != null && objSqlConnection.State == ConnectionState.Closed) { objSqlConnection.Open(); }
        }
        private static void CloseConnection()
        {
            if (objSqlConnection != null && objSqlConnection.State == ConnectionState.Open) { objSqlConnection.Close(); }
        }
        public object ExecuteScaler(string commandText, CommandType cmdType)
        {
            object result = null;
            try
            {

                OpenConnection();
                using (SqlCommand Cmd = new SqlCommand())
                {
                    Cmd.Connection = objSqlConnection;
                    Cmd.CommandText = commandText;
                    if (cmdType == CommandType.StoredProcedure)
                    {
                        Cmd.CommandType = CommandType.StoredProcedure;
                    }
                    result = (object)Cmd.ExecuteScalar();
                }
                CloseConnection();

            }
            catch (SqlException generatedExceptionName)
            {
                AddLogMessage(generatedExceptionName.Message);
                return null;
            }
            return result;
        }
        public DataTable GetDataTable(string StrSQL)
        {
            try
            {
                OpenConnection();
                using (SqlCommand cmd = new SqlCommand(StrSQL))
                {
                    using (SqlDataAdapter sda = new SqlDataAdapter())
                    {
                        cmd.Connection = objSqlConnection;
                        sda.SelectCommand = cmd;
                        using (DataTable dt = new DataTable())
                        {
                            sda.Fill(dt);
                            return dt;
                        }
                    }
                }


            }
            catch (Exception Ex)
            {
                AddLogMessage(Ex.Message);
                return null;
            }
            finally
            {
                CloseConnection();
            }
        }
        public Task<DataTable> GetDataSetAsync(string commandText, CommandType cmdType)
        {
            return Task.Run(() =>
            {
                try
                {
                    OpenConnection();
                    using (SqlDataAdapter mySQLAdapter = new SqlDataAdapter(commandText, objSqlConnection))
                    {
                        mySQLAdapter.SelectCommand.CommandType = CommandType.Text;
                        DataTable myData = new DataTable();
                        mySQLAdapter.Fill(myData);
                        return myData;
                    }
                }
                catch (Exception ex)
                {
                    return null;
                }
                finally
                { CloseConnection(); }
            });
        }
        public bool ExcelBulkInsert(string sqlExcelQuery, string filePathWithExtension, string DBTableName, string DBName = null, string conexString = null)
        {
            DataTable Dte = new DataTable();
            try
            {
                using (OdbcConnection con = new OdbcConnection("Driver={Microsoft Excel Driver (*.xls, *.xlsx, *.xlsm, *.xlsb)};DBQ=" + filePathWithExtension))
                {
                    con.Open();
                    using (OdbcCommand cmd = new OdbcCommand(sqlExcelQuery))
                    {
                        using (OdbcDataAdapter sda = new OdbcDataAdapter())
                        {
                            cmd.Connection = con;
                            sda.SelectCommand = cmd;
                            sda.Fill(Dte);
                        }
                    }
                    con.Close();
                }

                using (SqlBulkCopy bulkCopy = new SqlBulkCopy(conexString ?? objSqlConnection.ConnectionString))
                {
                    bulkCopy.DestinationTableName = $"{DBName ?? ""}.dbo.{DBTableName}";

                    bool ExitFlag = false;
                    Int16 Cnt = 0;
                    while (ExitFlag == false)
                    {
                        try
                        {
                            bulkCopy.BulkCopyTimeout = 0;
                            bulkCopy.WriteToServer(Dte);
                            ExitFlag = true;
                            Cnt = 0;
                        }
                        catch (Exception ex)
                        {
                            Cnt += 1;
                            if (Cnt > 3)
                            {
                                MessageBox.Show(ex.Message.ToString() + $"---> Cancelado...({filePathWithExtension})");
                                ExitFlag = true;
                            }
                            else
                            {
                                MessageBox.Show(ex.Message.ToString() + $"---> Reintentando...({filePathWithExtension})");
                            }
                        }
                    }
                }

                return true;

            }
            catch (Exception ex)
            {
                return false;
            }
        }
        public bool ExcelBulkInsert(DataTable Dte, string filePathWithExtension, string DBTableName, string DBName = null, string conexString = null)
        {
            try
            {
                SqlBulkCopy bulkCopy;

                if (conexString == null)
                {
                    OpenConnection();
                    bulkCopy = new SqlBulkCopy(objSqlConnection);
                }
                else
                {
                    bulkCopy = new SqlBulkCopy(conexString);
                }

                bulkCopy.DestinationTableName = $"{DBName ?? ""}.dbo.{DBTableName}";

                bool ExitFlag = false;
                Int16 Cnt = 0;
                while (ExitFlag == false)
                {
                    try
                    {
                        bulkCopy.BulkCopyTimeout = 0;
                        bulkCopy.WriteToServer(Dte);
                        ExitFlag = true;
                        Cnt = 0;
                    }
                    catch (Exception ex)
                    {
                        Cnt += 1;
                        if (Cnt > 3)
                        {
                            MessageBox.Show(ex.Message.ToString() + $"---> Cancelado...({filePathWithExtension})");
                            ExitFlag = true;
                        }
                        else
                        {
                            MessageBox.Show(ex.Message.ToString() + $"---> Reintentando...({filePathWithExtension})");
                        }
                    }
                }

                if (conexString == null)
                {
                    CloseConnection();
                }

                if (bulkCopy != null) { bulkCopy.Close(); }

                return true;

            }
            catch (Exception ex)
            {
                return false;
            }
        }
        public int ExecuteNonQuary(string commandText, CommandType cmdType)
        {
            int result = 0;
            try
            {
                OpenConnection();
                using (SqlCommand Cmd = new SqlCommand())
                {
                    Cmd.Connection = objSqlConnection;
                    Cmd.CommandText = commandText;
                    if (cmdType == CommandType.StoredProcedure) { Cmd.CommandType = CommandType.StoredProcedure; }
                    result = Cmd.ExecuteNonQuery();
                }
                CloseConnection();
                return result;
            }
            catch (Exception Ex)
            {
                AddLogMessage(Ex.Message);
                return -1;
            }
        }
        public int ExecuteNonQuary(string commandText, CommandType cmdType, SqlParameter[] spParams)
        {
            int result = 0;
            try
            {
                OpenConnection();
                using (SqlCommand Cmd = new SqlCommand())
                {
                    Cmd.Connection = objSqlConnection;
                    Cmd.CommandText = commandText;
                    if (cmdType == CommandType.StoredProcedure) { Cmd.CommandType = CommandType.StoredProcedure; }
                    if (spParams != null)
                    {
                        for (int i = 0; i <= spParams.Length - 1; i++)
                        {
                            Cmd.Parameters.Add(spParams[i]);
                        }
                    }
                    result = Cmd.ExecuteNonQuery();
                }
                CloseConnection();
                return result;
            }
            catch (Exception Ex)
            {
                AddLogMessage(Ex.Message);
                return -1;
            }
        }
        public int ExecuteNonQuary(string[] commandText, CommandType cmdType, SqlParameter[] spParams)
        {
            int result = 0;
            try
            {
                using (SqlConnection Cnx = new SqlConnection(CONEX))
                {
                    Cnx.Open();
                    using (SqlCommand cmd = new SqlCommand())
                    {
                        SqlTransaction trans = Cnx.BeginTransaction(IsolationLevel.ReadCommitted);
                        cmd.Connection = Cnx;
                        cmd.Transaction = trans;
                        if (cmdType == CommandType.StoredProcedure)
                            cmd.CommandType = CommandType.StoredProcedure;
                        if (spParams != null)
                        {
                            for (int i = 0; i <= spParams.Length - 1; i++)
                                cmd.Parameters.Add(spParams[i]);
                        }
                        try
                        {
                            if (commandText != null)
                            {
                                for (int i = 0; i <= commandText.Length - 1; i++)
                                {
                                    cmd.CommandText = commandText[i];
                                    result = cmd.ExecuteNonQuery();
                                }
                                trans.Commit();
                            }
                        }
                        catch (SqlException ex)
                        {
                            trans.Rollback();
                            result = -1;
                        }
                        finally
                        {
                            Cnx.Close();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message.ToString());
            }
            return result;
        }
        public bool Upsert(DataTable NewData, string temporalyTable, string createQuery, string mergeQuery)
        {
            // If Not IsNothing(NewData) AndAlso Open() Then
            try
            {
                using (SqlConnection Cnx = new SqlConnection(CONEX))
                {
                    Cnx.Open();
                    using (SqlCommand sqlCommand = new SqlCommand())
                    {
                        sqlCommand.CommandText = createQuery;
                        sqlCommand.Connection = Cnx;
                        sqlCommand.CommandTimeout = 0;
                        sqlCommand.ExecuteNonQuery();
                    }

                    int Retry = 0;

                    while (Retry < 3)
                    {
                        try
                        {
                            using (SqlBulkCopy bulkCopy = new SqlBulkCopy(Cnx))
                            {
                                bulkCopy.DestinationTableName = "#" + temporalyTable;
                                bulkCopy.BulkCopyTimeout = 0;
                                bulkCopy.WriteToServer(NewData);
                                Retry = 3;
                            }
                        }
                        catch (Exception ex)
                        {
                            Retry += 1;
                        }
                    }

                    using (SqlCommand sqlCommand = new SqlCommand())
                    {
                        sqlCommand.CommandText = mergeQuery;
                        sqlCommand.Connection = Cnx;
                        sqlCommand.CommandTimeout = 0;
                        sqlCommand.ExecuteNonQuery();
                    }
                    using (SqlCommand sqlCommand = new SqlCommand())
                    {
                        sqlCommand.CommandText = string.Format("IF OBJECT_ID('tempSQL.Current..#{0}') IS NOT NULL BEGIN DROP TABLE #{0} END", temporalyTable);
                        sqlCommand.Connection = Cnx;
                        sqlCommand.CommandTimeout = 0;
                        sqlCommand.ExecuteNonQuery();
                    }
                }
                // Dim flg As Boolean = False
                // Do While flg = False

                // Loop

                return true;
            }
            catch (Exception ex)
            {
                // Main.Log(ex.Message.ToString)
                return false;
            }
            finally
            {
            }
        }
    }
}
