using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Data;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using wpfAng_Mat.Class;

namespace wpfAng_Mat.Clases
{
    public class localDB
    {
        public static int ExecuteNonQuary(string commandText, CommandType cmdType)
        {
            int result = 0;
            try
            {
                using (SqlConnection Cnx = new SqlConnection(System.Convert.ToString(varCls.LOCALCONEX)))
                {
                    Cnx.Open();
                    using (SqlCommand Cmd = new SqlCommand())
                    {
                        Cmd.Connection = Cnx;
                        Cmd.CommandText = commandText;
                        if (cmdType == CommandType.StoredProcedure)
                            Cmd.CommandType = CommandType.StoredProcedure;
                        result = Cmd.ExecuteNonQuery();
                    }
                    Cnx.Close();
                }
            }
            catch (Exception ex)
            {
                return -1;
            }
            return result;
        }

        public static DataTable ExecuteDataTable(string commandText, CommandType cmdType)
        {
            try
            {
                using (DataTable dt = new DataTable())
                {
                    using (SqlConnection Cnx = new SqlConnection(System.Convert.ToString(varCls.LOCALCONEX)))
                    {
                        Cnx.Open();
                        using (SqlCommand Cmd = new SqlCommand())
                        {
                            Cmd.Connection = Cnx;
                            Cmd.CommandText = commandText;
                            if (cmdType == CommandType.StoredProcedure)
                                Cmd.CommandType = CommandType.StoredProcedure;
                            else if (cmdType == CommandType.TableDirect)
                                Cmd.CommandType = CommandType.TableDirect;
                            else
                                Cmd.CommandType = CommandType.Text;
                            using (SqlDataAdapter da = new SqlDataAdapter())
                            {
                                da.SelectCommand = Cmd;
                                da.Fill(dt);
                                return dt;
                            }
                        }                        
                    }
                }
            }
            catch (SqlException ex)
            {
                return null/* TODO Change to default(_) if this is not a reference type */;
            }
        }


    }
}
