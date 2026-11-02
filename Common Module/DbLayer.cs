using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data;
using System.Data.SqlClient;
using System.Configuration;

namespace SWOT_MFG
{
    class DbLayer
    {
        SWOTCommon swotcom = new SWOTCommon();

        public DataTable SWGetDataTable(string storedProcedureName,
                                    params SqlParameter[] arrParam)
        {
            DataTable dt = new DataTable();

            // Open the connection
            using (SqlConnection SWConnection = swotcom.SwotConnection())
            {

                // Define the command
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = SWConnection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandTimeout = int.MaxValue;
                    cmd.CommandText = storedProcedureName;

                    // Handle the parameters
                    if (arrParam != null)
                    { 
                        foreach (SqlParameter param in arrParam)
                            cmd.Parameters.Add(param);
                    }

                    // Define the data adapter and fill the dataset
                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                            
                        da.Fill(dt);
                    }
                }
            }
            return dt;
        }

        public DataSet SWGetDataSet(string storedProcedureName,
                                   params SqlParameter[] arrParam)
        {
            DataSet ds = new DataSet();

            // Open the connection
            using (SqlConnection SWConnection = swotcom.SwotConnection())
            {

                // Define the command
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = SWConnection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = storedProcedureName;
                    cmd.CommandTimeout = int.MaxValue;
                    // Handle the parameters
                    if (arrParam != null)
                    {
                        foreach (SqlParameter param in arrParam)
                            cmd.Parameters.Add(param);
                    }

                    // Define the data adapter and fill the dataset
                    using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                    {
                        da.Fill(ds);
                    }
                }
            }
            return ds;
        }
        public object SWGetScalarValue(string storedProcedureName,
                                    params SqlParameter[] arrParam)
        {
            object obj = new object();
            // Open the connection
            using (SqlConnection SWConnection = swotcom.SwotConnection())
            {
                SWConnection.Open();

                // Define the command
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = SWConnection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = storedProcedureName;

                    // Handle the parameters
                    if (arrParam != null)
                    {
                        foreach (SqlParameter param in arrParam)
                            cmd.Parameters.Add(param);
                    }


                    obj = cmd.ExecuteScalar();
                }
            }
            return obj;
        }
        public void SWExecuteNonQuery(string storedProcedureName,
                                    params SqlParameter[] arrParam)
        {

            object obj = new object();
            // Open the connection
            using (SqlConnection SWConnection = swotcom.SwotConnection())
            {
                SWConnection.Open();

                // Define the command
                using (SqlCommand cmd = new SqlCommand())
                {
                    cmd.Connection = SWConnection;
                    cmd.CommandType = CommandType.StoredProcedure;
                    cmd.CommandText = storedProcedureName;
                    cmd.CommandTimeout = int.MaxValue;
                    // Handle the parameters
                    if (arrParam != null)
                    {
                        foreach (SqlParameter param in arrParam)
                            cmd.Parameters.Add(param);
                    }

                    obj = cmd.ExecuteNonQuery();
                }
            }

        }
        public SqlDataReader SWGetDataReader(string storedProcedureName,
                                  params SqlParameter[] arrParam)
        {

            SqlDataReader dr;
            // Open the connection
            SqlConnection SWConnection = swotcom.SwotConnection();

            SWConnection.Open();

            // Define the command
            using (SqlCommand cmd = new SqlCommand())
            {
                cmd.Connection = SWConnection;
                cmd.CommandType = CommandType.StoredProcedure;
                cmd.CommandText = storedProcedureName;

                // Handle the parameters
                if (arrParam != null)
                {
                    foreach (SqlParameter param in arrParam)
                        cmd.Parameters.Add(param);
                }


                dr = cmd.ExecuteReader(CommandBehavior.CloseConnection);
            }
            return dr;
        }
    }
}
