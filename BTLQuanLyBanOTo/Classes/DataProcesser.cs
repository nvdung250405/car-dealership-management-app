using System;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;

namespace BTLQuanLyBanOTo.Classes
{
    internal class DataProcesser : IDisposable
    {
        private SqlConnection conn;
        private bool disposed;

        public static string ConnectionString
        {
            get
            {
                try
                {
                    var setting = ConfigurationManager.ConnectionStrings["myConnectionString"];
                    if (setting != null && !string.IsNullOrWhiteSpace(setting.ConnectionString))
                    {
                        return setting.ConnectionString;
                    }
                }
                catch { }
                return "Server=.;Database=QuanLyCuaHangOto;Integrated Security=True";
            }
        }

        public DataProcesser()
        {
            conn = new SqlConnection(ConnectionString);
        }

        //hàm tạo có đối nhân chuỗi kết nối
        public DataProcesser(string connStr)
        {
            //gán và khởi tạo
            conn = new SqlConnection(connStr);
        }

        //mở kết nối
        public void OpenConnection()
        {
            if (disposed)
            {
                throw new ObjectDisposedException(nameof(DataProcesser));
            }
            if (conn.State == ConnectionState.Broken)
            {
                conn.Close();
            }
            if (conn.State != ConnectionState.Open)
            {
                conn.Open();
            }
        }

        //đóng kết nối
        public void CloseConnection()
        {
            if (conn != null && conn.State != ConnectionState.Closed)
            {
                conn.Close();
            }
        }

        private T ExecuteWithCommand<T>(string query, SqlParameter[] prms, Func<SqlCommand, T> action)
        {
            try
            {
                OpenConnection();
                using (SqlCommand cmd = new SqlCommand(query, conn))
                {
                    if (prms != null)
                    {
                        cmd.Parameters.AddRange(prms);
                    }
                    try
                    {
                        return action(cmd);
                    }
                    finally
                    {
                        cmd.Parameters.Clear();
                    }
                }
            }
            finally
            {
                CloseConnection();
            }
        }

        //hàm thực thi câu lệnh select -> trả về bảng
        public DataTable ExecuteQuery(string query, SqlParameter[] prms = null)
        {
            return ExecuteWithCommand(query, prms, cmd =>
            {
                DataTable dt = new DataTable();
                using (SqlDataAdapter adt = new SqlDataAdapter(cmd))
                {
                    adt.Fill(dt);
                }
                return dt;
            });
        }

        //thực thi câu lệnh ins, upd, del -> trả về số dòng bị ảnh hưởng
        public int ExecuteNonQuery(string query, SqlParameter[] prms = null)
        {
            return ExecuteWithCommand(query, prms, cmd => cmd.ExecuteNonQuery());
        }

        //thực thi truy vấn -> trả về một giá trị (count, max, min, sum, ...)
        public object ExecuteScalar(string query, SqlParameter[] prms = null)
        {
            return ExecuteWithCommand(query, prms, cmd => cmd.ExecuteScalar());
        }

        public void Dispose()
        {
            if (!disposed)
            {
                disposed = true;
                if (conn != null)
                {
                    conn.Dispose();
                    conn = null;
                }
            }
        }
    }
}
