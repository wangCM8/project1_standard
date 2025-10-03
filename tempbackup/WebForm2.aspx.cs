using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
// for WebMethod
using System.Web.Services;
// install Newtonsoft package in NuGet
using Newtonsoft.Json;
// for DB
using System.Web.Configuration;
using System.Data.SqlClient;
using System.Data;


namespace Kafo_Web_Demo
{
    public partial class WebForm2 : System.Web.UI.Page
    {
        protected void Page_Load(object sender, EventArgs e)
        {

        }

        // function 引數變數個數/名稱必須與回傳的js物件中個數/keyName相同，否則server error 500
        [WebMethod]
        public static string GetPerformanceData(string type, string[] num, string[] date, string[] target)  //必須設為static function
        {
            System.Diagnostics.Debug.WriteLine(type);
            //System.Diagnostics.Debug.WriteLine(num);
            System.Diagnostics.Debug.WriteLine(date);
            System.Diagnostics.Debug.WriteLine(target);
            // 連結資料庫
            List<Dictionary<string, string>> data = new List<Dictionary<string, string>>();
            using (SqlConnection Conn = new SqlConnection(WebConfigurationManager.ConnectionStrings["KafoConnectionStringSA"].ConnectionString))
            {
                Conn.Open();
                if (type == "machine")
                {
                    string mIDs = string.Join(",", num);
                    // 設定連線
                    SqlCommand cmd = new SqlCommand();
                    cmd.CommandText = "dbo.sp_get_StaffPerformance_by_MachineID";
                    cmd.Connection = Conn;
                    cmd.CommandType = CommandType.StoredProcedure;

                    // 設定變數
                    cmd.Parameters.Add("@MachineID", SqlDbType.NVarChar).Value = mIDs;
                    cmd.Parameters.Add("@startTime", SqlDbType.DateTime).Value = date[0];
                    cmd.Parameters.Add("@endTime", SqlDbType.DateTime).Value = date[1];

                    SqlDataReader dr = cmd.ExecuteReader();
                    DataTable dt = new DataTable();
                    dt.Load(dr);

                    Dictionary<string, string> staff_Performance = new Dictionary<string, string>();
                    foreach (DataRow row in dt.Rows)
                    {
                        string mID = row["MachineID"].ToString();
                        string pCount = row["PCount"].ToString();
                        staff_Performance[mID] = pCount;
                    }
                    data.Add(staff_Performance);

                    dr.Close();
                    dt.Dispose();
                    cmd.Dispose();
                }
                else if (type == "operator")
                {
                    foreach(string StaffID in num)
                    {
                        // 設定連線
                        SqlCommand cmd = new SqlCommand();
                        cmd.CommandText = "dbo.sp_get_StaffPerformance_by_StaffID";
                        cmd.Connection = Conn;
                        cmd.CommandType = CommandType.StoredProcedure;

                        // 設定變數
                        cmd.Parameters.Add("@StaffID", SqlDbType.Int).Value = int.Parse(StaffID);
                        cmd.Parameters.Add("@startTime", SqlDbType.DateTime).Value = date[0];
                        cmd.Parameters.Add("@endTime", SqlDbType.DateTime).Value = date[1];

                        SqlDataReader dr = cmd.ExecuteReader();
                        DataTable dt = new DataTable();
                        dt.Load(dr);

                        Dictionary<string, string> staff_Performance = new Dictionary<string, string>();
                        foreach (DataRow row in dt.Rows)
                        {
                            string mID = row["MachineID"].ToString();
                            string pCount = row["PCount"].ToString();
                            staff_Performance[mID] = pCount;
                        }
                        staff_Performance["StaffID"] = StaffID;
                        data.Add(staff_Performance);

                        dr.Close();
                        dt.Dispose();
                        cmd.Dispose();
                    }
                }
                else if (type == "customer")
                {
                }
            }

            ////轉成JSON格式, 須在Web.config中設中MaxJsonLength
            string json = JsonConvert.SerializeObject(data);
            return json;
        }
    }
}