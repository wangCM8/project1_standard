using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using Telerik.WinControls;
using TelerikWinFormsApp5.Properties;

namespace TelerikWinFormsApp5
{
    public partial class RadForm2 : Telerik.WinControls.UI.RadForm
    {
        public RadForm2()
        {
            InitializeComponent();
            this.FormBorderStyle = FormBorderStyle.None;


            //Global.sqlCommand.Parameters.Clear();
            //Global.sqlCommand.CommandText = "Select";

            //Global.connection1.Open();
            //Global.sqlCommand.ExecuteNonQuery();
            //Global.connection1.Close();


        }

        private void RadForm2_Load(object sender, EventArgs e)
        {
            //radGroupBox1.Location.X = 698;
            //radGroupBox1.Location.Y = 421;
        }

        private void radLabel3_Click(object sender, EventArgs e)
        {

        }

        private void radGroupBox1_Initialized(object sender, EventArgs e)
        {

        }

        // private void radProgressBar1_Click(object sender, EventArgs e)
        // {
        //     radProgressBar1.Value1 += 10;
        // }

        private void pictureBox4_Click(object sender, EventArgs e)
        {

        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {

        }
        private void CheckEnter(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == (char)13)
                radButton1.PerformClick();
        }
        private void radButton1_Click(object sender, EventArgs e)
        {
            using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
            {
                using (SqlCommand cmd = conn.CreateCommand())
                {
                    cmd.CommandText = "SELECT * FROM [Staff] WHERE Account=@Account AND Password=@Password";
                    cmd.Parameters.AddWithValue("@Account", "admin");  
                    cmd.Parameters.AddWithValue("@Password", "admin");
                    conn.Open();
                    SqlDataReader reader = cmd.ExecuteReader();
                    while (reader.Read())
                    {
                        string test1 = reader["Account"].ToString();
                        string test2 = reader["Password"].ToString();
                    }
                    reader.Close();
                }
            }
            //Global.sqlCommand.Parameters.Clear();
            //Global.sqlCommand.CommandText = "SELECT * FROM [Staff] WHERE Account=@Account AND Password=@Password";


            //Global.connection1.Open();
            //Global.sqlCommand.ExecuteNonQuery();
            //Global.connection1.Close();

            //連接資料庫
            //dataConnection.Open();

            //塞C#參數到SQL語法中的參數
            //mySqlCmd.Parameters.AddWithValue("@value1", teachID);

            //搜尋到的資料取出
            //連結讀取資料庫資料的元件            執行ExecuteReader()
            //SqlDataReader dataReader = Global.sqlCommand.ExecuteReader();

            //開始讀資料
            //while (dataReader.Read())
            //{
            //    //dataReader ["欄位名稱"].ToString()    資料庫的資料
            //    //CS_ID = Convert.ToInt32(dataReader["CS_ID"]);
            //    //classDate = Convert.ToDateTime(dataReader["classDate"]);
            //    string test1 = dataReader["Account"].ToString();
            //    string test2 = dataReader["Password"].ToString();
            //    //classStartTime = Convert.ToDate(dataReader["classStartTime"]);
            //    //classEndTime = Convert.ToDate(dataReader["classEndTime"]);
            //}

            ////關閉讀取資料庫資料的元件
            //dataReader.Close();

            //關閉資料庫
            //Global.connection1.Close();


        }

        //private void pictureBox5_Click(object sender, EventArgs e)
        //{
        //    Size size = new Size(200, 150);
        //    pictureBox5.Size = size;
        //}
    }
}
