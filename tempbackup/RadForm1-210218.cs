using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Telerik.WinControls;
using Telerik.WinControls.UI;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Windows.Forms.DataVisualization.Charting;
using Axis = System.Windows.Forms.DataVisualization.Charting.Axis;
using System.IO;
using System.Xml;
using System.Configuration;
using Telerik.WinControls.Export;
using Telerik.WinControls.Data;
using Telerik.WinControls.UI.Export;
using System.Threading.Tasks;
using CellFormattingEventArgs = Telerik.WinControls.UI.CellFormattingEventArgs;

namespace TelerikWinFormsApp5
{
    public struct Global
    {
        public static SqlConnection connection1;
        public static SqlCommand sqlCommand;

        public static bool[] CNCconnection = new bool[8];
        public static ushort[] cncHandle = new ushort[8];
        public static string[] cncIP = new string[8];
        public static int[] cncport = new int[8];

        public static int intStaffID;   //read from Staff sqltable
        public static string strName;
        public static string strPosition;
        public static bool boolAuthority_1;
        public static bool boolAuthority_2;
        public static bool boolAuthority_3;
        public static bool boolAuthority_4;
        public static bool boolAuthority_5;
        public static bool boolAuthority_6;
        public static bool boolAuthority_7;
        public static bool boolAuthority_8;
        public static bool boolAuthority_9;
        public static bool boolAuthority_10;
        public static bool boolAuthority_11;
        public static bool boolAuthority_12;
        public static bool boolAuthority_13;
        public static bool boolAuthority_14;
        public static bool boolAuthority_15;
        public static bool boolAuthority_16;
        public static bool boolAuthority_17;
        public static bool boolAuthority_18;
        public static bool boolAuthority_19;
        public static bool boolAuthority_20;
        public static string strAccount;
        public static string strPassword;

    }

    public enum CNCState
    {
        Gray = 0,
        Green = 1,
        Yellow = 2,
        Red = 3,
        Others = 4
        // 0 : gray light  1 : green light  2 : yellow light  3 : red light
    }

    public struct SingletonInOut
    {
        // from scanmachine
        public Focas1.ODBST oDBST;
        public Focas1.ODBALMMSG2 oDBALMMSG2;
        public string teststring;
    };

    // Sql table format
    public struct SqlHistoryFormat
    {
        public int intHistoryID;
        public bool boolHistoryID;
        public int intMachineID;
        public bool boolMachineID;
        public int intStaffID;
        public bool boolStaffID;
        public string stringTime;
        public bool boolTime;
        public int intState; // 0 : gray light  1 : green light  2 : yellow light  3 : red light 
        public bool boolState;
        public float floatSpindleLoading;
        public bool boolSpindleLoading;
        public float floatSpindleSpeed;
        public bool boolSpindleSpeed;
        public float floatFeed;
        public bool boolFeed;
        public int intT_number;
        public bool boolT_number;
        public string stringProgramName;
        public bool boolProgramName;
        public int intBlklabel;
        public bool boolBlklabel;
        public int intPartscount;
        public bool boolPartscount;
        public int intPartstotal;
        public bool boolPartstotal;
        public int intPartsrequired;
        public bool boolPartsrequired;
    };

    public struct SqlAlarmFormat
    {
        public string stringAlarmID;
        public string stringAlarmMsg;
        public string stringAlmSecondaryID;
    };




    public partial class RadForm1 : Telerik.WinControls.UI.RadForm
    {
        private static object lock1 = new object();
        private static object lock2 = new object();
        private static object lock3 = new object();
        private static object lock4 = new object();
        private static object lock5 = new object();
        private static object lock6 = new object();
        private static object lock7 = new object();
        private static object lock8 = new object();

        // Focas related var
        //ushort[] cncHandle = new ushort[8];

        //sql table declare
        SqlHistoryFormat[] sqlHistory = new SqlHistoryFormat[8];
        SqlHistoryFormat[] sqlHistoryLast = new SqlHistoryFormat[8];
        SqlAlarmFormat[] sqlAlarm = new SqlAlarmFormat[8];
        SqlAlarmFormat[] sqlOPmsg = new SqlAlarmFormat[8];
        int[] OPmsgstate = new int[8];
        int[] OPmsgstateLast = new int[8] { 0, 0, 0, 0, 0, 0, 0, 0 };
        int[] myStaffID = new int[8] { 0, 0, 0, 0, 0, 0, 0, 0 };
        int[] myStaffIDLast = new int[8] { 0, 0, 0, 0, 0, 0, 0, 0 };

        static string myPath = System.Environment.CurrentDirectory;


        Image newImageBlack = Image.FromFile("pictures/BlackLight.bmp"); // Green , Yellow ,Red Lights
        Image newImageGreen = Image.FromFile("pictures/GreenLight.bmp");
        Image newImageYellow = Image.FromFile("pictures/YellowLight.bmp");
        Image newImageRed = Image.FromFile("pictures/RedLight.bmp");
        Image newImageWhite = Image.FromFile("pictures/WhiteLight.bmp");

        Image imageMachineNo1Gray = Image.FromFile("pictures/gray/gray1.bmp");  // Machine No Color Gray
        Image imageMachineNo2Gray = Image.FromFile("pictures/gray/gray2.bmp");
        Image imageMachineNo3Gray = Image.FromFile("pictures/gray/gray3.bmp");
        Image imageMachineNo4Gray = Image.FromFile("pictures/gray/gray4.bmp");
        Image imageMachineNo5Gray = Image.FromFile("pictures/gray/gray5.bmp");
        Image imageMachineNo6Gray = Image.FromFile("pictures/gray/gray6.bmp");
        Image imageMachineNo7Gray = Image.FromFile("pictures/gray/gray7.bmp");
        Image imageMachineNo8Gray = Image.FromFile("pictures/gray/gray8.bmp");

        Image imageMachineNo1Green = Image.FromFile("pictures/green/green1.bmp");  // Machine No Color Green
        Image imageMachineNo2Green = Image.FromFile("pictures/green/green2.bmp");
        Image imageMachineNo3Green = Image.FromFile("pictures/green/green3.bmp");
        Image imageMachineNo4Green = Image.FromFile("pictures/green/green4.bmp");
        Image imageMachineNo5Green = Image.FromFile("pictures/green/green5.bmp");
        Image imageMachineNo6Green = Image.FromFile("pictures/green/green6.bmp");
        Image imageMachineNo7Green = Image.FromFile("pictures/green/green7.bmp");
        Image imageMachineNo8Green = Image.FromFile("pictures/green/green8.bmp");

        Image imageMachineNo1Yellow = Image.FromFile("pictures/yellow/orange1.bmp");  // Machine No Color Yellow
        Image imageMachineNo2Yellow = Image.FromFile("pictures/yellow/orange2.bmp");
        Image imageMachineNo3Yellow = Image.FromFile("pictures/yellow/orange3.bmp");
        Image imageMachineNo4Yellow = Image.FromFile("pictures/yellow/orange4.bmp");
        Image imageMachineNo5Yellow = Image.FromFile("pictures/yellow/orange5.bmp");
        Image imageMachineNo6Yellow = Image.FromFile("pictures/yellow/orange6.bmp");
        Image imageMachineNo7Yellow = Image.FromFile("pictures/yellow/orange7.bmp");
        Image imageMachineNo8Yellow = Image.FromFile("pictures/yellow/orange8.bmp");

        Image imageMachineNo1Red = Image.FromFile("pictures/red/red1.bmp");  // Machine No Color Red
        Image imageMachineNo2Red = Image.FromFile("pictures/red/red2.bmp");
        Image imageMachineNo3Red = Image.FromFile("pictures/red/red3.bmp");
        Image imageMachineNo4Red = Image.FromFile("pictures/red/red4.bmp");
        Image imageMachineNo5Red = Image.FromFile("pictures/red/red5.bmp");
        Image imageMachineNo6Red = Image.FromFile("pictures/red/red6.bmp");
        Image imageMachineNo7Red = Image.FromFile("pictures/red/red7.bmp");
        Image imageMachineNo8Red = Image.FromFile("pictures/red/red8.bmp");


        Image imageIconSurveillanceEnable = Image.FromFile("pictures/icons/surveillance100.bmp");  // Icon photos
        Image imageIconStatisticsEnable = Image.FromFile("pictures/icons/statistics100.bmp");
        Image imageIconAlarmEnable = Image.FromFile("pictures/icons/alarm100.bmp");
        Image imageIconSettingEnable = Image.FromFile("pictures/icons/setting100.bmp");

        Image imageIconSurveillanceDisable = Image.FromFile("pictures/icons/surveillanceGr100.png");  // Icon photos
        Image imageIconStatisticsDisable = Image.FromFile("pictures/icons/statisticsGr100.png");
        Image imageIconAlarmDisable = Image.FromFile("pictures/icons/alarmGr100.png");
        Image imageIconSettingDisable = Image.FromFile("pictures/icons/settingGr100.png");


        //string strUserPhotoFilePath = "C://Users/porte/source/repos/TelerikWinFormsApp5/pictures/StaffPhoto/";
        string strUserPhotoFilePath = "pictures/StaffPhoto/";



        public RadForm1()
        {
            try
            {
                Thread t = new Thread(new ThreadStart(StartForm));
                t.Start();
                //Thread.Sleep(5000);
                InitializeComponent();
                //t.Abort();

                ThemeResolutionService.ApplicationThemeName = "FluentDark";


                //create sql connection
                //Global.connection1 = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=Kafo;Integrated Security=True");
                Global.connection1 = new SqlConnection(ConfigurationManager.ConnectionStrings["KafoConnectionStringSA"].ConnectionString);
                Global.sqlCommand = Global.connection1.CreateCommand();
                Global.sqlCommand.CommandType = CommandType.Text;



                DeleteAndInsertOneIntoSqlHistoryRealTime(); // delete from [HistoryRealTime] and insert 8 rows into (one for each machine)

                CheckLastAndInsertRowsForTurnOnPCintoSqlTest();
                ////check and insert Row into sql for last time shutting down



                t.Abort();





                Stopwatch sw1 = new Stopwatch();
                Stopwatch sw2 = new Stopwatch();






                //timer1.Interval = 1000;
                //timer1.Enabled = true;
                //backgroundWorker1.RunWorkerAsync();


                try
                {
                    //sw1.Start();
                    //connection1.Open();
                    //sw1.Stop();
                    //DialogResult Result = MessageBox.Show("Elapsed Time is " + sw1.ElapsedMilliseconds.ToString()+ "ms", "Title here", MessageBoxButtons.OKCancel);

                    //connection2.Open();
                }
                catch (Exception)
                {
                    //sw1.Stop();
                    Console.WriteLine(string.Format("Elapsed Time is {0} Milliseconds", sw1.ElapsedMilliseconds));
                    DialogResult Result = MessageBox.Show(sw1.ElapsedMilliseconds.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    throw;
                }

                //var d = DateTime.Now;

                //DateTime myDateTime = DateTime.Now;
                //string sqlFormattedDate = myDateTime.ToString("yyyy-MM-dd HH:mm:ss.fff");








                Global.connection1.Close();

                //connection2.Close();

                //Console.WriteLine(string.Format("5 times Elapsed Time is {0} Milliseconds", sw2.ElapsedMilliseconds));

                /*try
                {
                    SqlConnection connection1 = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=Northwind;Integrated Security=True");
                    SqlConnection connection2 = new SqlConnection(@"Data Source=.\SQLEXPRESS;Initial Catalog=Northwind1;Integrated Security=True");
                }
                catch (Exception)
                {
                    DialogResult Result = MessageBox.Show("歡迎來到C#世界........", "你好 老套但是不會膩顯示", MessageBoxButtons.OKCancel);

                    if (Result == DialogResult.OK)
                    {
                        MessageBox.Show("按下OK", "有回傳值顯示");
                    }
                    else if (Result == DialogResult.Cancel)
                    {
                        MessageBox.Show("按下Cancel", "有回傳值顯示");
                    }
                    throw;
                }
                */


                //chart1.Series.Clear();
                //Series s1 = chart1.Series.Add("s1");
                //s1.ChartType = SeriesChartType.RangeBar;
                ////Series s2 = chart1.Series.Add("s2");
                ////s2.ChartType = SeriesChartType.RangeBar;

                //Axis ax = chart1.ChartAreas[0].AxisX;
                //Axis ay = chart1.ChartAreas[0].AxisY;

                //ax.Minimum = 0.5;  // we have only one slot
                //ax.Maximum = 1.5;  // the bar is centered on its value (1)
                //ay.Minimum = 0;
                //ay.Maximum = 100;

                //int pt11 = s1.Points.AddXY(1, 100, 0);
                //int pt12 = s1.Points.AddXY(1, 80, 0);
                //int pt13 = s1.Points.AddXY(1, 60, 50);

                //int pt21 = s1.Points.AddXY(1, 93, 97);
                ////int pt22 = s1.Points.AddXY(1, 85, 75);
                ////int pt23 = s1.Points.AddXY(1, 55, 45);

                //s1.Points[pt11].Color = Color.Gray;
                //s1.Points[pt12].Color = Color.Green;
                //s1.Points[pt13].Color = Color.Red;
                //s1.Points[pt21].Color = Color.Yellow;
                ////s1.Points[pt22].Color = Color.DarkSeaGreen;
                ////s1.Points[pt23].Color = Color.DeepPink;
                //charttest();
                init_chart();

                radDropDownList1.SelectedIndex = 0; // pageviewpage1
                radDropDownList2.SelectedIndex = 0; // pageviewpage2
                //radDropDownList3.SelectedIndex = 0; // pageviewpage2
                radDateTimePicker1.Value = DateTime.Now.Date;
                radDateTimePicker2.Value = DateTime.Now.Date;
                radDateTimePicker3.Value = DateTime.Now.Date;
                radDateTimePicker4.Value = DateTime.Now.Date;
                chart4.Show();
                radGridView2.Hide();
                radLabel14.Show();
                radLabel15.Show();
                radLabel16.Show();
                radLabel17.Show();
                radLabel18.Show();
                radLabel48.Show();
                radLabel49.Show();
                radLabel50.Show();
                radLabel51.Show();
                radLabel52.Show();
                radTextBox6.Hide();

                radDropDownList3.Items.Add("M. 1");
                radDropDownList3.Items.Add("M. 2");
                radDropDownList3.Items.Add("M. 3");
                radDropDownList3.Items.Add("M. 4");
                radDropDownList3.Items.Add("M. 5");
                radDropDownList3.Items.Add("M. 6");
                radDropDownList3.Items.Add("M. 7");
                radDropDownList3.Items.Add("M. 8");
                radDropDownList3.SelectedIndex = 0;
                radCheckedDropDownList2.Items.Add("M. 1");
                radCheckedDropDownList2.Items.Add("M. 2");
                radCheckedDropDownList2.Items.Add("M. 3");
                radCheckedDropDownList2.Items.Add("M. 4");
                radCheckedDropDownList2.Items.Add("M. 5");
                radCheckedDropDownList2.Items.Add("M. 6");
                radCheckedDropDownList2.Items.Add("M. 7");
                radCheckedDropDownList2.Items.Add("M. 8");
                radCheckedDropDownList2.Items[0].Checked = true;
                //foreach (RadCheckedListDataItem item in this.radCheckedDropDownList2.Items)
                //{
                //    if (item.Text == "M. 1")
                //    {
                //        item.Checked = true;
                //    }
                //}


                //radOpenFileDialog1.ShowDialog();

                int machineno;
                //string[] cncIP = new string[8];
                for (int i = 0; i < Global.cncIP.Length; i++)
                {
                    Global.cncIP[i] = "";
                }
                //int[] cncport = new int[8]; 
                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.Load("xml/XMLParameters.xml");//   LoadXml(strXML);

                XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Machine");
                foreach (XmlNode node in xmlNodeList)
                {
                    machineno = Convert.ToInt32(node.SelectSingleNode("no").InnerText);
                    Global.cncIP[machineno - 1] = node.SelectSingleNode("IP").InnerText;
                    Global.cncport[machineno - 1] = Convert.ToInt32(node.SelectSingleNode("port").InnerText);
                }
                radTextBox7.Text = Global.cncIP[0];
                radTextBox8.Text = Global.cncport[0].ToString();
                radTextBox10.Text = Global.cncIP[1];
                radTextBox9.Text = Global.cncport[1].ToString();
                radTextBox12.Text = Global.cncIP[2];
                radTextBox11.Text = Global.cncport[2].ToString();
                radTextBox14.Text = Global.cncIP[3];
                radTextBox13.Text = Global.cncport[3].ToString();
                radTextBox16.Text = Global.cncIP[4];
                radTextBox15.Text = Global.cncport[4].ToString();
                radTextBox18.Text = Global.cncIP[5];
                radTextBox17.Text = Global.cncport[5].ToString();
                radTextBox20.Text = Global.cncIP[6];
                radTextBox19.Text = Global.cncport[6].ToString();
                radTextBox22.Text = Global.cncIP[7];
                radTextBox21.Text = Global.cncport[7].ToString();

                xmlNodeList = xmlDoc.SelectNodes("/Parameters/Pagex");
                foreach (XmlNode node in xmlNodeList)
                {
                    if (node.SelectSingleNode("ItemString").InnerText == "radTimePicker1")
                    {
                        radTimePicker1.Value = DateTime.Parse(node.SelectSingleNode("ValueString").InnerText);
                    }
                    else if (node.SelectSingleNode("ItemString").InnerText == "radTimePicker2")
                    {
                        radTimePicker2.Value = DateTime.Parse(node.SelectSingleNode("ValueString").InnerText);
                    }
                    else if (node.SelectSingleNode("ItemString").InnerText == "radTimeSpanPicker1")
                    {
                        radTimeSpanPicker1.Value = TimeSpan.Parse(node.SelectSingleNode("ValueString").InnerText);
                    }
                }

                for (int i = 0; i < 8; i++)
                {
                    Global.CNCconnection[i] = false;
                }
                //for (int i=0;i<8;i++)
                for (int i = 0; i < 1; i++)
                {
                    if (Global.cncIP[i] != "")
                    {
                        Focas1.focas_ret ret1 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3(Global.cncIP[i], (ushort)Global.cncport[i], 1, out Global.cncHandle[i]);
                        Global.CNCconnection[i] = (ret1 == Focas1.EW_OK) ? true : false;

                    }
                }

                if (Global.CNCconnection[0] == false)
                {
                    MessageBox.Show("FXXX", "Title here", MessageBoxButtons.OKCancel);
                }


                //Thread[] threads = new Thread[8];
                //for (int i = 0; i < 8; i++)
                //{
                //    threads[i] = new Thread(Mythread1);
                //}
                //for (int i = 0; i < 8; i++)
                //{
                //    threads[i].Start(i);
                //}

                //Task.Run(Testscan);

                Task[] task = new Task[8];
                for (int i = 1; i <= 2; i++)
                {
                    task[i] = new Task(ScanMachine, i);
                }
                for (int i = 1; i <= 2; i++)
                {
                    task[i].Start() ;
                }

                timer1.Interval = 1000;
                timer1.Enabled = true;

                int x = 0;

                //Focas1.focas_ret ret2 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3("192.168.1.86", 8193, 5, out cncHandle[1]);
                //Focas1.focas_ret ret3 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3("192.168.1.86", 8193, 5, out cncHandle[2]);
                //Focas1.focas_ret ret4 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3("192.168.1.86", 8193, 5, out cncHandle[3]);
                //Focas1.focas_ret ret5 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3("192.168.1.86", 8193, 5, out cncHandle[4]);
                //Focas1.focas_ret ret6 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3("192.168.1.86", 8193, 5, out cncHandle[5]);
                //Focas1.focas_ret ret7 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3("192.168.1.86", 8193, 5, out cncHandle[6]);
                //Focas1.focas_ret ret8 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3("192.168.1.86", 8193, 5, out cncHandle[7]);

                //t.Abort();

                //MessageBox.Show("h1:" + cncHandle[0].ToString() + "\n"
                //              + "h2:" + cncHandle2.ToString() + "\n"
                //              + "h2:" + cncHandle3.ToString() + "\n"
                //              + "h2:" + cncHandle4.ToString() + "\n"
                //              + "h2:" + cncHandle5.ToString() + "\n"
                //              + "h2:" + cncHandle6.ToString() + "\n"
                //              + "h2:" + cncHandle7.ToString() + "\n"
                //              + "h2:" + cncHandle8.ToString(), "Title here", MessageBoxButtons.OKCancel);

                //backgroundWorker1.RunWorkerAsync();

                //Focas1.ODBAXIS X_MAC = new Focas1.ODBAXIS();
                //Focas1.cnc_machine(Global.cncHandle[0], 1, 8, X_MAC);
                ////MessageBox.Show((X_MAC.data[0] / 1000.0).ToString("F3"), "Title here", MessageBoxButtons.OKCancel);

                //Focas1.ODBST oDBST = new Focas1.ODBST();
                //Focas1.cnc_statinfo(Global.cncHandle[0], oDBST);

                //Focas1.ALMINFO_1 aLMINFO_1 = new Focas1.ALMINFO_1();
                //Focas1.cnc_rdalminfo(Global.cncHandle[0], 1, 3, 20, aLMINFO_1);

                //Focas1.ODBALMMSG oDBALMMSG = new Focas1.ODBALMMSG();
                //short x1 = 10;
                //Focas1.cnc_rdalmmsg(Global.cncHandle[0], 1, ref x1, oDBALMMSG);

                //Focas1.ODBALMMSG2 oDBALMMSG2 = new Focas1.ODBALMMSG2();
                //short x2 = 10;
                //Focas1.cnc_rdalmmsg2(Global.cncHandle[0], -1, ref x2, oDBALMMSG2);


                //ExplorerControl explorerControl1 = new ExplorerControl();
                //explorerControl1.CurrentDirectoryPath = @"C:\";
                //this.radPageViewPage10.Controls.Add(explorerControl1);
                //explorerControl1.Show();


                //RadForm2 radForm2 = new RadForm2();
                //radForm2.ShowDialog();

                //string strFilePath = "C://Users/porte/source/repos/TelerikWinFormsApp5/pictures/StaffPhoto/";
                //string strFileName = "Porter";            
                //this.radPageViewPage14.Image = Image.FromFile($"{strFilePath}{strFileName}.bmp");

                backgroundWorker1.RunWorkerAsync();


                //ShapedForm2 shapedForm2 = new ShapedForm2();
                //shapedForm2.Show();

                //RadPageViewNavigationViewElement.MouseClickedEvent = mytest();

                AuthorityUpdate();

                //radButton18.Text = "Login";
                //radButton17.Text = "取消";
                //radButton2.Text = "サインアウト";

                //Object obj = new Object();
                //obj = radButton18;
                //RadButton radButtonTest = new RadButton();
                //radButtonTest = radButton18;
                //radButtonTest.Text = radButton18.GetType(); //.ToString  ;// "Just for test";

                LanguageUpdate();

                //CreatSqlTestTable();  //create 86400 rows into sql [test] table


                //tabControl1.SizeMode = TabSizeMode.Fixed;
                //tabControl1.ItemSize = new Size(tabControl1.Size.Width/2,40);


                //test to call sql procedure
                //DateTime dateTimeStart = new DateTime();
                //DateTime dateTimeEnd = new DateTime();
                //dateTimeStart = DateTime.Now.Date;
                //dateTimeEnd = DateTime.Now.Date.AddDays(1);

                //string sqlFormattedDateTimeStart = dateTimeStart.ToString("yyyy-MM-dd HH:mm:ss.fff");
                //string sqlFormattedDateTimeEnd = dateTimeEnd.ToString("yyyy-MM-dd HH:mm:ss.fff");
                //Global.sqlCommand.Parameters.Clear();
                //Global.sqlCommand.CommandText = "dbo.sp_get_StaffPerformance ";
                //Global.sqlCommand.CommandType = CommandType.StoredProcedure;
                //Global.sqlCommand.Parameters.AddWithValue("@StaffID", 0);
                //Global.sqlCommand.Parameters.AddWithValue("@MachineID", 1);
                //Global.sqlCommand.Parameters.AddWithValue("@startTime", dateTimeStart);
                //Global.sqlCommand.Parameters.AddWithValue("@endTime", dateTimeEnd);
                //Global.connection1.Open();
                //SqlDataReader dataReader = Global.sqlCommand.ExecuteReader();
                //radGridView5.MasterTemplate.LoadFrom(dataReader);
                //dataReader.Close();
                //Global.connection1.Close();


            }
            catch (Exception e)
            {
                MessageBox.Show(e.ToString());
            }


        }

        static void Mythread1(object param)
        {
            //int j = 0;
            //while (true)
            //{
            //    Thread.Sleep(1000);
            //    for (int i = 0; i < 8; i++)
            //    {
            //        if (Global.CNCconnection[i] == false)
            //        {
            //            Focas1.focas_ret ret1 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3(Global.cncIP[i], (ushort)Global.cncport[i], 5, out Global.cncHandle[i]);
            //            Global.CNCconnection[i] = (ret1 == Focas1.EW_OK) ? true : false ;
            //        }
            //    }

            //    Console.WriteLine("[" + param.ToString() + "]");
            //    if (j > 10) j = 0;
            //    else j++;
            //}
        }

        public void StartForm()
        {
            Application.Run(new ShapedForm1());
        }

        private void radPageView2_SelectedPageChanged(object sender, EventArgs e)
        {

        }

        private void radPageView1_SelectedPageChanged(object sender, EventArgs e)
        {

        }

        private void radPageViewPage4_Paint(object sender, PaintEventArgs e)
        {

        }

        private void radPanel5_Paint(object sender, PaintEventArgs e)
        {

        }

        private void radPanel5_Click(object sender, EventArgs e)
        {

        }

        private void radProgressBar1_Click(object sender, EventArgs e)
        {

        }

        private void backgroundWorker1_DoWork(object sender, DoWorkEventArgs e)
        {
            //Focas1.ODBST oDBST = new Focas1.ODBST();
            //Focas1.ODBAXIS X_MAC = new Focas1.ODBAXIS();
            //Thread.Sleep(10000);

            for (int i = 0; i <= 1000; i++)
            {
                if (backgroundWorker1.CancellationPending)
                {
                    e.Cancel = true;
                    return;
                }
                Thread.Sleep(100);

                //Focas1.ODBST oDBST = new Focas1.ODBST();
                //Focas1.ODBAXIS X_MAC = new Focas1.ODBAXIS();
                //this.Invoke((MethodInvoker)delegate
                //{ 
                //    backgroundWorker1.ReportProgress(i);
                //    if (i == 1000) i = 0;

                //    short s=0;
                //    s=Focas1.cnc_statinfo(cncHandle[0], oDBST);

                //    s=Focas1.cnc_machine(cncHandle[0], 1, 8, X_MAC);
                //    radTextBox3.Text = (X_MAC.data[0] / 1000.0).ToString("F3"); // X_MAC.data[0].ToString();

                //});

            }

        }

        private void backgroundWorker1_ProgressChanged(object sender, ProgressChangedEventArgs e)
        {
            this.Invoke((MethodInvoker)delegate
            {
                radTextBox1.Text = e.ProgressPercentage.ToString();
            });
        }

        private void radButton1_Click(object sender, EventArgs e)
        {
            //if (backgroundWorker1.IsBusy)
            //{
            //    backgroundWorker1.CancelAsync();
            //}
            //else
            //{
            //    backgroundWorker1.RunWorkerAsync();
            //}
            string strFilePath = "C://Users/porte/source/repos/TelerikWinFormsApp5/pictures/StaffPhoto/";
            string strFileName = "Porter2";
            this.radPageViewPage14.Image = Image.FromFile($"{strFilePath}{strFileName}.bmp");
        }

        int counter;

        private void timer1_Tick(object sender, EventArgs e)
        {
            string[] strDisplay = new string[8]; // "", strDisplay2 = "", strDisplay3 = "", strDisplay4 = "", strDisplay5 = "", strDisplay6 = "", strDisplay7 = "", strDisplay8 = "";
            DateTime myDateTime = DateTime.Now;
            string sqlFormattedDate = myDateTime.ToString("yyyy-MM-dd HH:mm:ss.fff");
            string[] myretstring = new string[8];
            Queue<Focas1.ODBALMMSG2_data> AlmMsgQ = new Queue<Focas1.ODBALMMSG2_data>();
            Focas1.ODBALMMSG2_data[] AlmMsg = new Focas1.ODBALMMSG2_data[10];
            Focas1.ODBALMMSG2_data[] AlmMsgLast = new Focas1.ODBALMMSG2_data[10];

            SingletonMach1 singletonMach1 = SingletonMach1.GetInstance();
            SingletonMach2 singletonMach2 = SingletonMach2.GetInstance();
            SingletonMach3 singletonMach3 = SingletonMach3.GetInstance();
            SingletonMach4 singletonMach4 = SingletonMach4.GetInstance();
            SingletonMach5 singletonMach5 = SingletonMach5.GetInstance();
            SingletonMach6 singletonMach6 = SingletonMach6.GetInstance();
            SingletonMach7 singletonMach7 = SingletonMach7.GetInstance();
            SingletonMach8 singletonMach8 = SingletonMach8.GetInstance();

            Stopwatch sw = new Stopwatch();
            Stopwatch sw_total = new Stopwatch();
            sw_total.Start();
            counter++;
            for(int i = 0; i < 8; i++)
            {
                myretstring[i] = "[myret]\r\n";
            }
            //radTextBox2.Text = counter.ToString();

            //sqlFormattedDate = myDateTime.ToString("yyyy-MM-dd HH:mm:ss.fff");
            //Global.sqlCommand.CommandText = "insert into [History_RealTime] (MachineID,StaffID,Time,State,SpindleLoading) " +
            //    "values(123,456,'" + sqlFormattedDate + "',789,12.34) ";

            //Global.connection1.Open();
            //Global.sqlCommand.ExecuteNonQuery();
            //Global.connection1.Close();




            Focas1.ODBST[] oDBST = new Focas1.ODBST[8];
            for (int i = 0; i < 1; i++)
            //for (int i = 0; i < oDBST.Length; i++)
            {
                sw.Reset();
                sw.Start();
                oDBST[i] = new Focas1.ODBST();
                Focas1.focas_ret myret0 = (Focas1.focas_ret)Focas1.cnc_statinfo(Global.cncHandle[i], oDBST[i]);
                sw.Stop();

                if (myret0 == Focas1.EW_OK) { myretstring[i] += "0:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "0:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
            }


            label23.Text = oDBST[0].run.ToString() + "/" + oDBST[0].emergency.ToString() + "/" + sqlHistoryLast[1].intState.ToString(); //for test

            for (int i = 0; i < 1; i++)
            //for (int i = 0; i < oDBST.Length; i++)
            {

                if ((oDBST[i].emergency != 0) || (oDBST[i].alarm != 0))   // emergency or alarm
                {
                    allmachineGYRWLight(1, 2, 2, 1, 2);
                }
                else if ((oDBST[i].emergency == 0) && (oDBST[i].alarm == 0))   // emergency or alarm
                {
                    allmachineGYRWLight(1, 2, 2, 0, 2);
                }

                if (oDBST[i].run == 0) // stop
                {
                    allmachineGYRWLight(1, 0, 0, 2, 2);
                }
                if (oDBST[i].run == 2)   // hold 
                {
                    allmachineGYRWLight(1, 0, 1, 2, 2);
                }
                if (oDBST[i].run == 3) // start
                {
                    allmachineGYRWLight(1, 1, 0, 2, 2);
                }

                if ((oDBST[i].emergency != 0) || (oDBST[i].alarm != 0))
                {
                    sqlHistory[i].intState = 3; //ALM
                }
                else if ((oDBST[i].emergency == 0) && (oDBST[i].alarm == 0) && (oDBST[i].run == 3))
                {
                    sqlHistory[i].intState = 1; //START
                }
                else if ((oDBST[i].emergency == 0) && (oDBST[i].alarm == 0) && (oDBST[i].run == 2))
                {
                    sqlHistory[i].intState = 2; //HALT
                }
                else
                {
                    sqlHistory[i].intState = 0;
                    if (sqlHistoryLast[i].intState == 2)
                    {
                        sqlHistory[i].intState = 2;
                    }
                }

                //machineNoFrameBoarderColor(1, sqlHistory[i].intState);
                //machineNoColor(1, sqlHistory[i].intState);
                //machineNoHeight(1, 33);


                //machineNoFrameBoarderColor(i+1, sqlHistory[i].intState);
                //machineNoColor(i+1, sqlHistory[i].intState);
                //machineNoHeight(i+1, 33);

                //break;

                //sqlHistory.stringTime=sqlFormattedDate; // for test

                //Global.sqlCommand.Parameters.Clear();
                //Global.sqlCommand.CommandText = "insert into [History] (MachineID,StaffID,Time,State,SpindleLoading) values(1,@StaffID,@Time,@State,@SpindleLoading)";
                //Global.sqlCommand.Parameters.AddWithValue("@StaffID", sqlHistory.intStaffID);
                //Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory.stringTime);
                //Global.sqlCommand.Parameters.AddWithValue("@State", sqlHistory.intState);
                //Global.sqlCommand.Parameters.AddWithValue("@SpindleLoading", sqlHistory.floatSpindleLoading);

                //Global.connection1.Open();
                //Global.sqlCommand.ExecuteNonQuery();
                //Global.connection1.Close();

                //Global.sqlCommand.Parameters.Clear();
                //Global.sqlCommand.CommandText = "UPDATE History_RealTime " +
                //                                "SET StaffID = @StaffID, " +
                //                                    "Time = @Time, " +
                //                                    "State = @State, " +
                //                                    "SpindleLoading = @SpindleLoading " +
                //                                "WHERE MachineID = 1";

                //Global.sqlCommand.Parameters.AddWithValue("@StaffID", sqlHistory.intStaffID);
                //Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory.stringTime);
                //Global.sqlCommand.Parameters.AddWithValue("@State", sqlHistory.intState);
                //Global.sqlCommand.Parameters.AddWithValue("@SpindleLoading", sqlHistory.floatSpindleLoading);

                //Global.connection1.Open();
                //Global.sqlCommand.ExecuteNonQuery();
                //Global.connection1.Close();






                //machine2GYRWLight(1, 1, 1, 1);
                //machine3GYRWLight(1, 1, 1, 1);
                //machine4GYRWLight(1, 1, 1, 1);
                //machine5GYRWLight(1, 1, 1, 1);
                //machine6GYRWLight(1, 1, 1, 1);
                //machine7GYRWLight(1, 1, 1, 1);
                //machine8GYRWLight(1, 1, 1, 1);

                //machineNoFrameBoarderColor(2, 1);
                //machineNoFrameBoarderColor(3, 2);
                //machineNoFrameBoarderColor(4, 3);
                //machineNoFrameBoarderColor(5, 0);
                //machineNoFrameBoarderColor(6, 1);
                //machineNoFrameBoarderColor(7, 2);

                //machineNoColor(2, 1);
                //machineNoColor(3, 2);
                //machineNoColor(4, 3);
                //machineNoColor(5, 0);
                //machineNoColor(6, 1);
                //machineNoColor(7, 2);

                //machineNoHeight(2, 66);
                //machineNoHeight(3, 99);
                //machineNoHeight(4, 10);
                //machineNoHeight(5, 25);
                //machineNoHeight(6, 50);
                //machineNoHeight(7, 100);









                //Focas1.ODBAXIS X_MAC = new Focas1.ODBAXIS();
                //Focas1.cnc_machine(cncHandle[0], 1, 8, X_MAC);

                //radTextBox3.Text = (X_MAC.data[0]/1000.0).ToString("F3"); // X_MAC.data[0].ToString();

                //if(sqlHistory[i].intState == 3)
                //{
                //Focas1.ODBALMMSG oDBALMMSG = new Focas1.ODBALMMSG();
                //short x1 = 10;
                //short myret = Focas1.cnc_rdalmmsg(Global.cncHandle[i], 1, ref x1, oDBALMMSG);
                sw.Reset();
                sw.Start();
                Focas1.ODBALMMSG2 oDBALMMSG2 = new Focas1.ODBALMMSG2();
                short x2 = 10;
                //short myret1 = Focas1.cnc_rdalmmsg2(cncHandle[0], -1, ref x2, oDBALMMSG2); // return 0
                Focas1.focas_ret myret1 = (Focas1.focas_ret)Focas1.cnc_rdalmmsg2(Global.cncHandle[i], -1, ref x2, oDBALMMSG2);
                sw.Stop();
                if (myret1 == Focas1.EW_OK) { myretstring[i] += "1:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "1:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                AlmMsg[0] = oDBALMMSG2.msg1;
                AlmMsg[1] = oDBALMMSG2.msg2;
                AlmMsg[2] = oDBALMMSG2.msg3;
                AlmMsg[3] = oDBALMMSG2.msg4;
                AlmMsg[4] = oDBALMMSG2.msg5;
                AlmMsg[5] = oDBALMMSG2.msg6;
                AlmMsg[6] = oDBALMMSG2.msg7;
                AlmMsg[7] = oDBALMMSG2.msg8;
                AlmMsg[8] = oDBALMMSG2.msg9;
                AlmMsg[9] = oDBALMMSG2.msg10;

                if (sqlHistoryLast[i].intState != 3)
                {
                    for(int j=0;j<10;j++)
                    {
                        if(AlmMsg[j].alm_no!=0)
                        {
                            AlmMsgQ.Enqueue(AlmMsg[j]);
                        }
                    }
                    AlmMsgLast = AlmMsg;
                }
                else
                {
                    for(int j=0;j<10;j++)
                    {                    
                        for(int k=0;k<10;k++)
                        {
                        
                            if (AlmMsg[j].alm_no == AlmMsgLast[k].alm_no)
                            {
                                AlmMsgQ.Enqueue(AlmMsg[j]);
                            }
                        }
                    }
                    AlmMsgLast = AlmMsg;
                }




                sqlAlarm[i].stringAlarmID = oDBALMMSG2.msg1.alm_no.ToString() + "/" + oDBALMMSG2.msg1.type.ToString() + "/" + oDBALMMSG2.msg1.axis.ToString();
                sqlAlarm[i].stringAlarmMsg = oDBALMMSG2.msg1.alm_msg.ToString();
                sqlAlarm[i].stringAlmSecondaryID = oDBALMMSG2.msg1.msg_len.ToString();

                strDisplay[i] += "<<almmsg2.msg1>>" + "\r\n"
                             + "almno:" + oDBALMMSG2.msg1.alm_no.ToString() + ";\r\n"
                             + "type:" + oDBALMMSG2.msg1.type.ToString() + ";\r\n"
                             + "axis:" + oDBALMMSG2.msg1.axis.ToString() + ";\r\n"
                             + "msg_len:" + oDBALMMSG2.msg1.msg_len.ToString() + ";\r\n"
                             + "alm_msg:" + oDBALMMSG2.msg1.alm_msg.ToString() + ";\r\n";
                strDisplay[i] += "<<almmsg2.msg2>>" + "\r\n"
                             + "almno:" + oDBALMMSG2.msg2.alm_no.ToString() + ";\r\n"
                             + "type:" + oDBALMMSG2.msg2.type.ToString() + ";\r\n"
                             + "axis:" + oDBALMMSG2.msg2.axis.ToString() + ";\r\n"
                             + "msg_len:" + oDBALMMSG2.msg2.msg_len.ToString() + ";\r\n"
                             + "alm_msg:" + oDBALMMSG2.msg2.alm_msg.ToString() + ";\r\n";


                radLabel22.Text = oDBALMMSG2.msg1.alm_msg.ToString();
                radLabel23.Text = oDBALMMSG2.msg2.alm_msg.ToString();
                radLabel24.Text = oDBALMMSG2.msg3.alm_msg.ToString();


                sw.Reset();
                sw.Start();
                Focas1.focas_ret myret2 = (Focas1.focas_ret)Focas1.cnc_stopophis(Global.cncHandle[i]);
                sw.Stop();
                if (myret2 == Focas1.EW_OK) { myretstring[i] += "2:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "2:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                sw.Reset();
                sw.Start();
                ushort myhisno = 0;
                Focas1.focas_ret myret3 = (Focas1.focas_ret)Focas1.cnc_rdalmhisno(Global.cncHandle[i], out myhisno);
                sw.Stop();
                if (myret3 == Focas1.EW_OK) { myretstring[i] += "3:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "3:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                sw.Reset();
                sw.Start();
                Focas1.ODBAHIS5 oDBAHIS5 = new Focas1.ODBAHIS5();
                Focas1.focas_ret myret4 = (Focas1.focas_ret)Focas1.cnc_rdalmhistry5(Global.cncHandle[i], 1, 50, 25804, oDBAHIS5);
                sw.Stop();
                if (myret4 == Focas1.EW_OK) { myretstring[i] += "4:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "4:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                sw.Reset();
                sw.Start();
                Focas1.focas_ret myret5 = (Focas1.focas_ret)Focas1.cnc_startophis(Global.cncHandle[i]);
                sw.Stop();
                if (myret5 == Focas1.EW_OK) { myretstring[i] += "5:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "5:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                //short mylanguage;
                //Focas1.focas_ret myret6 = (Focas1.focas_ret)Focas1.cnc_getlanguage(cncHandle[0], out mylanguage);  // just for 32



                strDisplay[i] += "<<almhisno>>" + "\r\n"
                             + "hisno:" + myhisno.ToString() + ";\r\n"
                             + "<<almhistry5.data1>>" + "\r\n"
                             + "alm_grp:" + oDBAHIS5.alm_his.data1.alm_grp.ToString() + ";\r\n"
                             + "alm_no:" + oDBAHIS5.alm_his.data1.alm_no.ToString() + ";\r\n"
                             + "axis_no:" + oDBAHIS5.alm_his.data1.axis_no.ToString() + ";\r\n"
                             + "datetime:" + oDBAHIS5.alm_his.data1.year.ToString() + "/"
                                           + oDBAHIS5.alm_his.data1.month.ToString() + "/"
                                           + oDBAHIS5.alm_his.data1.day.ToString() + " "
                                           + oDBAHIS5.alm_his.data1.hour.ToString() + ":"
                                           + oDBAHIS5.alm_his.data1.minute.ToString() + ":"
                                           + oDBAHIS5.alm_his.data1.second.ToString() + ";\r\n"
                             + "len_msg:" + oDBAHIS5.alm_his.data1.len_msg.ToString() + ";\r\n"
                             + "pth_no:" + oDBAHIS5.alm_his.data1.pth_no.ToString() + ";\r\n"
                             + "dsp_flg:" + oDBAHIS5.alm_his.data1.dsp_flg.ToString() + ";\r\n"
                             + "axis_num:" + oDBAHIS5.alm_his.data1.axis_num.ToString() + ";\r\n"
                             + "alm_msg:" + oDBAHIS5.alm_his.data1.alm_msg.ToString() + ";\r\n";

                //}

                sw.Reset();
                sw.Start();
                Focas1.IODBPSD_1 iODBPSD_1_1 = new Focas1.IODBPSD_1(); //
                Focas1.focas_ret myret6 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6711, 0, 8, iODBPSD_1_1);  // param 6711 : PARTS COUNT
                sw.Stop();
                if (myret6 == Focas1.EW_OK) { myretstring[i] += "6:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "6:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                sw.Reset();
                sw.Start();
                Focas1.IODBPSD_1 iODBPSD_1_2 = new Focas1.IODBPSD_1(); //
                Focas1.focas_ret myret7 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6712, 0, 8, iODBPSD_1_2);  // param 6712 : PARTS TOTAL
                sw.Stop();
                if (myret7 == Focas1.EW_OK) { myretstring[i] += "7:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "7:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                sw.Reset();
                sw.Start();
                Focas1.IODBPSD_1 iODBPSD_1_3 = new Focas1.IODBPSD_1(); //
                Focas1.focas_ret myret8 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6713, 0, 8, iODBPSD_1_3);  // param 6713 : PARTS REQUIRED
                sw.Stop();
                if (myret8 == Focas1.EW_OK) { myretstring[i] += "8:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "8:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                //Focas1.IODBPSD_1 iODBPSD_1_4 = new Focas1.IODBPSD_1(); //
                //Focas1.focas_ret myret9 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6750, 0, 8, iODBPSD_1_4);  // param 6750 : POWER ON TIME
                //Focas1.IODBPSD_1 iODBPSD_1_5 = new Focas1.IODBPSD_1(); //
                //Focas1.focas_ret myret10 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6751, 0, 8, iODBPSD_1_5);  // param 6751 : OPERATING TIME 1
                //Focas1.IODBPSD_1 iODBPSD_1_6 = new Focas1.IODBPSD_1(); //
                //Focas1.focas_ret myret11 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6752, 0, 8, iODBPSD_1_6);  // param 6752 : OPERATING TIME 2
                //Focas1.IODBPSD_1 iODBPSD_1_7 = new Focas1.IODBPSD_1(); //
                //Focas1.focas_ret myret12 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6753, 0, 8, iODBPSD_1_7);  // param 6753 : CUTTING TIME 1
                //Focas1.IODBPSD_1 iODBPSD_1_8 = new Focas1.IODBPSD_1(); //
                //Focas1.focas_ret myret13 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6754, 0, 8, iODBPSD_1_8);  // param 6754 : CUTTING TIME 2
                //Focas1.IODBPSD_1 iODBPSD_1_9 = new Focas1.IODBPSD_1(); //
                //Focas1.focas_ret myret14 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6757, 0, 8, iODBPSD_1_9);  // param 6757 : CYCLE TIME 1
                //Focas1.IODBPSD_1 iODBPSD_1_10 = new Focas1.IODBPSD_1(); //
                //Focas1.focas_ret myret15 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[i], 6758, 0, 8, iODBPSD_1_10);  // param 6758 : CYCLE TIME 2

                sqlHistory[i].intPartscount = iODBPSD_1_1.ldata;
                sqlHistory[i].intPartstotal = iODBPSD_1_2.ldata;
                sqlHistory[i].intPartsrequired = iODBPSD_1_3.ldata;

                strDisplay[i] += "<<param>>" + "\r\n"
                                           + "parts count:" + iODBPSD_1_1.ldata.ToString() + ";\r\n"
                                           + "parts total:" + iODBPSD_1_2.ldata.ToString() + ";\r\n"
                                           + "parts required:" + iODBPSD_1_3.ldata.ToString() + ";\r\n";
                //+ "power on time:" + iODBPSD_1_4.ldata.ToString() + ";\r\n"
                //+ "operating time1:" + iODBPSD_1_5.ldata.ToString() + ";\r\n"
                //+ "operating time2:" + iODBPSD_1_6.ldata.ToString() + ";\r\n"
                //+ "cutting time1:" + iODBPSD_1_7.ldata.ToString() + ";\r\n"
                //+ "cutting time2:" + iODBPSD_1_8.ldata.ToString() + ";\r\n"
                //+ "cycle time1:" + iODBPSD_1_9.ldata.ToString() + ";\r\n"
                //+ "cycle time2:" + iODBPSD_1_10.ldata.ToString() + ";\r\n";

                sw.Reset();
                sw.Start();
                Focas1.ODBM oDBM = new Focas1.ODBM();
                string strVal;
                int intmytoolno = 0;
                Focas1.focas_ret myret16 = (Focas1.focas_ret)Focas1.cnc_rdmacro(Global.cncHandle[i], 4120, 10, oDBM);   // macro 4120 : tool number
                if (myret16 == Focas1.EW_OK)
                {
                    strVal = string.Format("{0:d9}", Math.Abs(oDBM.mcr_val));
                    if (0 < oDBM.dec_val) strVal = strVal.Insert(9 - oDBM.dec_val, ".");
                    if (oDBM.mcr_val < 0) strVal = "-" + strVal;
                    intmytoolno = (int)Convert.ToDouble(strVal);
                }
                else
                {

                }
                sw.Stop();
                if (myret16 == Focas1.EW_OK) { myretstring[i] += "16:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "16:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                sqlHistory[i].intT_number = intmytoolno;
                strDisplay[i] += "<<tool no>>" + "\r\n"
                                             + "tool no:" + intmytoolno.ToString() + ";\r\n";


                //char[] mychar = new char[244];
                //Focas1.focas_ret myret17 = (Focas1.focas_ret)Focas1.cnc_pdf_rdmain(Global.cncHandle[i], mychar);     // main program
                //string mystring1 = new string(mychar);
                //mystring1 = mystring1.TrimEnd('\0');
                //strDisplay[i] += "<<main prg>>" + "\r\n"
                //                              + mystring1 + ";\r\n";


                //Focas1.ODBEXEPRG oDBEXEPRG = new Focas1.ODBEXEPRG();                                        // currently executing program name and no
                //Focas1.focas_ret myret18 = (Focas1.focas_ret)Focas1.cnc_exeprgname(Global.cncHandle[i], oDBEXEPRG);
                //string mystring2 = new string(oDBEXEPRG.name);
                //int intexeprgno = oDBEXEPRG.o_num;
                //mystring2 = mystring2.TrimEnd('\0');
                //mystring2.Substring(mystring2.LastIndexOf('/') + 1);
                //sqlHistory[i].stringProgramName = mystring2;
                //strDisplay[i] += "<<exe prg>>" + "\r\n"
                //                             + intexeprgno.ToString() + ".\r\n" + mystring2 + ";\r\n";


                //int myprogno, myblkno;
                //Focas1.focas_ret myret19 = (Focas1.focas_ret)Focas1.cnc_rdactpt(cncHandle[0], out myprogno, out myblkno);      // test ret : EW_EJECT
                //strDisplay1 += "<<prg/blk no>>" + "\r\n"
                //                             + myprogno.ToString() + "/" + myblkno.ToString() + ";\r\n";

                //Focas1.PRGPNT pRGPNT = new Focas1.PRGPNT();                                                              
                //Focas1.PRGPNT pRGPNTnext = new Focas1.PRGPNT();
                //Focas1.focas_ret myret20 = (Focas1.focas_ret)Focas1.cnc_rdexecpt(cncHandle[0], pRGPNT, pRGPNTnext);    // test ret : EW_VERSION


                //Focas1.ODBM oDBM1 = new Focas1.ODBM();
                //string strVal1;
                //int intmyblklabel = 0;
                //Focas1.focas_ret myret21 = (Focas1.focas_ret)Focas1.cnc_rdmacro(Global.cncHandle[i], 4114, 10, oDBM1);   // macro 4114 : prg blk label, ex:N10
                //if (myret16 == Focas1.EW_OK)
                //{
                //    strVal1 = string.Format("{0:d9}", Math.Abs(oDBM1.mcr_val));
                //    if (0 < oDBM1.dec_val) strVal1 = strVal1.Insert(9 - oDBM1.dec_val, ".");
                //    if (oDBM1.mcr_val < 0) strVal1 = "-" + strVal1;
                //    intmyblklabel = (int)Convert.ToDouble(strVal1);
                //}
                //else
                //{

                //}

                //sqlHistory[i].intBlklabel = intmyblklabel;
                //strDisplay[i] += "<<blk label>>" + "\r\n"
                //                             + "blk label:" + intmyblklabel.ToString() + ";\r\n";

                sw.Reset();
                sw.Start();
                Focas1.focas_ret myret21 = (Focas1.focas_ret)Focas1.cnc_rdactpt(Global.cncHandle[i], out int prog_no, out int blk_no);
                sw.Stop();
                if (myret21 == Focas1.EW_OK) { myretstring[i] += "21:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "21:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                sqlHistory[i].intBlklabel = blk_no;
                sqlHistory[i].stringProgramName = prog_no.ToString();
                strDisplay[i] += "<<blk label>>" + "\r\n"
                                             + "blk label:" + blk_no.ToString() + ";\r\n"
                                             + "prog no:" + prog_no.ToString() + ";\r\n";


                //int prog_bc;
                //Focas1.focas_ret myret22 = (Focas1.focas_ret)Focas1.cnc_rdblkcount(cncHandle[0], out prog_bc);   // test ret : EW_VERSION

                //Focas1.ODBPMCALM oDBPMCALM = new Focas1.ODBPMCALM();
                //short ret23result,temp = 10;
                //Focas1.focas_ret myret23 = (Focas1.focas_ret)Focas1.pmc_rdalmmsg(Global.cncHandle[i], 1,ref temp, out ret23result, oDBPMCALM);

                sw.Reset();
                sw.Start();
                Focas1.OPMSG3 oPMSG3 = new Focas1.OPMSG3();
                short temp = 1;
                Focas1.focas_ret myret24 = (Focas1.focas_ret)Focas1.cnc_rdopmsg3(Global.cncHandle[i], -1, ref temp, oPMSG3);
                sw.Stop();
                if (myret24 == Focas1.EW_OK) { myretstring[i] += "24:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                else { myretstring[i] += "24:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                OPmsgstate[i] = oPMSG3.msg1.datano;
                

                strDisplay[i] += "<<opmsg>>" + "\r\n"
                                             + "data:" + oPMSG3.msg1.data.ToString() + ";\r\n"
                                             + "datano:" + oPMSG3.msg1.datano.ToString() + ";\r\n"
                                             + "type:" + oPMSG3.msg1.type.ToString() + ";\r\n";


                if (sqlHistory[i].intState != 3 && (sqlHistory[i].intPartstotal == sqlHistoryLast[i].intPartstotal + 1))
                {
                    sqlHistory[i].intState = 2;
                }

                machineNoFrameBoarderColor(i + 1, sqlHistory[i].intState);
                machineNoColor(i + 1, sqlHistory[i].intState);
                machineNoHeight(i + 1, 33);

            }


            int[] Statetotal = new int[5] { 0, 0, 0, 0, 0 };
            for (int j = 0; j < 8; j++)
            {
                switch (sqlHistory[j].intState)
                {
                    case 0: //Gray
                        Statetotal[0]++;
                        break;
                    case 1:
                        Statetotal[1]++;
                        break;
                    case 2:
                        Statetotal[2]++;
                        break;
                    case 3:
                        Statetotal[3]++;
                        break;
                    default://others
                        Statetotal[4]++;
                        break;
                }
            }

            label5.Text = Statetotal[1].ToString();
            label20.Text = Statetotal[2].ToString();
            label21.Text = Statetotal[3].ToString();
            label22.Text = Statetotal[0].ToString();


            sw.Restart();
            lock(lock1)
            {
                
                string test = singletonMach1.singletonInOut.teststring;
                int x = 0;
            }
            lock (lock2)
            {

                string test = singletonMach2.singletonInOut.teststring;
                int x = 0;
            }
            lock (lock3)
            {

                string test = singletonMach3.singletonInOut.teststring;
                int x = 0;
            }
            sw.Stop();
            myretstring[0] += "99:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n";


            //textBox2.Text = strDisplay[0] + myretstring[0];
            //textBox3.Text = strDisplay[1] + myretstring[1];
            //textBox5.Text = strDisplay[2] + myretstring[2];
            //textBox7.Text = strDisplay[3] + myretstring[3];
            //textBox9.Text = strDisplay[4] + myretstring[4];
            //textBox11.Text = strDisplay[5] + myretstring[5];
            //textBox13.Text = strDisplay[6] + myretstring[6];
            //textBox15.Text = strDisplay[7] + myretstring[7];


            //int[] myStaffID = new int[8] { 0, 0, 0, 0, 0, 0, 0, 0 };
            //int[] myStaffIDLast = new int[8] { 0, 0, 0, 0, 0, 0, 0, 0 };

            myStaffID[0] = Convert.ToInt32(label35.Text);
            myStaffID[1] = Convert.ToInt32(label36.Text);
            myStaffID[2] = Convert.ToInt32(label37.Text);
            myStaffID[3] = Convert.ToInt32(label38.Text);
            myStaffID[4] = Convert.ToInt32(label39.Text);
            myStaffID[5] = Convert.ToInt32(label40.Text);
            myStaffID[6] = Convert.ToInt32(label41.Text);
            myStaffID[7] = Convert.ToInt32(label42.Text);

            for (int a = 0; a <= 7; a++)
            {
                sqlHistory[a].stringTime = sqlFormattedDate; // for test
            }

            //for(int i=1;i<=8;i++)
            for (int i = 1; i <= 1; i++)
            {
                Global.sqlCommand.Parameters.Clear();
                Global.sqlCommand.CommandText = "insert into [History] (MachineID,StaffID,Time,State,SpindleLoading,T_Number,[Program Name],[Blk label],[Parts count],[Parts total],[Parts required]) "
                    + "values(@MachineID,@StaffID,@Time,@State,@SpindleLoading,@T_Number,@ProgramName,@Blklabel,@Partscount,@Partstotal,@Partsrerquired)";
                //Global.sqlCommand.CommandText = "insert into [History] (MachineID,StaffID,Time,State,SpindleLoading,T_Number,[Blk label],[Parts count],[Parts total],[Parts required]) "
                //    + "values(@MachineID,@StaffID,@Time,@State,@SpindleLoading,@T_Number,@Blklabel,@Partscount,@Partstotal,@Partsrerquired)";
                Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);
                Global.sqlCommand.Parameters.AddWithValue("@StaffID", myStaffID[i - 1]);
                Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i - 1].stringTime);
                Global.sqlCommand.Parameters.AddWithValue("@State", sqlHistory[i - 1].intState);
                Global.sqlCommand.Parameters.AddWithValue("@SpindleLoading", sqlHistory[i - 1].floatSpindleLoading);
                Global.sqlCommand.Parameters.AddWithValue("@T_Number", sqlHistory[i - 1].intT_number);
                string s = sqlHistory[i - 1].stringProgramName;
                if (s == null) { s = ""; }
                Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s);
                Global.sqlCommand.Parameters.AddWithValue("@Blklabel", sqlHistory[i - 1].intBlklabel);
                Global.sqlCommand.Parameters.AddWithValue("@Partscount", sqlHistory[i - 1].intPartscount);
                Global.sqlCommand.Parameters.AddWithValue("@Partstotal", sqlHistory[i - 1].intPartstotal);
                Global.sqlCommand.Parameters.AddWithValue("@Partsrerquired", sqlHistory[i - 1].intPartsrequired);

                Global.connection1.Open();
                Global.sqlCommand.ExecuteNonQuery();
                Global.connection1.Close();

                Global.sqlCommand.Parameters.Clear();
                Global.sqlCommand.CommandText = "UPDATE History_RealTime " +
                                                "SET StaffID = @StaffID, " +
                                                    "Time = @Time, " +
                                                    "State = @State, " +
                                                    "SpindleLoading = @SpindleLoading, " +
                                                    "T_Number = @T_Number, " +
                                                    "[Program Name] = @ProgramName, " +
                                                    "[Blk label] = @Blklabel, " +
                                                    "[Parts count] = @Partscount, " +
                                                    "[Parts total] = @Partstotal, " +
                                                    "[Parts required] = @Partsrerquired " +
                                                "WHERE MachineID = @MachineID";

                Global.sqlCommand.Parameters.AddWithValue("@StaffID", myStaffID[i - 1]);
                Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i - 1].stringTime);
                Global.sqlCommand.Parameters.AddWithValue("@State", sqlHistory[i - 1].intState);
                Global.sqlCommand.Parameters.AddWithValue("@SpindleLoading", sqlHistory[i - 1].floatSpindleLoading);
                Global.sqlCommand.Parameters.AddWithValue("@T_Number", sqlHistory[i - 1].intT_number);
                Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s); //sqlHistory[i - 1].stringProgramName);
                Global.sqlCommand.Parameters.AddWithValue("@Blklabel", sqlHistory[i - 1].intBlklabel);
                Global.sqlCommand.Parameters.AddWithValue("@Partscount", sqlHistory[i - 1].intPartscount);
                Global.sqlCommand.Parameters.AddWithValue("@Partstotal", sqlHistory[i - 1].intPartstotal);
                Global.sqlCommand.Parameters.AddWithValue("@Partsrerquired", sqlHistory[i - 1].intPartsrequired);
                Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);

                Global.connection1.Open();
                Global.sqlCommand.ExecuteNonQuery();
                Global.connection1.Close();
            }


            //for(int i=1;i<=8;i++) // History_Changed
            for (int i = 1; i <= 1; i++)
            {
                int ChangedReason = 0;
                if (sqlHistoryLast[i - 1].intState != sqlHistory[i - 1].intState) { ChangedReason = ChangedReason + 1; }
                if (myStaffIDLast[i - 1] != myStaffID[i - 1]) { ChangedReason = ChangedReason + 10; }
                if (sqlHistoryLast[i - 1].stringProgramName != sqlHistory[i - 1].stringProgramName) { ChangedReason = ChangedReason + 100; }
                if (sqlHistoryLast[i - 1].intPartscount != sqlHistory[i - 1].intPartscount) { ChangedReason = ChangedReason + 1000; }
                if (sqlHistoryLast[i - 1].intPartstotal != sqlHistory[i - 1].intPartstotal) { ChangedReason = ChangedReason + 10000; }
                if (sqlHistoryLast[i - 1].intPartsrequired != sqlHistory[i - 1].intPartsrequired) { ChangedReason = ChangedReason + 100000; }
                ////string s = sqlHistory[i - 1].stringProgramName;
                ////if (s == null) { s = ""; }
                //if ( (sqlHistoryLast[i - 1].intState != sqlHistory[i - 1].intState)
                //  //|| (sqlHistoryLast[i - 1].intStaffID != sqlHistory[i - 1].intStaffID)
                //  || (myStaffIDLast[i - 1] != myStaffID[i-1])
                //  || (sqlHistoryLast[i - 1].stringProgramName != sqlHistory[i - 1].stringProgramName)
                //  || (sqlHistoryLast[i - 1].intPartscount != sqlHistory[i - 1].intPartscount)
                //  || (sqlHistoryLast[i - 1].intPartstotal != sqlHistory[i - 1].intPartstotal)
                //  || (sqlHistoryLast[i - 1].intPartsrequired != sqlHistory[i - 1].intPartsrequired)
                //   )
                if (ChangedReason != 0)
                {

                    Global.sqlCommand.Parameters.Clear();
                    Global.sqlCommand.CommandText = "insert into [History_Changed] (MachineID,StaffID,Time,State,[Program Name],[Parts count],[Parts total],[Parts required],ChangedReason) "
                        + "values(@MachineID,@StaffID,@Time,@State,@ProgramName,@Partscount,@Partstotal,@Partsrerquired,@ChangedReason)";
                    //Global.sqlCommand.CommandText = "insert into [History] (MachineID,StaffID,Time,State,SpindleLoading,T_Number,[Blk label],[Parts count],[Parts total],[Parts required]) "
                    //    + "values(@MachineID,@StaffID,@Time,@State,@SpindleLoading,@T_Number,@Blklabel,@Partscount,@Partstotal,@Partsrerquired)";
                    Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);
                    Global.sqlCommand.Parameters.AddWithValue("@StaffID", myStaffID[i - 1]);
                    Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i - 1].stringTime);
                    Global.sqlCommand.Parameters.AddWithValue("@State", sqlHistory[i - 1].intState);
                    //Global.sqlCommand.Parameters.AddWithValue("@SpindleLoading", sqlHistory[i - 1].floatSpindleLoading);
                    //Global.sqlCommand.Parameters.AddWithValue("@T_Number", sqlHistory[i - 1].intT_number);
                    string s = sqlHistory[i - 1].stringProgramName;
                    if (s == null) { s = ""; }
                    Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s);
                    //Global.sqlCommand.Parameters.AddWithValue("@Blklabel", sqlHistory[i - 1].intBlklabel);
                    Global.sqlCommand.Parameters.AddWithValue("@Partscount", sqlHistory[i - 1].intPartscount);
                    Global.sqlCommand.Parameters.AddWithValue("@Partstotal", sqlHistory[i - 1].intPartstotal);
                    Global.sqlCommand.Parameters.AddWithValue("@Partsrerquired", sqlHistory[i - 1].intPartsrequired);
                    //Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", ChangedReason);
                    if (sqlHistoryLast[i - 1].intState != sqlHistory[i - 1].intState)// just care about state change , others later
                    {
                        Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", 1);
                    }
                    else
                    {
                        Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", 0);
                    }
                    Global.connection1.Open();
                    Global.sqlCommand.ExecuteNonQuery();
                    //Global.sqlCommand.ExecuteNonQuery();
                    Global.connection1.Close();

                    Global.sqlCommand.Parameters.Clear();
                    Global.sqlCommand.CommandText = "insert into [History_Changed] (MachineID,StaffID,Time,State,[Program Name],[Parts count],[Parts total],[Parts required],ChangedReason) "
                        + "values(@MachineID,@StaffID,@Time,@State,@ProgramName,@Partscount,@Partstotal,@Partsrerquired,@ChangedReason)";
                    //Global.sqlCommand.CommandText = "insert into [History] (MachineID,StaffID,Time,State,SpindleLoading,T_Number,[Blk label],[Parts count],[Parts total],[Parts required]) "
                    //    + "values(@MachineID,@StaffID,@Time,@State,@SpindleLoading,@T_Number,@Blklabel,@Partscount,@Partstotal,@Partsrerquired)";
                    Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);
                    Global.sqlCommand.Parameters.AddWithValue("@StaffID", myStaffID[i - 1]);
                    Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i - 1].stringTime);
                    Global.sqlCommand.Parameters.AddWithValue("@State", sqlHistory[i - 1].intState);
                    //Global.sqlCommand.Parameters.AddWithValue("@SpindleLoading", sqlHistory[i - 1].floatSpindleLoading);
                    //Global.sqlCommand.Parameters.AddWithValue("@T_Number", sqlHistory[i - 1].intT_number);
                    //string s = sqlHistory[i - 1].stringProgramName;
                    s = sqlHistory[i - 1].stringProgramName;
                    if (s == null) { s = ""; }
                    Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s);
                    //Global.sqlCommand.Parameters.AddWithValue("@Blklabel", sqlHistory[i - 1].intBlklabel);
                    Global.sqlCommand.Parameters.AddWithValue("@Partscount", sqlHistory[i - 1].intPartscount);
                    Global.sqlCommand.Parameters.AddWithValue("@Partstotal", sqlHistory[i - 1].intPartstotal);
                    Global.sqlCommand.Parameters.AddWithValue("@Partsrerquired", sqlHistory[i - 1].intPartsrequired);
                    //Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", ChangedReason);
                    Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", 2);
                    Global.connection1.Open();
                    Global.sqlCommand.ExecuteNonQuery();
                    //Global.sqlCommand.ExecuteNonQuery();
                    Global.connection1.Close();

                }
                else
                {
                    Global.sqlCommand.Parameters.Clear();
                    Global.sqlCommand.CommandText = "WITH CTE AS(SELECT TOP (1) * FROM History_Changed WHERE MachineID = @MachineID ORDER BY HistoryID DESC) "
                                                   + "UPDATE CTE SET Time = @Time ";
                    Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);
                    Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i - 1].stringTime);

                    Global.connection1.Open();
                    Global.sqlCommand.ExecuteNonQuery();
                    Global.connection1.Close();
                }
            }


            //for (int i = 1; i <= 8; i++) // alarm
            for (int i = 1; i <= 1; i++) // alarm
            {
                if (sqlHistory[i - 1].intState == 3)
                {
                    if (sqlHistoryLast[i - 1].intState != 3)
                    {
                        Global.sqlCommand.Parameters.Clear();
                        Global.sqlCommand.CommandText = "insert into [Alarm] (MachineID,AlarmID,AlarmMsg,AlmSecondaryID,[Program Name],[Blk label],T_number,Time) "
                                                                 + "values(@MachineID,@AlarmID,@AlarmMsg,@AlmSecondaryID,@ProgramName,@Blklabel,@T_Number,@Time)";
                        Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);
                        string s1 = sqlAlarm[i - 1].stringAlarmID;
                        if (s1 == null) { s1 = ""; }
                        Global.sqlCommand.Parameters.AddWithValue("@AlarmID", s1);
                        string s2 = sqlAlarm[i - 1].stringAlarmMsg;
                        if (s2 == null) { s2 = ""; }
                        Global.sqlCommand.Parameters.AddWithValue("@AlarmMsg", s2);
                        string s3 = sqlAlarm[i - 1].stringAlmSecondaryID;
                        if (s3 == null) { s3 = ""; }
                        Global.sqlCommand.Parameters.AddWithValue("@AlmSecondaryID", s3);
                        string s4 = sqlHistory[i - 1].stringProgramName;
                        if (s4 == null) { s4 = ""; }
                        Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s4);
                        Global.sqlCommand.Parameters.AddWithValue("@Blklabel", sqlHistory[i - 1].intBlklabel);
                        Global.sqlCommand.Parameters.AddWithValue("@T_Number", sqlHistory[i - 1].intT_number);
                        Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i - 1].stringTime); ;

                        Global.connection1.Open();
                        Global.sqlCommand.ExecuteNonQuery();
                        Global.connection1.Close();
                    }


                }

            }

            //for (int i = 1; i <= 8; i++) //operator message
            for (int i = 1; i <= 1; i++) //operator message
            {
                if ((OPmsgstate[i - 1] != -1) && (OPmsgstate[i - 1] != 0))
                {
                    if (OPmsgstateLast[i - 1] != -1)
                    {
                        Global.sqlCommand.Parameters.Clear();
                        Global.sqlCommand.CommandText = "insert into [Alarm] (MachineID,AlarmID,AlarmMsg,AlmSecondaryID,[Program Name],[Blk label],T_number,Time) "
                                                                 + "values(@MachineID,@AlarmID,@AlarmMsg,@AlmSecondaryID,@ProgramName,@Blklabel,@T_Number,@Time)";
                        Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);
                        string s1 = sqlOPmsg[i - 1].stringAlarmID;
                        if (s1 == null) { s1 = ""; }
                        Global.sqlCommand.Parameters.AddWithValue("@AlarmID", s1);
                        string s2 = sqlOPmsg[i - 1].stringAlarmMsg;
                        if (s2 == null) { s2 = ""; }
                        Global.sqlCommand.Parameters.AddWithValue("@AlarmMsg", s2);
                        string s3 = sqlOPmsg[i - 1].stringAlmSecondaryID;
                        if (s3 == null) { s3 = ""; }
                        Global.sqlCommand.Parameters.AddWithValue("@AlmSecondaryID", s3);
                        string s4 = sqlHistory[i - 1].stringProgramName;
                        if (s4 == null) { s4 = ""; }
                        Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s4);
                        Global.sqlCommand.Parameters.AddWithValue("@Blklabel", sqlHistory[i - 1].intBlklabel);
                        Global.sqlCommand.Parameters.AddWithValue("@T_Number", sqlHistory[i - 1].intT_number);
                        Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i - 1].stringTime); ;

                        Global.connection1.Open();
                        Global.sqlCommand.ExecuteNonQuery();
                        Global.connection1.Close();
                    }

                }

            }



            for (int i = 0; i < 8; i++)
            {
                sqlHistoryLast[i] = sqlHistory[i];
                myStaffIDLast[i] = myStaffID[i];
            }

            sw_total.Stop();
            textBox2.Text = strDisplay[0] + myretstring[0] + "\r\n{time}\r\n" + sw_total.ElapsedMilliseconds.ToString();
            textBox3.Text = strDisplay[1] + myretstring[1];
            textBox5.Text = strDisplay[2] + myretstring[2];
            textBox7.Text = strDisplay[3] + myretstring[3];
            textBox9.Text = strDisplay[4] + myretstring[4];
            textBox11.Text = strDisplay[5] + myretstring[5];
            textBox13.Text = strDisplay[6] + myretstring[6];
            textBox15.Text = strDisplay[7] + myretstring[7];
        }

        private void RadForm1_Load(object sender, EventArgs e)
        {
            // TODO: 這行程式碼會將資料載入 'kafoDataSet.Alarm' 資料表。您可以視需要進行移動或移除。
            //this.alarmTableAdapter.Fill(this.kafoDataSet.Alarm);
            //// TODO: 這行程式碼會將資料載入 'kafoDataSet.Alarm' 資料表。您可以視需要進行移動或移除。
            //this.alarmTableAdapter.Fill(this.kafoDataSet.Alarm);
            //// TODO: 這行程式碼會將資料載入 'kafoDataSet1.Alarm' 資料表。您可以視需要進行移動或移除。

        }

        private void radButton2_Click(object sender, EventArgs e)
        {
            RadForm2 radForm2 = new RadForm2();
            radForm2.ShowDialog();

        }


        private void charttest()
        {
            ////DateTime dateTime = new DateTime();
            ////chart1
            //chart1.Series.Clear();
            //Series s1 = chart1.Series.Add("s1");
            //s1.ChartType = SeriesChartType.RangeBar;
            ////Series s2 = chart1.Series.Add("s2");
            ////s2.ChartType = SeriesChartType.RangeBar;

            //Axis ax1 = chart1.ChartAreas[0].AxisX;
            //Axis ay1 = chart1.ChartAreas[0].AxisY;

            //ax1.Minimum = 0.5;  // we have only one slot
            //ax1.Maximum = 1.5;  // the bar is centered on its value (1)
            //ay1.Minimum = 0;
            //ay1.Maximum = 100;

            //int pt11 = s1.Points.AddXY(1, 100, 0);
            //int pt12 = s1.Points.AddXY(1, 80, 0);
            //int pt13 = s1.Points.AddXY(1, 60, 50);
            //int pt14 = s1.Points.AddXY(1, 93, 97);
            ////int pt22 = s1.Points.AddXY(1, 85, 75);
            ////int pt23 = s1.Points.AddXY(1, 55, 45);

            //s1.Points[pt11].Color = Color.Gray;
            //s1.Points[pt12].Color = Color.Green;
            //s1.Points[pt13].Color = Color.Red;
            //s1.Points[pt14].Color = Color.Yellow;
            ////s1.Points[pt22].Color = Color.DarkSeaGreen;
            ////s1.Points[pt23].Color = Color.DeepPink;



            ////chart2
            //chart2.Series.Clear();
            //Series s2 = chart2.Series.Add("s2");
            //s2.ChartType = SeriesChartType.RangeBar;

            //Axis ax2 = chart2.ChartAreas[0].AxisX;
            //Axis ay2 = chart2.ChartAreas[0].AxisY;

            //ax2.Minimum = 0.5;  // we have only one slot
            //ax2.Maximum = 1.5;  // the bar is centered on its value (1)
            //ay2.Minimum = 0;
            //ay2.Maximum = 100;

            //int pt21 = s2.Points.AddXY(1, 100, 0);
            //int pt22 = s2.Points.AddXY(1, 80, 0);
            //int pt23 = s2.Points.AddXY(1, 60, 50);
            //int pt24 = s2.Points.AddXY(1, 93, 97);

            //s2.Points[pt21].Color = Color.Gray;
            //s2.Points[pt22].Color = Color.Green;
            //s2.Points[pt23].Color = Color.Red;
            //s2.Points[pt24].Color = Color.Yellow;

            ////chart3
            //chart3.Series.Clear();
            //Series s3 = chart3.Series.Add("s3");
            //s3.ChartType = SeriesChartType.RangeBar;

            //Axis ax3 = chart3.ChartAreas[0].AxisX;
            //Axis ay3 = chart3.ChartAreas[0].AxisY;

            //ax3.Minimum = 0.5;  // we have only one slot
            //ax3.Maximum = 1.5;  // the bar is centered on its value (1)
            //ay3.Minimum = 0;
            //ay3.Maximum = 100;

            //int pt31 = s3.Points.AddXY(1, 100, 0);
            //int pt32 = s3.Points.AddXY(1, 80, 0);
            //int pt33 = s3.Points.AddXY(1, 60, 50);
            //int pt34 = s3.Points.AddXY(1, 93, 97);

            //s3.Points[pt31].Color = Color.Gray;
            //s3.Points[pt32].Color = Color.Green;
            //s3.Points[pt33].Color = Color.Red;
            //s3.Points[pt34].Color = Color.Yellow;


            //chart4
            chart4.Series.Clear();
            Series s4 = chart4.Series.Add("s4");
            s4.ChartType = SeriesChartType.RangeBar;
            s4.YValueType = ChartValueType.DateTime;

            Axis ax4 = chart4.ChartAreas[0].AxisX;
            Axis ay4 = chart4.ChartAreas[0].AxisY;

            ay4.LabelStyle.Format = "yyyy-MM-dd\nHH:mm:ss";
            ax4.Minimum = 0.8;  // we have only one slot
            ax4.Maximum = 1.2;  // the bar is centered on its value (1)
            ay4.Minimum = radDateTimePicker1.Value.Date.ToOADate();
            ay4.Maximum = radDateTimePicker2.Value.Date.AddDays(1).ToOADate();

            int pt41 = s4.Points.AddXY(1, ay4.Minimum, ay4.Maximum);
            s4.Points[pt41].Color = Color.Gray;
            int pt42 = s4.Points.AddXY(1, radDateTimePicker1.Value.Date.AddHours(2).ToOADate(), radDateTimePicker1.Value.Date.AddHours(1).ToOADate());
            s4.Points[pt42].Color = Color.Green;
            int pt43 = s4.Points.AddXY(1, radDateTimePicker1.Value.Date.AddHours(3).ToOADate(), radDateTimePicker1.Value.Date.AddHours(5).ToOADate());
            s4.Points[pt43].Color = Color.Red;
            int pt44 = s4.Points.AddXY(1, radDateTimePicker1.Value.Date.AddHours(7).ToOADate(), radDateTimePicker1.Value.Date.AddHours(10).ToOADate());
            s4.Points[pt44].Color = Color.Yellow;

        }

        private void allmachineGYRWLight(int machineno, int statusG, int statusY, int statusR, int statusW)    //0: off   1:on    2: don't change
        {
            switch (machineno)
            {
                case 1:
                    machine1GYRWLight(statusG, statusY, statusR, statusW);
                    break;
                case 2:
                    machine2GYRWLight(statusG, statusY, statusR, statusW);
                    break;
                case 3:
                    machine3GYRWLight(statusG, statusY, statusR, statusW);
                    break;
                case 4:
                    machine4GYRWLight(statusG, statusY, statusR, statusW);
                    break;
                case 5:
                    machine5GYRWLight(statusG, statusY, statusR, statusW);
                    break;
                case 6:
                    machine6GYRWLight(statusG, statusY, statusR, statusW);
                    break;
                case 7:
                    machine7GYRWLight(statusG, statusY, statusR, statusW);
                    break;
                case 8:
                    machine8GYRWLight(statusG, statusY, statusR, statusW);
                    break;
                default:
                    break;
            }
        }

        private void machine1GYRWLight(int statusG, int statusY, int statusR, int statusW)    //0: off   1:on    2: don't change
        {
            if (statusG == 1) pictureBox26.Image = newImageGreen;
            else if (statusG == 0) pictureBox26.Image = newImageBlack;

            if (statusY == 1) pictureBox27.Image = newImageYellow;
            else if (statusY == 0) pictureBox27.Image = newImageBlack;

            if (statusR == 1) pictureBox28.Image = newImageRed;
            else if (statusR == 0) pictureBox28.Image = newImageBlack;

            if (statusW == 1) pictureBox29.Image = newImageWhite;
            else if (statusW == 0) pictureBox29.Image = newImageBlack;
        }

        private void machine2GYRWLight(int statusG, int statusY, int statusR, int statusW)    //0: off   1:on    2: don't change
        {
            if (statusG == 1) pictureBox19.Image = newImageGreen;
            else if (statusG == 0) pictureBox19.Image = newImageBlack;

            if (statusY == 1) pictureBox18.Image = newImageYellow;
            else if (statusY == 0) pictureBox18.Image = newImageBlack;

            if (statusR == 1) pictureBox16.Image = newImageRed;
            else if (statusR == 0) pictureBox16.Image = newImageBlack;

            if (statusW == 1) pictureBox15.Image = newImageWhite;
            else if (statusW == 0) pictureBox15.Image = newImageBlack;
        }

        private void machine3GYRWLight(int statusG, int statusY, int statusR, int statusW)    //0: off   1:on    2: don't change
        {
            if (statusG == 1) pictureBox35.Image = newImageGreen;
            else if (statusG == 0) pictureBox35.Image = newImageBlack;

            if (statusY == 1) pictureBox34.Image = newImageYellow;
            else if (statusY == 0) pictureBox34.Image = newImageBlack;

            if (statusR == 1) pictureBox32.Image = newImageRed;
            else if (statusR == 0) pictureBox32.Image = newImageBlack;

            if (statusW == 1) pictureBox31.Image = newImageWhite;
            else if (statusW == 0) pictureBox31.Image = newImageBlack;
        }

        private void machine4GYRWLight(int statusG, int statusY, int statusR, int statusW)    //0: off   1:on    2: don't change
        {
            if (statusG == 1) pictureBox41.Image = newImageGreen;
            else if (statusG == 0) pictureBox41.Image = newImageBlack;

            if (statusY == 1) pictureBox40.Image = newImageYellow;
            else if (statusY == 0) pictureBox40.Image = newImageBlack;

            if (statusR == 1) pictureBox38.Image = newImageRed;
            else if (statusR == 0) pictureBox38.Image = newImageBlack;

            if (statusW == 1) pictureBox37.Image = newImageWhite;
            else if (statusW == 0) pictureBox37.Image = newImageBlack;
        }

        private void radPageView1_PageIndexChanged(object sender, RadPageViewIndexChangedEventArgs e)
        {
            //radPageView1.SelectedPage;
        }

        private void machine5GYRWLight(int statusG, int statusY, int statusR, int statusW)    //0: off   1:on    2: don't change
        {
            if (statusG == 1) pictureBox13.Image = newImageGreen;
            else if (statusG == 0) pictureBox13.Image = newImageBlack;

            if (statusY == 1) pictureBox12.Image = newImageYellow;
            else if (statusY == 0) pictureBox12.Image = newImageBlack;

            if (statusR == 1) pictureBox10.Image = newImageRed;
            else if (statusR == 0) pictureBox10.Image = newImageBlack;

            if (statusW == 1) pictureBox9.Image = newImageWhite;
            else if (statusW == 0) pictureBox9.Image = newImageBlack;
        }

        private void label24_Click(object sender, EventArgs e)
        {

        }

        private void radButton18_Click(object sender, EventArgs e)
        {
            Global.sqlCommand.Parameters.Clear();
            Global.sqlCommand.CommandText = "SELECT * FROM [Staff] WHERE Account=@Account AND Password=@Password";
            Global.sqlCommand.Parameters.AddWithValue("@Account", radTextBox5.Text.Trim());
            Global.sqlCommand.Parameters.AddWithValue("@Password", radTextBox4.Text.Trim());

            Global.connection1.Open();
            SqlDataReader dataReader = Global.sqlCommand.ExecuteReader();

            if (dataReader.Read())
            {
                Global.intStaffID = Convert.ToInt32(dataReader["StaffID"]);    //read from Staff sqltable
                Global.strName = dataReader["Name"].ToString();
                Global.strPosition = dataReader["Position"].ToString();
                Global.boolAuthority_1 = Convert.ToBoolean(dataReader["Authority_1"]);
                Global.boolAuthority_2 = Convert.ToBoolean(dataReader["Authority_2"]);
                Global.boolAuthority_3 = Convert.ToBoolean(dataReader["Authority_3"]);
                Global.boolAuthority_4 = Convert.ToBoolean(dataReader["Authority_4"]);
                Global.boolAuthority_5 = Convert.ToBoolean(dataReader["Authority_5"]);
                Global.boolAuthority_6 = Convert.ToBoolean(dataReader["Authority_6"]);
                Global.boolAuthority_7 = Convert.ToBoolean(dataReader["Authority_7"]);
                Global.boolAuthority_8 = Convert.ToBoolean(dataReader["Authority_8"]);
                Global.boolAuthority_9 = Convert.ToBoolean(dataReader["Authority_9"]);
                Global.boolAuthority_10 = Convert.ToBoolean(dataReader["Authority_10"]);
                Global.boolAuthority_11 = Convert.ToBoolean(dataReader["Authority_11"]);
                Global.boolAuthority_12 = Convert.ToBoolean(dataReader["Authority_12"]);
                Global.boolAuthority_13 = Convert.ToBoolean(dataReader["Authority_13"]);
                Global.boolAuthority_14 = Convert.ToBoolean(dataReader["Authority_14"]);
                Global.boolAuthority_15 = Convert.ToBoolean(dataReader["Authority_15"]);
                Global.boolAuthority_16 = Convert.ToBoolean(dataReader["Authority_16"]);
                Global.boolAuthority_17 = Convert.ToBoolean(dataReader["Authority_17"]);
                Global.boolAuthority_18 = Convert.ToBoolean(dataReader["Authority_18"]);
                Global.boolAuthority_19 = Convert.ToBoolean(dataReader["Authority_19"]);
                Global.boolAuthority_20 = Convert.ToBoolean(dataReader["Authority_20"]);
                Global.strAccount = dataReader["Account"].ToString();
                Global.strPassword = dataReader["Password"].ToString();

                AuthorityUpdate();

                sqlHistory[0].intStaffID = Global.intStaffID;

                label24.Text = "Hello , " + Global.strName + " !";
                radPageViewPage14.Image = Image.FromFile($"{strUserPhotoFilePath}{Global.strName}.bmp");
                radPageViewPage14.Text = Global.strName;
                pictureBox2.Image = Image.FromFile($"{strUserPhotoFilePath}{Global.strName}.bmp");
                radTextBox5.Clear();
                radTextBox4.Clear();

            }
            else
            {
                label24.Text = "!!! Account/Password doesn't exist. !!!";
            }
            dataReader.Close();

            Global.connection1.Close();

            //radPageViewPage14.   //.Show(); //.ResetText();//  Update();  上面抬頭不會更新

        }

        private void label24_Click_1(object sender, EventArgs e)
        {

        }

        private void radButton17_Click(object sender, EventArgs e)
        {
            label24.Text = "";
            radTextBox5.Clear();
            radTextBox4.Clear();
        }

        private void radButton2_Click_1(object sender, EventArgs e)
        {
            Global.intStaffID = 0;
            Global.strName = null;
            Global.strPosition = null;
            Global.boolAuthority_1 = false;
            Global.boolAuthority_2 = false;
            Global.boolAuthority_3 = false;
            Global.boolAuthority_4 = false;
            Global.boolAuthority_5 = false;
            Global.boolAuthority_6 = false;
            Global.boolAuthority_7 = false;
            Global.boolAuthority_8 = false;
            Global.boolAuthority_9 = false;
            Global.boolAuthority_10 = false;
            Global.boolAuthority_11 = false;
            Global.boolAuthority_12 = false;
            Global.boolAuthority_13 = false;
            Global.boolAuthority_14 = false;
            Global.boolAuthority_15 = false;
            Global.boolAuthority_16 = false;
            Global.boolAuthority_17 = false;
            Global.boolAuthority_18 = false;
            Global.boolAuthority_19 = false;
            Global.boolAuthority_20 = false;
            Global.strAccount = null;
            Global.strPassword = null;

            AuthorityUpdate();

            sqlHistory[0].intStaffID = Global.intStaffID;

            label24.Text = "";
            radTextBox5.Clear();
            radTextBox4.Clear();
            radPageViewPage14.Image = Image.FromFile($"{strUserPhotoFilePath}Null.bmp");
            radPageViewPage14.Text = Global.strName;
            pictureBox2.Image = Image.FromFile($"{strUserPhotoFilePath}Null.bmp");


        }

        private void machine6GYRWLight(int statusG, int statusY, int statusR, int statusW)    //0: off   1:on    2: don't change
        {
            if (statusG == 1) pictureBox47.Image = newImageGreen;
            else if (statusG == 0) pictureBox47.Image = newImageBlack;

            if (statusY == 1) pictureBox46.Image = newImageYellow;
            else if (statusY == 0) pictureBox46.Image = newImageBlack;

            if (statusR == 1) pictureBox44.Image = newImageRed;
            else if (statusR == 0) pictureBox44.Image = newImageBlack;

            if (statusW == 1) pictureBox43.Image = newImageWhite;
            else if (statusW == 0) pictureBox43.Image = newImageBlack;
        }

        private void machine7GYRWLight(int statusG, int statusY, int statusR, int statusW)    //0: off   1:on    2: don't change
        {
            if (statusG == 1) pictureBox53.Image = newImageGreen;
            else if (statusG == 0) pictureBox53.Image = newImageBlack;

            if (statusY == 1) pictureBox52.Image = newImageYellow;
            else if (statusY == 0) pictureBox52.Image = newImageBlack;

            if (statusR == 1) pictureBox50.Image = newImageRed;
            else if (statusR == 0) pictureBox50.Image = newImageBlack;

            if (statusW == 1) pictureBox49.Image = newImageWhite;
            else if (statusW == 0) pictureBox49.Image = newImageBlack;
        }

        private void radPageViewPage2_Enter(object sender, EventArgs e)
        {
            int i = 0;

            i = 1;
            i++;
        }

        private void radPageViewPage2_Click(object sender, EventArgs e)
        {
            int i = 0;

            i = 1;
            i++;
        }

        private void radLabel5_Click(object sender, EventArgs e)
        {

        }

        private void radGroupBox2_Click(object sender, EventArgs e)
        {

        }

        private void radButton19_Click(object sender, EventArgs e)
        {
            // add the timepicker
            DateTime dateTimeHMSStart = (DateTime)radTimePicker1.Value;
            DateTime dateTimeHMSEnd = (DateTime)radTimePicker2.Value;
            TimeSpan timeSpanStart = new TimeSpan(dateTimeHMSStart.Hour, dateTimeHMSStart.Minute, 0);
            TimeSpan timeSpanEnd = new TimeSpan(dateTimeHMSEnd.Hour, dateTimeHMSEnd.Minute, 0);
            TimeSpan timeSpanRest = (TimeSpan)radTimeSpanPicker1.Value;



            DateTime dateTimeStart = new DateTime();
            DateTime dateTimeEnd = new DateTime();

            if (radRadioButton9.IsChecked == true)
            {
                dateTimeStart = radDateTimePicker1.Value.Date;
                dateTimeEnd = radDateTimePicker2.Value.Date.AddDays(1);
            }
            if (radRadioButton10.IsChecked == true)
            {
                dateTimeStart = DateTime.Now.Date;
                dateTimeEnd = DateTime.Now.Date.AddDays(1);
            }
            string sqlFormattedDateTimeStart = dateTimeStart.ToString("yyyy-MM-dd HH:mm:ss.fff");
            string sqlFormattedDateTimeEnd = dateTimeEnd.ToString("yyyy-MM-dd HH:mm:ss.fff");


            List<int> Items = new List<int> { };
            if (radRadioButton2.IsChecked == true)
            {
                foreach (RadCheckedListDataItem item in this.radCheckedDropDownList1.CheckedItems)
                {
                    Items.Add(this.radCheckedDropDownList1.Items.IndexOf(item));
                }
            }
            if (radRadioButton1.IsChecked == true)
            {
                Items.Add(this.radDropDownList2.SelectedIndex);
            }


            chart4.Series.Clear();
            Series[] series = new Series[5];
            Axis[] ax = new Axis[5];
            Axis[] ay = new Axis[5];
            for (int i = 0; i < 5; i++)
            {
                series[i] = chart4.Series.Add(("s" + i.ToString()));
                chart4.Series[("s" + i.ToString())].ChartArea = "ChartArea" + (i + 1).ToString();
                series[i].ChartType = SeriesChartType.RangeBar;
                series[i].YValueType = ChartValueType.DateTime;
                ax[i] = chart4.ChartAreas[i].AxisX;
                ay[i] = chart4.ChartAreas[i].AxisY;
                ay[i].LabelStyle.Format = "yyyy-MM-dd\nHH:mm:ss";
                ax[i].Minimum = 0.8;  // we have only one slot
                ax[i].Maximum = 1.2;  // the bar is centered on its value (1)
                ay[i].Minimum = dateTimeStart.ToOADate();
                ay[i].Maximum = dateTimeEnd.ToOADate();
                //ax[i].Title = chart4.Titles.
                //ax[i].TextOrientation = TextOrientation.Horizontal;
                //ay[i].Title = "b"; 
            }

            int count = 0;
            foreach (int machineno in Items)
            {
                if (count < 5)
                {
                    string seriesname = "M. " + machineno.ToString();
                    //ax[count].Title = seriesname;
                    //ax[count].TextOrientation = TextOrientation.Horizontal;
                    switch (count)
                    {
                        case 0:
                            radLabel48.Text = seriesname;
                            break;
                        case 1:
                            radLabel49.Text = seriesname;
                            break;
                        case 2:
                            radLabel50.Text = seriesname;
                            break;
                        case 3:
                            radLabel51.Text = seriesname;
                            break;
                        case 4:
                            radLabel52.Text = seriesname;
                            break;
                    }

                    DataSet dataSet = new DataSet();
                    DataTable dataTable = new DataTable();
                    SqlDataAdapter sqlDataAdapter = new SqlDataAdapter();

                    //SqlCommand sqlCommand = new SqlCommand("WITH CTE AS(SELECT * FROM [History] where MachineID = @MachineID AND Time BETWEEN @DateTimeStart AND @DateTimeEnd) " +
                    //                                       "SELECT * FROM (SELECT * FROM(SELECT TOP(1) * FROM CTE ORDER BY HistoryID ASC) AS U " +
                    //                                                     "UNION " +
                    //                                                     "SELECT HistoryID, MachineID, StaffID, Time, State, SpindleLoading, SpindleSpeed, Feed, T_number,[Program Name],[Blk label],[Parts count],[Parts total],[Parts required] FROM (SELECT *, (CASE WHEN State = (LAG(State, 1, 0) OVER(ORDER BY HistoryID)) THEN 0 ELSE 1 END) AS T FROM CTE) AS S WHERE T = 1 " +
                    //                                                     "UNION " +
                    //                                                     "SELECT * FROM (SELECT TOP (1) * FROM CTE ORDER BY HistoryID DESC) AS V) AS W", Global.connection1);

                    SqlCommand sqlCommand = new SqlCommand("WITH CTE AS(SELECT * FROM [History_Changed] where MachineID = @MachineID AND Time BETWEEN @DateTimeStart AND @DateTimeEnd) " +
                                                           "SELECT * FROM (SELECT * FROM(SELECT TOP(1) * FROM CTE ORDER BY HistoryID ASC) AS U " +
                                                                         "UNION " +
                                                                         "SELECT HistoryID, MachineID, StaffID, Time, State, [Program Name],[Parts count],[Parts total],[Parts required],ChangedReason FROM (SELECT *, (CASE WHEN State = (LAG(State, 1, 0) OVER(ORDER BY HistoryID)) THEN 0 ELSE 1 END) AS T FROM CTE) AS S WHERE T = 1 " +
                                                                         "UNION " +
                                                                         "SELECT * FROM (SELECT TOP (1) * FROM CTE ORDER BY HistoryID DESC) AS V) AS W", Global.connection1);

                    sqlDataAdapter.SelectCommand = sqlCommand;
                    sqlCommand.Parameters.Clear();
                    sqlCommand.Parameters.AddWithValue("@MachineID", machineno + 1);
                    sqlCommand.Parameters.AddWithValue("@DateTimeStart", sqlFormattedDateTimeStart);
                    sqlCommand.Parameters.AddWithValue("@DateTimeEnd", sqlFormattedDateTimeEnd);
                    sqlDataAdapter.Fill(dataSet, "History_Changed");
                    dataTable = dataSet.Tables["History_Changed"];


                    //test start
                    //string strMachineselected = "";
                    //strMachineselected = "(MachineID = 1 OR MachineID = 2)";
                    Global.sqlCommand.Parameters.Clear();
                    //Global.sqlCommand.CommandText = "WITH CTE AS(SELECT * FROM [History] where MachineID = @MachineID AND Time BETWEEN @DateTimeStart AND @DateTimeEnd) " +
                    //                                       "SELECT * FROM (SELECT * FROM(SELECT TOP(1) * FROM CTE ORDER BY HistoryID ASC) AS U " +
                    //                                                     "UNION " +
                    //                                                     "SELECT HistoryID, MachineID, StaffID, Time, State, SpindleLoading, SpindleSpeed, Feed, T_number,[Program Name],[Blk label],[Parts count],[Parts total],[Parts required] FROM (SELECT *, (CASE WHEN State = (LAG(State, 1, 0) OVER(ORDER BY HistoryID)) THEN 0 ELSE 1 END) AS T FROM CTE) AS S WHERE T = 1 " +
                    //                                                     "UNION " +
                    //                                                     "SELECT * FROM (SELECT TOP (1) * FROM CTE ORDER BY HistoryID DESC) AS V) AS W";
                    Global.sqlCommand.CommandText = "WITH CTE AS(SELECT * FROM [History_Changed] where MachineID = @MachineID AND Time BETWEEN @DateTimeStart AND @DateTimeEnd) " +
                                                           "SELECT * FROM (SELECT * FROM(SELECT TOP(1) * FROM CTE ORDER BY HistoryID ASC) AS U " +
                                                                         "UNION " +
                                                                         "SELECT HistoryID, MachineID, StaffID, Time, State,[Program Name],[Parts count],[Parts total],[Parts required],ChangedReason FROM (SELECT *, (CASE WHEN State = (LAG(State, 1, 0) OVER(ORDER BY HistoryID)) THEN 0 ELSE 1 END) AS T FROM CTE) AS S WHERE T = 1 " +
                                                                         "UNION " +
                                                                         "SELECT * FROM (SELECT TOP (1) * FROM CTE ORDER BY HistoryID DESC) AS V) AS W";


                    Global.sqlCommand.Parameters.AddWithValue("@MachineID", machineno + 1);
                    //Global.sqlCommand.Parameters.AddWithValue("@MachineIDstr", strMachineselected);
                    Global.sqlCommand.Parameters.AddWithValue("@DateTimeStart", sqlFormattedDateTimeStart);
                    Global.sqlCommand.Parameters.AddWithValue("@DateTimeEnd", sqlFormattedDateTimeEnd);
                    //Global.sqlCommand.CommandText = "WITH CTE " +
                    //                            "AS( " +
                    //                               "SELECT * " +
                    //                               "FROM [History] " +
                    //                               "WHERE MachineID = @MachineID " +
                    //                              ") " +
                    //                            "SELECT * FROM(SELECT TOP (1) * FROM CTE ORDER BY HistoryID DESC) AS U";
                    //Global.sqlCommand.Parameters.AddWithValue("@MachineID", 1);
                    Global.connection1.Open();
                    SqlDataReader dataReader = Global.sqlCommand.ExecuteReader();
                    radGridView2.MasterTemplate.LoadFrom(dataReader);
                    dataReader.Close();
                    Global.connection1.Close();
                    radGridView2.EnableAlternatingRowColor = true;
                    radGridView2.AutoSizeColumnsMode = GridViewAutoSizeColumnsMode.Fill;
                    //radGridView2.AutoSize = true;
                    
                    //radGridView2.Columns["HistoryID"].IsVisible = false;
                    //radGridView2.Columns["HistoryID"].Width = 50;
                    radGridView2.Columns["HistoryID"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["HistoryID"].HeaderText = "M.";
                    //radGridView2.Columns["MachineID"].Width = 50;
                    radGridView2.Columns["MachineID"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["MachineID"].HeaderText = "M.";
                    //radGridView2.Columns["StaffID"].Width = 90;
                    radGridView2.Columns["StaffID"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["StaffID"].HeaderText = "Staff ID";
                    //radGridView2.Columns["Time"].Width = 210;
                    radGridView2.Columns["Time"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["Time"].HeaderText = "Time";
                    //radGridView2.Columns["State"].IsVisible = false;
                    //radGridView2.Columns["State"].Width = 50;
                    radGridView2.Columns["State"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["State"].HeaderText = "M.";
                    //radGridView2.Columns["Program Name"].Width = 200;
                    radGridView2.Columns["Program Name"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["Program Name"].HeaderText = "PRG. NAME";
                    //radGridView2.Columns["Parts count"].Width = 450;
                    radGridView2.Columns["Parts count"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["Parts count"].HeaderText = "Parts count";
                    //radGridView2.Columns["Parts total"].Width = 90;
                    radGridView2.Columns["Parts total"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["Parts total"].HeaderText = "Parts total";
                    //radGridView2.Columns["Parts required"].Width = 90;
                    radGridView2.Columns["Parts required"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["Parts required"].HeaderText = "Parts required";
                    //radGridView2.Columns["ChangedReason"].Width = 90;
                    radGridView2.Columns["ChangedReason"].TextAlignment = ContentAlignment.MiddleCenter;
                    //radGridView2.Columns["Parts required"].HeaderText = "Parts required";

                    GridViewTextBoxColumn statetextColumn = new GridViewTextBoxColumn();
                    statetextColumn.HeaderText = "State text";
                    statetextColumn.Name = "State text";
                    radGridView2.Columns.Add(statetextColumn);
                    radGridView2.Columns["State text"].TextAlignment = ContentAlignment.MiddleCenter;
                    radGridView2.Columns.Move(10, 5);
                    for (int i = 0; i < this.radGridView2.Rows.Count; i++)
                    {
                        switch(Convert.ToInt32(radGridView2.Rows[i].Cells["State"].Value))
                        {
                            case 0:
                                radGridView2.Rows[i].Cells["State text"].Value = "Offline";
                                //radGridView2.Rows[i].Cells["State text"].Style.BackColor = Color.Green;
                                break;
                            case 1:
                                radGridView2.Rows[i].Cells["State text"].Value = "Running";
                                break;
                            case 2:
                                radGridView2.Rows[i].Cells["State text"].Value = "Standby";
                                break;
                            case 3:
                                radGridView2.Rows[i].Cells["State text"].Value = "Warning";
                                break;
                            case 100:
                                radGridView2.Rows[i].Cells["State text"].Value = "Deactive";
                                break;
                            case 101:
                                radGridView2.Rows[i].Cells["State text"].Value = "Active";
                                break;
                            default:
                                radGridView2.Rows[i].Cells["State text"].Value = Convert.ToString(radGridView2.Rows[i].Cells["State"].Value);
                                break;
                        }
                    }




                    string strtest = "";

                    for (int i = 0; i < dataTable.Rows.Count; i++)
                    {
                        for (int j = 0; j < dataTable.Columns.Count; j++)
                        {
                            if (j == 0 || j == 1 || j == 3 || j == 4)
                            {

                                strtest += dataTable.Rows[i][j].ToString() + " ";
                            }
                        }
                        strtest += "\n";
                    }

                    radTextBox6.Text = strtest;


                    int k = 0;

                    Double dblTotalTime = 0;
                    Double[] dblStateTime = new Double[5] { 0, 0, 0, 0, 0 };// 0 ~ 3 : state , 4 : others
                    Double[] dblStatePercent = new Double[5] { 0, 0, 0, 0, 0 };

                    dblTotalTime = dateTimeEnd.ToOADate() - dateTimeStart.ToOADate();

                    if (dataTable.Rows.Count == 0)
                    {
                        series[count].Points[series[count].Points.AddXY(1, ay[count].Minimum, ay[count].Maximum)].Color = State2Color(-1);
                        dblStateTime[4] = dblTotalTime;
                        k++;
                    }
                    else if (dataTable.Rows.Count == 1)
                    {
                        series[count].Points[series[count].Points.AddXY(1, ay[count].Minimum, Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate())].Color = State2Color(-1);
                        dblStateTime[4] = Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate() - ay[count].Minimum;
                        if (DateTime.Now < dateTimeEnd)
                        {
                            series[count].Points[series[count].Points.AddXY(1, Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate(), DateTime.Now.ToOADate())].Color = State2Color(Convert.ToInt32(dataTable.Rows[0]["State"]));
                            if (Convert.ToInt32(dataTable.Rows[0]["State"]) >= 0 && Convert.ToInt32(dataTable.Rows[0]["State"]) <= 3)
                            {
                                dblStateTime[Convert.ToInt32(dataTable.Rows[0]["State"])] += DateTime.Now.ToOADate() - Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate();
                            }
                            else
                            {
                                dblStateTime[4] += DateTime.Now.ToOADate() - Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate();
                            }
                            series[count].Points[series[count].Points.AddXY(1, DateTime.Now.ToOADate(), ay[count].Maximum)].Color = State2Color(-1);
                            dblStateTime[4] += ay[count].Maximum - DateTime.Now.ToOADate();
                        }
                        else
                        {
                            series[count].Points[series[count].Points.AddXY(1, Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate(), ay[count].Maximum)].Color = State2Color(Convert.ToInt32(dataTable.Rows[0]["State"]));
                            if (Convert.ToInt32(dataTable.Rows[0]["State"]) >= 0 && Convert.ToInt32(dataTable.Rows[0]["State"]) <= 3)
                            {
                                dblStateTime[Convert.ToInt32(dataTable.Rows[0]["State"])] += ay[count].Maximum - Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate();
                            }
                            else
                            {
                                dblStateTime[4] += ay[count].Maximum - Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate();
                            }
                        }


                        k++;
                    }
                    else if (dataTable.Rows.Count >= 2)
                    {
                        series[count].Points[series[count].Points.AddXY(1, ay[count].Minimum, Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate())].Color = State2Color(-1);
                        dblStateTime[4] = Convert.ToDateTime(dataTable.Rows[0]["Time"]).ToOADate() - ay[count].Minimum;
                        for (int i = 0; i < dataTable.Rows.Count - 1; i++)
                        {
                            series[count].Points[series[count].Points.AddXY(1, Convert.ToDateTime(dataTable.Rows[i]["Time"]).ToOADate(), Convert.ToDateTime(dataTable.Rows[i + 1]["Time"]).ToOADate())].Color = State2Color(Convert.ToInt32(dataTable.Rows[i]["State"]));
                            if (Convert.ToInt32(dataTable.Rows[i]["State"]) >= 0 && Convert.ToInt32(dataTable.Rows[i]["State"]) <= 3)
                            {
                                dblStateTime[Convert.ToInt32(dataTable.Rows[i]["State"])] += Convert.ToDateTime(dataTable.Rows[i + 1]["Time"]).ToOADate() - Convert.ToDateTime(dataTable.Rows[i]["Time"]).ToOADate();
                            }
                            else
                            {
                                dblStateTime[4] += Convert.ToDateTime(dataTable.Rows[i + 1]["Time"]).ToOADate() - Convert.ToDateTime(dataTable.Rows[i]["Time"]).ToOADate();
                            }

                            k = 0;
                        }
                        if (DateTime.Now < dateTimeEnd)
                        {
                            series[count].Points[series[count].Points.AddXY(1, Convert.ToDateTime(dataTable.Rows[dataTable.Rows.Count - 1]["Time"]).ToOADate(), DateTime.Now.ToOADate())].Color = State2Color(Convert.ToInt32(dataTable.Rows[dataTable.Rows.Count - 1]["State"]));
                            if (Convert.ToInt32(dataTable.Rows[dataTable.Rows.Count - 1]["State"]) >= 0 && Convert.ToInt32(dataTable.Rows[dataTable.Rows.Count - 1]["State"]) <= 3)
                            {
                                dblStateTime[Convert.ToInt32(dataTable.Rows[dataTable.Rows.Count - 1]["State"])] += DateTime.Now.ToOADate() - Convert.ToDateTime(dataTable.Rows[dataTable.Rows.Count - 1]["Time"]).ToOADate();
                            }
                            else
                            {
                                dblStateTime[4] += DateTime.Now.ToOADate() - Convert.ToDateTime(dataTable.Rows[dataTable.Rows.Count - 1]["Time"]).ToOADate();
                            }
                            series[count].Points[series[count].Points.AddXY(1, DateTime.Now.ToOADate(), ay[count].Maximum)].Color = State2Color(-1);
                            dblStateTime[4] += ay[count].Maximum - DateTime.Now.ToOADate();
                        }
                        else
                        {
                            series[count].Points[series[count].Points.AddXY(1, Convert.ToDateTime(dataTable.Rows[dataTable.Rows.Count - 1]["Time"]).ToOADate(), ay[count].Maximum)].Color = State2Color(Convert.ToInt32(dataTable.Rows[dataTable.Rows.Count - 1]["State"]));
                            if (Convert.ToInt32(dataTable.Rows[dataTable.Rows.Count - 1]["State"]) >= 0 && Convert.ToInt32(dataTable.Rows[dataTable.Rows.Count - 1]["State"]) <= 3)
                            {
                                dblStateTime[Convert.ToInt32(dataTable.Rows[dataTable.Rows.Count - 1]["State"])] += ay[count].Maximum - Convert.ToDateTime(dataTable.Rows[dataTable.Rows.Count - 1]["Time"]).ToOADate();
                            }
                            else
                            {
                                dblStateTime[4] += ay[count].Maximum - Convert.ToDateTime(dataTable.Rows[dataTable.Rows.Count - 1]["Time"]).ToOADate();
                            }
                        }

                        for (int i = 0; i < 5; i++)
                        {
                            dblStatePercent[i] = dblStateTime[i] * 100 / dblTotalTime;
                        }

                        radLabel14.Text = dblStatePercent[0].ToString("f2") + " %";
                        radLabel15.Text = dblStatePercent[1].ToString("f2") + " %";
                        radLabel16.Text = dblStatePercent[2].ToString("f2") + " %";
                        radLabel17.Text = dblStatePercent[3].ToString("f2") + " %";
                        radLabel18.Text = dblStatePercent[4].ToString("f2") + " %";

                        k++;
                    }


                    int x = machineno;
                    x++;
                    count++;
                }

            }

            for (int i = count; i < 5; i++)
            {
                switch (count)
                {
                    case 0:
                        radLabel48.Text = "";
                        break;
                    case 1:
                        radLabel49.Text = "";
                        break;
                    case 2:
                        radLabel50.Text = "";
                        break;
                    case 3:
                        radLabel51.Text = "";
                        break;
                    case 4:
                        radLabel52.Text = "";
                        break;
                }
                series[i].Points[series[i].Points.AddXY(1, ay[i].Minimum, ay[i].Maximum)].Color = State2Color(-1);
                count++;
            }


            if (radRadioButton7.IsChecked == true)
            {
                chart4.Show();
                radGridView2.Hide();
                radLabel14.Show();
                radLabel15.Show();
                radLabel16.Show();
                radLabel17.Show();
                radLabel18.Show();
                radLabel48.Show();
                radLabel49.Show();
                radLabel50.Show();
                radLabel51.Show();
                radLabel52.Show();
            }
            if (radRadioButton8.IsChecked == true)
            {
                chart4.Hide();
                radGridView2.Show();
                radLabel14.Hide();
                radLabel15.Hide();
                radLabel16.Hide();
                radLabel17.Hide();
                radLabel18.Hide();
                radLabel48.Hide();
                radLabel49.Hide();
                radLabel50.Hide();
                radLabel51.Hide();
                radLabel52.Hide();
            }


        }

        private void radPageViewPage2_Paint(object sender, PaintEventArgs e)
        {
            //radDateTimePicker1.Value = DateTime.Now.Date;
            //radDateTimePicker2.Value = DateTime.Now.Date;
        }

        private void init_chart()
        {
            radDateTimePicker1.Value = DateTime.Now.Date;
            radDateTimePicker2.Value = DateTime.Now.Date;

            chart4.Series.Clear();
            Series s4 = chart4.Series.Add("s4");
            s4.ChartType = SeriesChartType.RangeBar;
            s4.YValueType = ChartValueType.DateTime;
            chart4.Series["s4"].ChartArea = "ChartArea1";

            Axis ax4 = chart4.ChartAreas[0].AxisX;
            Axis ay4 = chart4.ChartAreas[0].AxisY;

            ay4.LabelStyle.Format = "yyyy-MM-dd\nHH:mm:ss";
            ax4.Minimum = 0.8;  // we have only one slot
            ax4.Maximum = 1.2;  // the bar is centered on its value (1)
            ay4.Minimum = radDateTimePicker1.Value.Date.ToOADate();
            ay4.Maximum = radDateTimePicker2.Value.Date.AddDays(1).ToOADate();

            s4.Points[s4.Points.AddXY(1, ay4.Minimum, ay4.Maximum)].Color = State2Color(-1);


            Series s5 = chart4.Series.Add("s5");
            s5.ChartType = SeriesChartType.RangeBar;
            s5.YValueType = ChartValueType.DateTime;
            chart4.Series["s5"].ChartArea = "ChartArea2";

            Axis ax5 = chart4.ChartAreas[1].AxisX;
            Axis ay5 = chart4.ChartAreas[1].AxisY;

            ay5.LabelStyle.Format = "yyyy-MM-dd\nHH:mm:ss";
            ax5.Minimum = 0.8;  // we have only one slot
            ax5.Maximum = 1.2;  // the bar is centered on its value (1)
            ay5.Minimum = radDateTimePicker1.Value.Date.ToOADate();
            ay5.Maximum = radDateTimePicker2.Value.Date.AddDays(1).ToOADate();

            s5.Points[s5.Points.AddXY(1, ay5.Minimum, ay5.Maximum)].Color = State2Color(-1);


            Series s6 = chart4.Series.Add("s6");
            s6.ChartType = SeriesChartType.RangeBar;
            s6.YValueType = ChartValueType.DateTime;
            chart4.Series["s6"].ChartArea = "ChartArea3";

            Axis ax6 = chart4.ChartAreas[2].AxisX;
            Axis ay6 = chart4.ChartAreas[2].AxisY;

            ay6.LabelStyle.Format = "yyyy-MM-dd\nHH:mm:ss";
            ax6.Minimum = 0.8;  // we have only one slot
            ax6.Maximum = 1.2;  // the bar is centered on its value (1)
            ay6.Minimum = radDateTimePicker1.Value.Date.ToOADate();
            ay6.Maximum = radDateTimePicker2.Value.Date.AddDays(1).ToOADate();

            s6.Points[s6.Points.AddXY(1, ay6.Minimum, ay6.Maximum)].Color = State2Color(-1);


            Series s7 = chart4.Series.Add("s7");
            s7.ChartType = SeriesChartType.RangeBar;
            s7.YValueType = ChartValueType.DateTime;
            chart4.Series["s7"].ChartArea = "ChartArea4";

            Axis ax7 = chart4.ChartAreas[3].AxisX;
            Axis ay7 = chart4.ChartAreas[3].AxisY;

            ay7.LabelStyle.Format = "yyyy-MM-dd\nHH:mm:ss";
            ax7.Minimum = 0.8;  // we have only one slot
            ax7.Maximum = 1.2;  // the bar is centered on its value (1)
            ay7.Minimum = radDateTimePicker1.Value.Date.ToOADate();
            ay7.Maximum = radDateTimePicker2.Value.Date.AddDays(1).ToOADate();

            s7.Points[s7.Points.AddXY(1, ay7.Minimum, ay7.Maximum)].Color = State2Color(-1);


            Series s8 = chart4.Series.Add("s8");
            s8.ChartType = SeriesChartType.RangeBar;
            s8.YValueType = ChartValueType.DateTime;
            chart4.Series["s8"].ChartArea = "ChartArea5";

            Axis ax8 = chart4.ChartAreas[4].AxisX;
            Axis ay8 = chart4.ChartAreas[4].AxisY;

            ay8.LabelStyle.Format = "yyyy-MM-dd\nHH:mm:ss";
            ax8.Minimum = 0.8;  // we have only one slot
            ax8.Maximum = 1.2;  // the bar is centered on its value (1)
            ay8.Minimum = radDateTimePicker1.Value.Date.ToOADate();
            ay8.Maximum = radDateTimePicker2.Value.Date.AddDays(1).ToOADate();

            s8.Points[s8.Points.AddXY(1, ay8.Minimum, ay8.Maximum)].Color = State2Color(-1);

        }

        private void initPageView3() // Machine Status
        {

        }

        private void initPageView1() // Alarm History
        {

        }

        private void initPageView2() // Statistics
        {

        }

        private void initPageView11() // Setting
        {

        }

        private void machine8GYRWLight(int statusG, int statusY, int statusR, int statusW)    //0: off   1:on    2: don't change
        {
            if (statusG == 1) pictureBox53.Image = newImageGreen;
            else if (statusG == 0) pictureBox53.Image = newImageBlack;

            if (statusY == 1) pictureBox52.Image = newImageYellow;
            else if (statusY == 0) pictureBox52.Image = newImageBlack;

            if (statusR == 1) pictureBox50.Image = newImageRed;
            else if (statusR == 0) pictureBox50.Image = newImageBlack;

            if (statusW == 1) pictureBox49.Image = newImageWhite;
            else if (statusW == 0) pictureBox49.Image = newImageBlack;
        }

        private void machineNoColor(int machineNo, int color)   // machineNo : 1~8 , color : 0(gray) 1(green) 2(yellow) 3(red)
        {
            switch (machineNo)
            {
                case 1://fore:25 bg:24 
                    if (color == 0) pictureBox24.Image = imageMachineNo1Gray;
                    else if (color == 1) pictureBox24.Image = imageMachineNo1Green;
                    else if (color == 2) pictureBox24.Image = imageMachineNo1Yellow;
                    else if (color == 3) pictureBox24.Image = imageMachineNo1Red;
                    break;
                case 2://fore:14 bg:17 
                    if (color == 0) pictureBox17.Image = imageMachineNo2Gray;
                    else if (color == 1) pictureBox17.Image = imageMachineNo2Green;
                    else if (color == 2) pictureBox17.Image = imageMachineNo2Yellow;
                    else if (color == 3) pictureBox17.Image = imageMachineNo2Red;
                    break;
                case 3://fore:30 bg:33 
                    if (color == 0) pictureBox33.Image = imageMachineNo3Gray;
                    else if (color == 1) pictureBox33.Image = imageMachineNo3Green;
                    else if (color == 2) pictureBox33.Image = imageMachineNo3Yellow;
                    else if (color == 3) pictureBox33.Image = imageMachineNo3Red;
                    break;
                case 4://fore:36 bg:39 
                    if (color == 0) pictureBox39.Image = imageMachineNo4Gray;
                    else if (color == 1) pictureBox39.Image = imageMachineNo4Green;
                    else if (color == 2) pictureBox39.Image = imageMachineNo4Yellow;
                    else if (color == 3) pictureBox39.Image = imageMachineNo4Red;
                    break;
                case 5://fore:8  bg:11 
                    if (color == 0) pictureBox11.Image = imageMachineNo5Gray;
                    else if (color == 1) pictureBox11.Image = imageMachineNo5Green;
                    else if (color == 2) pictureBox11.Image = imageMachineNo5Yellow;
                    else if (color == 3) pictureBox11.Image = imageMachineNo5Red;
                    break;
                case 6://fore:42 bg:45 
                    if (color == 0) pictureBox45.Image = imageMachineNo6Gray;
                    else if (color == 1) pictureBox45.Image = imageMachineNo6Green;
                    else if (color == 2) pictureBox45.Image = imageMachineNo6Yellow;
                    else if (color == 3) pictureBox45.Image = imageMachineNo6Red;
                    break;
                case 7://fore:48 bg:51 
                    if (color == 0) pictureBox51.Image = imageMachineNo7Gray;
                    else if (color == 1) pictureBox51.Image = imageMachineNo7Green;
                    else if (color == 2) pictureBox51.Image = imageMachineNo7Yellow;
                    else if (color == 3) pictureBox51.Image = imageMachineNo7Red;
                    break;
                case 8:
                    break;
                default:
                    break;
            }
        }

        private void machineNoFrameBoarderColor(int machineNo, int color)   // machineNo : 1~8 , color : 0(gray) 1(green) 2(yellow) 3(red)
        {
            switch (machineNo)
            {
                case 1://panel 1
                    if (color == 0) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel1.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Gray;
                    else if (color == 1) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel1.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Green;
                    else if (color == 2) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel1.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Yellow;
                    else if (color == 3) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel1.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Red;
                    break;
                case 2://panel 3
                    if (color == 0) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel3.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Gray;
                    else if (color == 1) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel3.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Green;
                    else if (color == 2) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel3.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Yellow;
                    else if (color == 3) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel3.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Red;
                    break;
                case 3:// 4
                    if (color == 0) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel4.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Gray;
                    else if (color == 1) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel4.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Green;
                    else if (color == 2) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel4.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Yellow;
                    else if (color == 3) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel4.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Red;
                    break;
                case 4:// 6
                    if (color == 0) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel6.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Gray;
                    else if (color == 1) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel6.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Green;
                    else if (color == 2) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel6.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Yellow;
                    else if (color == 3) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel6.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Red;
                    break;
                case 5:// 2
                    if (color == 0) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel2.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Gray;
                    else if (color == 1) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel2.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Green;
                    else if (color == 2) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel2.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Yellow;
                    else if (color == 3) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel2.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Red;
                    break;
                case 6:// 7
                    if (color == 0) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel7.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Gray;
                    else if (color == 1) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel7.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Green;
                    else if (color == 2) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel7.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Yellow;
                    else if (color == 3) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel7.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Red;
                    break;
                case 7:// 8
                    if (color == 0) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel8.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Gray;
                    else if (color == 1) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel8.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Green;
                    else if (color == 2) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel8.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Yellow;
                    else if (color == 3) ((Telerik.WinControls.Primitives.BorderPrimitive)(this.radPanel8.GetChildAt(0).GetChildAt(1))).ForeColor = Color.Red;
                    break;
                case 8:
                    break;
                default:
                    break;
            }
        }


        private void machineNoHeight(int machineNo, int level)   // machineNo : 1~8 , level : 0 ~ 100 
        {
            Size size = new Size();
            level = 100 - level;

            switch (machineNo)
            {
                case 1://fore:25 bg:24        
                    size = pictureBox24.Size;
                    size.Height = size.Height * level / 100;
                    pictureBox25.Size = size;
                    break;
                case 2://fore:14 bg:17 
                    size = pictureBox17.Size;
                    size.Height = size.Height * level / 100;
                    pictureBox14.Size = size;
                    break;
                case 3://fore:30 bg:33 
                    size = pictureBox33.Size;
                    size.Height = size.Height * level / 100;
                    pictureBox30.Size = size;
                    break;
                case 4://fore:36 bg:39 
                    size = pictureBox39.Size;
                    size.Height = size.Height * level / 100;
                    pictureBox36.Size = size;
                    break;
                case 5://fore:8  bg:11 
                    size = pictureBox11.Size;
                    size.Height = size.Height * level / 100;
                    pictureBox8.Size = size;
                    break;
                case 6://fore:42 bg:45 
                    size = pictureBox45.Size;
                    size.Height = size.Height * level / 100;
                    pictureBox42.Size = size;
                    break;
                case 7://fore:48 bg:51 
                    size = pictureBox51.Size;
                    size.Height = size.Height * level / 100;
                    pictureBox48.Size = size;
                    break;

                case 8:
                    break;
                default:
                    break;
            }
        }

        private void radPageViewPage1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void radButton8_Click(object sender, EventArgs e)
        {
            //RadPageViewPage radPageViewPage = this.radPageView1.SelectedPage;

            this.radPageView1.SelectedPage = radPageViewPage1;
        }

        private void radPageViewPage3_Paint(object sender, PaintEventArgs e)
        {
            int x = 0;
        }

        private void chart4_Click(object sender, EventArgs e)
        {

        }

        private void radCheckedDropDownList1_CheckAllItemCheckedChanged(object sender, RadCheckedListDataItemEventArgs e)
        {
            int x = 0;
        }

        private void radCheckedDropDownList1_ItemCheckedChanged(object sender, RadCheckedListDataItemEventArgs e)
        {
            //DropDownCheckedItemsCollection c = radCheckedDropDownList1.CheckedItems;
            //List<string> items = new List<string> { };
            //foreach (object i in c)
            //{
            //    items.Add(i.ToString());
            //}
            List<int> Items = new List<int> { };
            foreach (RadCheckedListDataItem item in this.radCheckedDropDownList1.CheckedItems)
            {
                Items.Add(this.radCheckedDropDownList1.Items.IndexOf(item));
            }

            if (radCheckedDropDownList1.CheckedItems.Count == 6)
            {
                e.Item.Checked = false;
            }
            if (radCheckedDropDownList1.CheckedItems.Count == 0 && e.Item.Checked == false)
            {
                e.Item.Checked = true;
            }

            int x = 0;
        }

        //private void radCheckedDropDownList2_ItemCheckedChanged(object sender, RadCheckedListDataItemEventArgs e)
        //{
        //    if (radCheckedDropDownList2.CheckedItems.Count == 2)
        //    {
        //        e.Item.Checked = false;
        //    }
        //}

        //private void radCheckedDropDownList3_ItemCheckedChanged(object sender, RadCheckedListDataItemEventArgs e)
        //{
        //    //string mystring = e.Item.Text;

        //    foreach (RadCheckedListDataItem item in this.radCheckedDropDownList3.Items)
        //    {
        //            if (item.Text == e.Item.Text)
        //                item.Checked = true;
        //            else
        //                item.Checked = false;
        //    }
        //}

        private void radCheckedDropDownList4_ItemCheckedChanged(object sender, RadCheckedListDataItemEventArgs e)
        {
            //DropDownCheckedItemsCollection c = radCheckedDropDownList1.CheckedItems;
            //List<string> items = new List<string> { };
            //foreach (object i in c)
            //{
            //    items.Add(i.ToString());
            //}
            List<int> Items = new List<int> { };
            foreach (RadCheckedListDataItem item in this.radCheckedDropDownList4.CheckedItems)
            {
                Items.Add(this.radCheckedDropDownList4.Items.IndexOf(item));
            }

            if (radCheckedDropDownList4.CheckedItems.Count == 6)
            {
                e.Item.Checked = false;
            }
            if (radCheckedDropDownList4.CheckedItems.Count == 0 && e.Item.Checked == false)
            {
                e.Item.Checked = true;
            }


            int x = 0;
        }

        private void label27_Click(object sender, EventArgs e)
        {

        }

        private void textBox1_Enter(object sender, EventArgs e)
        {

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox1_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                label35.Text = Convert.ToInt32(textBox1.Text).ToString();
            }

        }

        private void textBox4_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                label36.Text = Convert.ToInt32(textBox1.Text).ToString();
            }

        }

        private void textBox6_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                label37.Text = Convert.ToInt32(textBox1.Text).ToString();
            }

        }

        private void textBox8_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                label38.Text = Convert.ToInt32(textBox1.Text).ToString();
            }

        }

        private void textBox10_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                label39.Text = Convert.ToInt32(textBox1.Text).ToString();
            }

        }

        private void textBox12_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                label40.Text = Convert.ToInt32(textBox1.Text).ToString();
            }

        }

        private void textBox14_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                label41.Text = Convert.ToInt32(textBox1.Text).ToString();
            }

        }

        private void textBox16_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                label42.Text = Convert.ToInt32(textBox1.Text).ToString();
            }

        }

        private void radButton24_Click(object sender, EventArgs e)
        {
            string machinestr = "";
            List<int> Items = new List<int> { };
            if (radRadioButton3.IsChecked == true)
            {
                foreach (RadCheckedListDataItem item in this.radCheckedDropDownList4.CheckedItems)
                {
                    Items.Add(this.radCheckedDropDownList4.Items.IndexOf(item));
                }
            }
            if (radRadioButton4.IsChecked == true)
            {
                Items.Add(this.radDropDownList1.SelectedIndex);
            }
            bool Firstone = true;
            foreach (int machineno in Items)
            {
                if (Firstone == false)
                {
                    machinestr += " OR ";
                }
                Firstone = false;
                machinestr += "MachineID = " + (machineno + 1).ToString();
            }


            DateTime dateTimeStart = new DateTime();
            DateTime dateTimeEnd = new DateTime();

            if (radRadioButton6.IsChecked == true)
            {
                dateTimeStart = DateTime.Now.Date;
                dateTimeEnd = radDateTimePicker2.Value.Date.AddDays(1);
            }
            if (radRadioButton5.IsChecked == true)
            {
                dateTimeStart = DateTime.Now.Date.AddDays(-6);
                dateTimeEnd = DateTime.Now.Date.AddDays(1);
            }
            string sqlFormattedDateTimeStart = dateTimeStart.ToString("yyyy-MM-dd HH:mm:ss.fff");
            string sqlFormattedDateTimeEnd = dateTimeEnd.ToString("yyyy-MM-dd HH:mm:ss.fff");

            Global.sqlCommand.Parameters.Clear();
            Global.sqlCommand.CommandText = "WITH CTE AS(SELECT * FROM [Kafo].[dbo].[Alarm] WHERE " + machinestr + " AND TIME BETWEEN @DateTimeStart AND @DateTimeEnd) "
                                            + "SELECT * FROM CTE ORDER BY [Index] DESC ";
            //Global.sqlCommand.Parameters.AddWithValue("@MachineID", machinestr);
            Global.sqlCommand.Parameters.AddWithValue("@DateTimeStart", sqlFormattedDateTimeStart);
            Global.sqlCommand.Parameters.AddWithValue("@DateTimeEnd", sqlFormattedDateTimeEnd);
            Global.connection1.Open();
            SqlDataReader dataReader = Global.sqlCommand.ExecuteReader();
            radGridView5.MasterTemplate.LoadFrom(dataReader);
            dataReader.Close();
            Global.connection1.Close();
            radGridView5.EnableAlternatingRowColor = true;
            radGridView5.AutoSizeColumnsMode = GridViewAutoSizeColumnsMode.Fill;
            radGridView5.Columns["Index"].IsVisible = false;
            radGridView5.Columns["MachineID"].Width = 50;
            radGridView5.Columns["MachineID"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView5.Columns["MachineID"].HeaderText = "M.";
            radGridView5.Columns["AlarmID"].Width = 90;
            radGridView5.Columns["AlarmID"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView5.Columns["AlarmID"].HeaderText = "ALARM ID";
            radGridView5.Columns["AlarmMsg"].Width = 450;
            radGridView5.Columns["AlarmMsg"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView5.Columns["AlarmMsg"].HeaderText = "ALARM MSG";
            radGridView5.Columns["AlmSecondaryID"].Width = 90;
            radGridView5.Columns["AlmSecondaryID"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView5.Columns["AlmSecondaryID"].HeaderText = "ALARM SUB ID";
            radGridView5.Columns["Program Name"].Width = 200;
            radGridView5.Columns["Program Name"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView5.Columns["Program Name"].HeaderText = "PRG. NAME";
            radGridView5.Columns["Blk label"].Width = 70;
            radGridView5.Columns["Blk label"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView5.Columns["Blk label"].HeaderText = "BLK.";
            radGridView5.Columns["T_number"].Width = 70;
            radGridView5.Columns["T_number"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView5.Columns["T_number"].HeaderText = "Tool";
            radGridView5.Columns["Time"].Width = 210;
            radGridView5.Columns["Time"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView5.Columns["Time"].HeaderText = "Time";




            Global.sqlCommand.Parameters.Clear();
            Global.sqlCommand.CommandText = "WITH CTE AS(SELECT * FROM[Kafo].[dbo].[Alarm] WHERE " + machinestr + " AND TIME BETWEEN @DateTimeStart AND @DateTimeEnd) "
                                            + "SELECT TOP (10) AlarmID, COUNT(AlarmID) AS T "
                                            + "FROM[Kafo].[dbo].[Alarm] GROUP BY AlarmID ORDER BY T DESC ";
            //Global.sqlCommand.Parameters.AddWithValue("@MachineID", machinestr);
            Global.sqlCommand.Parameters.AddWithValue("@DateTimeStart", sqlFormattedDateTimeStart);
            Global.sqlCommand.Parameters.AddWithValue("@DateTimeEnd", sqlFormattedDateTimeEnd);
            Global.connection1.Open();
            dataReader = Global.sqlCommand.ExecuteReader();
            radGridView3.MasterTemplate.LoadFrom(dataReader);
            dataReader.Close();
            Global.connection1.Close();
            radGridView3.EnableAlternatingRowColor = true;
            radGridView3.AutoSizeColumnsMode = GridViewAutoSizeColumnsMode.Fill;
            radGridView3.Columns["AlarmID"].Width = 150;
            radGridView3.Columns["AlarmID"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView3.Columns["AlarmID"].HeaderText = "ALARM ID TEXT";
            radGridView3.Columns["T"].Width = 150;
            radGridView3.Columns["T"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView3.Columns["T"].HeaderText = "T TEXT";


            Global.sqlCommand.Parameters.Clear();
            Global.sqlCommand.CommandText = "WITH CTE AS(SELECT * FROM[Kafo].[dbo].[Alarm] WHERE " + machinestr + " AND TIME BETWEEN @DateTimeStart AND @DateTimeEnd) "
                                            + "SELECT TOP (5) AlarmID, COUNT(AlarmID) AS T "
                                            + "FROM[Kafo].[dbo].[Alarm] GROUP BY AlarmID ORDER BY T DESC ";
            //Global.sqlCommand.Parameters.AddWithValue("@MachineID", machinestr);
            Global.sqlCommand.Parameters.AddWithValue("@DateTimeStart", sqlFormattedDateTimeStart);
            Global.sqlCommand.Parameters.AddWithValue("@DateTimeEnd", sqlFormattedDateTimeEnd);
            chart2.Series.Clear();
            chart2.Series.Add("Count");
            Global.connection1.Open();
            dataReader = Global.sqlCommand.ExecuteReader();
            for (int i = 0; i < 5; i++)
            {
                if (dataReader.Read())
                {
                    chart2.Series["Count"].Points.AddXY(dataReader["AlarmID"].ToString(), Convert.ToInt32(dataReader["T"]));
                }
                else
                {
                    chart2.Series["Count"].Points.AddXY("Top" + (i + 1).ToString(), 0);
                }
            }

            dataReader.Close();
            Global.connection1.Close();

        }

        public void test()
        {

        }

        void AuthorityUpdate()
        {
            radPageViewPage14.Enabled = true;
            radPageViewPage7.Enabled = Global.boolAuthority_1; //Category 1
            radPageViewPage3.Enabled = Global.boolAuthority_2;
            radPageViewPage1.Enabled = Global.boolAuthority_3;
            radPageViewPage2.Enabled = Global.boolAuthority_4;
            radPageViewPage11.Enabled = Global.boolAuthority_5;
            radPageViewPage12.Enabled = Global.boolAuthority_6;
            radPageViewPage4.Enabled = Global.boolAuthority_7;
            radPageViewPage10.Enabled = Global.boolAuthority_8;
            radPageViewPage13.Enabled = Global.boolAuthority_9;

            if (radPageViewPage3.Enabled == true)
            {
                radPageViewPage3.Image = imageIconSurveillanceEnable;
            }
            else
            {
                radPageViewPage3.Image = imageIconSurveillanceDisable;
            }

            if (radPageViewPage1.Enabled == true)
            {
                radPageViewPage1.Image = imageIconAlarmEnable;
            }
            else
            {
                radPageViewPage1.Image = imageIconAlarmDisable;
            }

            if (radPageViewPage2.Enabled == true)
            {
                radPageViewPage2.Image = imageIconStatisticsEnable;
            }
            else
            {
                radPageViewPage2.Image = imageIconStatisticsDisable;
            }

            if (radPageViewPage11.Enabled == true)
            {
                radPageViewPage11.Image = imageIconSettingEnable;
            }
            else
            {
                radPageViewPage11.Image = imageIconSettingDisable;
            }


        }

        void LanguageUpdate()
        {
            //Control[] ctrl;
            //ctrl = this.Controls.Find("radButton18", true);

            //if (ctrl.Length != 0)
            //{
            //    ctrl[0].Text = "YY";
            //}


            DataSet dataSet = new DataSet();
            dataSet.ReadXml("xml/XMLMultiLanguage.xml");
            DataTable dataTable = dataSet.Tables["label"];
            int intSuccess = 0, intFail = 0;

            string LanguageType = "中文"; //"english" "中文" "にほんご"

            foreach (DataRow dataRow in dataTable.Rows)
            {
                if (dataRow["vsname"].ToString() == "RadForm1")
                {
                    this.Text = dataRow[LanguageType].ToString();
                    intSuccess++;
                }
                else
                {
                    Control[] controls;
                    controls = this.Controls.Find(dataRow["vsname"].ToString(), true);
                    if (controls.Length != 0)
                    {
                        controls[0].Text = dataRow[LanguageType].ToString();
                        intSuccess++;
                    }
                    else
                    {
                        intFail++;
                    }
                }

            }



            MessageBox.Show("success:" + intSuccess.ToString() + "\n"
                          + "fail:" + intFail.ToString() + "\n"
                          + "language:" + LanguageType, "Title here", MessageBoxButtons.OKCancel);

        }

        void CreatSqlTestTable()
        {
            //Create test sql table 
            DateTime dateTime;
            string strdt;
            int i = 0, intState;  //0~86399
            for (int hr = 0; hr < 3; hr++)
            {
                for (int min = 0; min < 60; min++)
                {
                    for (int sec = 0; sec < 60; sec++)
                    {
                        for (int ms = 1; ms <= 8; ms++)
                        {
                            //Thread.Sleep(10);
                            strdt = "2021-1-14 " + hr.ToString() + ":" + min.ToString() + ":" + sec.ToString() + "." + ms.ToString();
                            dateTime = DateTime.Parse(strdt);

                            if (i >= 0 && i < 1000) intState = 0;
                            else if (i >= 1000 && i < 3000) intState = 1;
                            else if (i >= 3000 && i < 8000) intState = 2;
                            else intState = 3;



                            //string sqlFormattedDate = dateTime.ToString("yyyy-MM-dd HH:mm:ss.fff");
                            Global.sqlCommand.Parameters.Clear();
                            Global.sqlCommand.CommandText = "insert into [test] (MachineID,Time,State) values(@MachineID,@Time,@State)";
                            Global.sqlCommand.Parameters.AddWithValue("@MachineID", ms);
                            Global.sqlCommand.Parameters.AddWithValue("@Time", dateTime);
                            Global.sqlCommand.Parameters.AddWithValue("@State", intState);

                            Global.connection1.Open();
                            Global.sqlCommand.ExecuteNonQuery();
                            Global.connection1.Close();

                            i++;
                        }
                    }
                }
            }

        }

        void DeleteAndInsertOneIntoSqlHistoryRealTime()
        {
            //History_RealTime : delete History_RealTime
            Global.sqlCommand.CommandText = "DELETE FROM [History_RealTime]";
            Global.connection1.Open();
            Global.sqlCommand.ExecuteNonQuery();
            Global.connection1.Close();

            //History_RealTime : INSERT 1 DEFAULT ROW FOR EACH MACHINE into 
            DateTime myDateTime = DateTime.Now;
            string sqlFormattedDate = myDateTime.ToString("yyyy-MM-dd HH:mm:ss.fff");
            Global.sqlCommand.CommandText = "INSERT INTO [History_RealTime] (MachineID,Time) VALUES(1,'" + sqlFormattedDate + "')," +
                                                                                                  "(2,'" + sqlFormattedDate + "')," +
                                                                                                  "(3,'" + sqlFormattedDate + "')," +
                                                                                                  "(4,'" + sqlFormattedDate + "')," +
                                                                                                  "(5,'" + sqlFormattedDate + "')," +
                                                                                                  "(6,'" + sqlFormattedDate + "')," +
                                                                                                  "(7,'" + sqlFormattedDate + "')," +
                                                                                                  "(8,'" + sqlFormattedDate + "')," +
                                                                                                  "(1000,'" + sqlFormattedDate + "')"; // for the recording of table create time
            Global.connection1.Open();
            Global.sqlCommand.ExecuteNonQuery();
            Global.connection1.Close();


        }

        void CheckLastAndInsertRowsForTurnOnPCintoSqlTest()
        {
            //for (int i = 1; i <= 8; i++)
            for (int i = 1; i <= 1; i++)
            {
                Global.sqlCommand.Parameters.Clear();
                Global.sqlCommand.CommandText = "WITH CTE " +
                                                "AS( " +
                                                   "SELECT * " +
                                                   "FROM [History] " +
                                                   "WHERE MachineID = @MachineID " +
                                                  ") " +
                                                "SELECT * FROM(SELECT TOP (1) * FROM CTE ORDER BY HistoryID DESC) AS U";
                Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);

                Global.connection1.Open();
                SqlDataReader dataReader = Global.sqlCommand.ExecuteReader();

                //radGridView2.MasterTemplate.LoadFrom(dataReader);

                int no = 0, MachineID = 0;
                DateTime dateTime1 = new DateTime();
                int State = 0;
                int read = 0;

                if (dataReader.Read())
                {
                    no = Convert.ToInt32(dataReader["HistoryID"]);
                    MachineID = Convert.ToInt32(dataReader["MachineID"]);
                    dateTime1 = Convert.ToDateTime(dataReader["Time"]);
                    State = Convert.ToInt32(dataReader["State"]);
                    read = 1;
                }
                else
                {

                }
                dataReader.Close();
                Global.connection1.Close();

                if (read == 1)
                {
                    string sqlFormattedDateTime1 = dateTime1.ToString("yyyy-MM-dd HH:mm:ss.fff");
                    Global.sqlCommand.Parameters.Clear();
                    Global.sqlCommand.CommandText = "INSERT INTO [History] (MachineID,Time,State) VALUES(@MachineID,@Time,@State)";
                    Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);
                    Global.sqlCommand.Parameters.AddWithValue("@Time", sqlFormattedDateTime1);
                    Global.sqlCommand.Parameters.AddWithValue("@State", 100); // 100 : means shut down PC , 101 : means turn on PC                                  

                    Global.connection1.Open();
                    Global.sqlCommand.ExecuteNonQuery();
                    Global.connection1.Close();
                }

            }

            DateTime myDateTime2 = DateTime.Now;
            string sqlFormattedDate2 = myDateTime2.ToString("yyyy-MM-dd HH:mm:ss.fff");
            //for (int j = 1;j<= 8;j++)
            for (int j = 1; j <= 1; j++)
            {
                Global.sqlCommand.Parameters.Clear();
                Global.sqlCommand.CommandText = "INSERT INTO [History] (MachineID,Time,State) VALUES(@MachineID,@Time,@State)";
                Global.sqlCommand.Parameters.AddWithValue("@MachineID", j);
                Global.sqlCommand.Parameters.AddWithValue("@Time", sqlFormattedDate2);
                Global.sqlCommand.Parameters.AddWithValue("@State", 101); // 100 : means shut down PC , 101 : means turn on PC                                  

                Global.connection1.Open();
                Global.sqlCommand.ExecuteNonQuery();
                Global.connection1.Close();

                sqlHistoryLast[j - 1].intState = 101;
            }

            //for (int ii = 1; ii <= 8; ii++)
            for (int i = 1; i <= 1; i++)
            {
                Global.sqlCommand.Parameters.Clear();
                Global.sqlCommand.CommandText = "WITH CTE " +
                                                "AS( " +
                                                   "SELECT * " +
                                                   "FROM [History_Changed] " +
                                                   "WHERE MachineID = @MachineID " +
                                                  ") " +
                                                "SELECT * FROM(SELECT TOP (1) * FROM CTE ORDER BY HistoryID DESC) AS U";
                Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);

                Global.connection1.Open();
                SqlDataReader dataReader = Global.sqlCommand.ExecuteReader();

                //radGridView2.MasterTemplate.LoadFrom(dataReader);

                int no = 0, MachineID = 0;
                DateTime dateTime1 = new DateTime();
                int State = 0;
                int read = 0;

                if (dataReader.Read())
                {
                    no = Convert.ToInt32(dataReader["HistoryID"]);
                    MachineID = Convert.ToInt32(dataReader["MachineID"]);
                    dateTime1 = Convert.ToDateTime(dataReader["Time"]);
                    State = Convert.ToInt32(dataReader["State"]);
                    read = 1;
                }
                else
                {

                }
                dataReader.Close();
                Global.connection1.Close();

                if (read == 1)
                {
                    string sqlFormattedDateTime1 = dateTime1.ToString("yyyy-MM-dd HH:mm:ss.fff");
                    Global.sqlCommand.Parameters.Clear();
                    Global.sqlCommand.CommandText = "INSERT INTO [History_Changed] (MachineID,Time,State) VALUES(@MachineID,@Time,@State)";
                    Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);
                    Global.sqlCommand.Parameters.AddWithValue("@Time", sqlFormattedDateTime1);
                    Global.sqlCommand.Parameters.AddWithValue("@State", 100); // 100 : means shut down PC , 101 : means turn on PC                                  

                    Global.connection1.Open();
                    Global.sqlCommand.ExecuteNonQuery();
                    Global.connection1.Close();
                }

            }

            //DateTime myDateTime2 = DateTime.Now;
            //string sqlFormattedDate2 = myDateTime2.ToString("yyyy-MM-dd HH:mm:ss.fff");
            //for (int j = 1; j <= 8; j++)
            for (int j = 1; j <= 1; j++)
            {
                Global.sqlCommand.Parameters.Clear();
                Global.sqlCommand.CommandText = "INSERT INTO [History_Changed] (MachineID,Time,State) VALUES(@MachineID,@Time,@State)";
                Global.sqlCommand.Parameters.AddWithValue("@MachineID", j);
                Global.sqlCommand.Parameters.AddWithValue("@Time", sqlFormattedDate2);
                Global.sqlCommand.Parameters.AddWithValue("@State", 101); // 100 : means shut down PC , 101 : means turn on PC                                  

                Global.connection1.Open();
                Global.sqlCommand.ExecuteNonQuery();
                Global.connection1.Close();

                sqlHistoryLast[j - 1].intState = 101;
            }





        }


        Color State2Color(int State) // 0 : gray light  1 : green light  2 : yellow light  3 : red light
        {
            Color color = new Color();

            switch (State)
            {
                case 0:
                    color = Color.Gray;
                    break;
                case 1:
                    color = Color.Green;
                    break;
                case 2:
                    color = Color.Yellow;
                    break;
                case 3:
                    color = Color.Red;
                    break;
                case 100:
                    color = Color.LightGray;
                    break;
                case 101:
                    color = Color.LightGray;
                    break;
                default:
                    color = Color.DarkGray;
                    break;
            }

            return color;

        }

        private void radDropDownList1_SelectedIndexChanged(object sender, Telerik.WinControls.UI.Data.PositionChangedEventArgs e)
        {

        }

        private void radCheckedDropDownList2_ItemCheckedChanged(object sender, RadCheckedListDataItemEventArgs e)
        {
            if (radCheckedDropDownList2.CheckedItems.Count == 6)
            {
                e.Item.Checked = false;
            }
            if (radCheckedDropDownList2.CheckedItems.Count == 0 && e.Item.Checked == false)
            {
                e.Item.Checked = true;
            }

        }

        private void radTextBox7_TextChanged(object sender, EventArgs e)
        {

        }

        private void radTextBox7_KeyDown(object sender, KeyEventArgs e)
        {
            //if (e.KeyCode == Keys.Enter)
            //{
            //    XmlDocument xmlDoc = new XmlDocument();
            //    xmlDoc.Load("xml/XMLParameters.xml");
            //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Machine");
            //    foreach (XmlNode node in xmlNodeList)
            //    {
            //        if(Convert.ToInt32(node.SelectSingleNode("no").InnerText)==1)
            //        {
            //            node.SelectSingleNode("IP").InnerText = radTextBox7.Text;
            //            xmlDoc.Save("xml/XMLParameters.xml");
            //            this.ActiveControl = null;
            //            //SendKeys.Send("{TAB}");
            //            //this.ActiveControl = label31;
            //        }
            //    }

            //}
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachineIP(radTextBox7, 1);
                this.ActiveControl = null;
            }
        }

        private void radTextBox8_KeyDown(object sender, KeyEventArgs e)
        {
            //if (e.KeyCode == Keys.Enter)
            //{
            //    XmlDocument xmlDoc = new XmlDocument();
            //    xmlDoc.Load("xml/XMLParameters.xml");
            //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Machine");
            //    foreach (XmlNode node in xmlNodeList)
            //    {
            //        if (Convert.ToInt32(node.SelectSingleNode("no").InnerText) == 1)
            //        {
            //            node.SelectSingleNode("port").InnerText = radTextBox8.Text;
            //            xmlDoc.Save("xml/XMLParameters.xml");
            //            this.ActiveControl = null;
            //            //SendKeys.Send("{TAB}");
            //        }
            //    }

            //}
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachinePort(radTextBox8, 1);
                this.ActiveControl = null;
            }
        }

        private void radTextBox10_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachineIP(radTextBox10, 2);
                this.ActiveControl = null;
            }
        }

        private void radTextBox9_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachinePort(radTextBox9, 2);
                this.ActiveControl = null;
            }
        }

        private void radTextBox12_TextChanged(object sender, EventArgs e)
        {

        }

        private void radTextBox12_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachineIP(radTextBox12, 3);
                this.ActiveControl = null;
            }
        }

        private void radTextBox11_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachinePort(radTextBox11, 3);
                this.ActiveControl = null;
            }
        }

        private void radTextBox14_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachineIP(radTextBox14, 4);
                this.ActiveControl = null;
            }
        }

        private void radTextBox13_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachinePort(radTextBox13, 4);
                this.ActiveControl = null;
            }
        }

        private void radTextBox16_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachineIP(radTextBox16, 5);
                this.ActiveControl = null;
            }
        }

        private void radTextBox15_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachinePort(radTextBox15, 5);
                this.ActiveControl = null;
            }
        }

        private void radTextBox18_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachineIP(radTextBox18, 6);
                this.ActiveControl = null;
            }
        }

        private void radTextBox17_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachinePort(radTextBox17, 6);
                this.ActiveControl = null;
            }
        }

        private void radTextBox20_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachineIP(radTextBox20, 7);
                this.ActiveControl = null;
            }
        }

        private void radTextBox19_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachinePort(radTextBox19, 7);
                this.ActiveControl = null;
            }
        }

        private void radTextBox22_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachineIP(radTextBox22, 8);
                this.ActiveControl = null;
            }
        }

        private void radTextBox21_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                UpdateXMLParametersMachinePort(radTextBox21, 8);
                this.ActiveControl = null;
            }
        }

        private void UpdateXMLParametersMachineIP(Control control, int machineno)
        {
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Machine");
            foreach (XmlNode node in xmlNodeList)
            {
                if (Convert.ToInt32(node.SelectSingleNode("no").InnerText) == machineno)
                {
                    node.SelectSingleNode("IP").InnerText = control.Text;
                    xmlDoc.Save("xml/XMLParameters.xml");
                    control.Text = node.SelectSingleNode("IP").InnerText;
                }
            }

        }

        private void UpdateXMLParametersMachinePort(Control control, int machineno)
        {
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Machine");
            foreach (XmlNode node in xmlNodeList)
            {
                if (Convert.ToInt32(node.SelectSingleNode("no").InnerText) == machineno)
                {
                    node.SelectSingleNode("port").InnerText = control.Text;
                    xmlDoc.Save("xml/XMLParameters.xml");
                    control.Text = node.SelectSingleNode("port").InnerText;
                }
            }

        }

        private void radButton26_Click(object sender, EventArgs e)
        {
            DateTime dateTimeStart = new DateTime();
            DateTime dateTimeEnd = new DateTime();

            if (radRadioButton13.IsChecked == true)
            {
                dateTimeStart = radDateTimePicker4.Value.Date;
                dateTimeEnd = radDateTimePicker3.Value.Date.AddDays(1);
            }
            if (radRadioButton14.IsChecked == true)
            {
                dateTimeStart = DateTime.Now.Date;
                dateTimeEnd = DateTime.Now.Date.AddDays(1);
            }
            string sqlFormattedDateTimeStart = dateTimeStart.ToString("yyyy-MM-dd HH:mm:ss.fff");
            string sqlFormattedDateTimeEnd = dateTimeEnd.ToString("yyyy-MM-dd HH:mm:ss.fff");


            List<int> Items = new List<int> { };
            if (radRadioButton15.IsChecked == true)
            {
                foreach (RadCheckedListDataItem item in this.radCheckedDropDownList2.CheckedItems)
                {
                    Items.Add(this.radCheckedDropDownList2.Items.IndexOf(item));
                }
            }
            if (radRadioButton16.IsChecked == true)
            {
                Items.Add(this.radDropDownList3.SelectedIndex);
            }

            string selectedstr = "";
            string checkedstr = "";
            if (radRadioButton12.IsChecked == true)
            {
                checkedstr = "MachineID = ";
            }
            else if (radRadioButton11.IsChecked == true)
            {
                checkedstr = "StaffID = ";
            }
            else if (radRadioButton17.IsChecked == true)
            {
                checkedstr = "[Program Name] = ";
            }
            bool Firstone = true;
            foreach (int no in Items)
            {
                if (Firstone == false)
                {
                    selectedstr += " OR ";
                }
                Firstone = false;
                selectedstr += checkedstr + (no + 1).ToString();
            }


            Global.sqlCommand.Parameters.Clear();
            Global.sqlCommand.CommandText = "WITH CTE AS(SELECT * FROM [Kafo].[dbo].[History] WHERE " + selectedstr + " AND TIME BETWEEN @DateTimeStart AND @DateTimeEnd) "
                                            + "SELECT * FROM CTE ORDER BY [HistoryID] DESC ";
            Global.sqlCommand.Parameters.AddWithValue("@DateTimeStart", sqlFormattedDateTimeStart);
            Global.sqlCommand.Parameters.AddWithValue("@DateTimeEnd", sqlFormattedDateTimeEnd);
            Global.connection1.Open();
            SqlDataReader dataReader = Global.sqlCommand.ExecuteReader();
            radGridView4.MasterTemplate.LoadFrom(dataReader);
            dataReader.Close();
            Global.connection1.Close();
            radGridView4.EnableAlternatingRowColor = true;
            radGridView4.AutoSizeColumnsMode = GridViewAutoSizeColumnsMode.Fill;
            radGridView4.Columns["HistoryID"].IsVisible = false;
            radGridView4.Columns["MachineID"].Width = 50;
            radGridView4.Columns["MachineID"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView4.Columns["MachineID"].HeaderText = "M.";
            radGridView4.Columns["StaffID"].Width = 90;
            radGridView4.Columns["StaffID"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView4.Columns["StaffID"].HeaderText = "Staff ID";
            radGridView4.Columns["Time"].Width = 210;
            radGridView4.Columns["Time"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView4.Columns["Time"].HeaderText = "Time";
            radGridView4.Columns["State"].IsVisible = false;
            radGridView4.Columns["SpindleLoading"].IsVisible = false;
            radGridView4.Columns["SpindleSpeed"].IsVisible = false;
            radGridView4.Columns["Feed"].IsVisible = false;
            radGridView4.Columns["T_number"].Width = 70;
            radGridView4.Columns["T_number"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView4.Columns["T_number"].HeaderText = "Tool";
            radGridView4.Columns["Program Name"].Width = 200;
            radGridView4.Columns["Program Name"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView4.Columns["Program Name"].HeaderText = "PRG. NAME";
            radGridView4.Columns["Blk label"].Width = 70;
            radGridView4.Columns["Blk label"].TextAlignment = ContentAlignment.MiddleCenter;
            radGridView4.Columns["Blk label"].HeaderText = "BLK.";
            radGridView4.Columns["Parts count"].Width = 450;
            radGridView4.Columns["Parts count"].TextAlignment = ContentAlignment.MiddleCenter;
            //radGridView4.Columns["Parts count"].HeaderText = "Parts count";
            radGridView4.Columns["Parts total"].Width = 90;
            radGridView4.Columns["Parts total"].TextAlignment = ContentAlignment.MiddleCenter;
            //radGridView4.Columns["Parts total"].HeaderText = "Parts total";
            radGridView4.Columns["Parts required"].Width = 90;
            radGridView4.Columns["Parts required"].TextAlignment = ContentAlignment.MiddleCenter;
            //radGridView4.Columns["Parts required"].HeaderText = "Parts required";





            chart3.Series.Clear();
            chart3.Series.Add("Target");
            chart3.Series.Add("Actual");
            chart3.Series["Target"].Points.AddXY("2020/r/n03-04", 100);
            chart3.Series["Actual"].Points.AddXY("2020/r/n03-04", 80);
            chart3.Series["Target"].Points.AddXY("2020/r/n03-05", 90);
            chart3.Series["Actual"].Points.AddXY("2020/r/n03-05", 70);
            chart3.Series["Target"].Points.AddXY("2020/r/n03-06", 120);
            chart3.Series["Actual"].Points.AddXY("2020/r/n03-06", 110);
            chart3.Series["Target"].Points.AddXY("2020/r/n03-07", 90);
            chart3.Series["Actual"].Points.AddXY("2020/r/n03-07", 100);
            chart3.Series["Target"].Points.AddXY("2020/r/n03-08", 70);
            chart3.Series["Actual"].Points.AddXY("2020/r/n03-08", 60);
        }

        private void radRadioButton17_CheckStateChanged(object sender, EventArgs e)
        {
            if (radRadioButton17.IsChecked == true)
            {
                radDropDownList3.Items.Clear();
                radDropDownList3.Items.Add("PROGRAM 1");
                radDropDownList3.Items.Add("PROGRAM 2");
                radDropDownList3.Items.Add("PROGRAM 3");
                radDropDownList3.Items.Add("PROGRAM 4");
                radDropDownList3.Items.Add("PROGRAM 5");
                radDropDownList3.Items.Add("PROGRAM 6");
                radDropDownList3.Items.Add("PROGRAM 7");
                radDropDownList3.Items.Add("PROGRAM 8");
                radDropDownList3.SelectedIndex = 0;
                radCheckedDropDownList2.Items.Clear();
                radCheckedDropDownList2.Items.Add("PROGRAM 1");
                radCheckedDropDownList2.Items.Add("PROGRAM 2");
                radCheckedDropDownList2.Items.Add("PROGRAM 3");
                radCheckedDropDownList2.Items.Add("PROGRAM 4");
                radCheckedDropDownList2.Items.Add("PROGRAM 5");
                radCheckedDropDownList2.Items.Add("PROGRAM 6");
                radCheckedDropDownList2.Items.Add("PROGRAM 7");
                radCheckedDropDownList2.Items.Add("PROGRAM 8");
                radCheckedDropDownList2.Items[0].Checked = true;
            }
        }

        private void radRadioButton11_CheckStateChanged(object sender, EventArgs e)
        {
            if (radRadioButton11.IsChecked == true)
            {
                radDropDownList3.Items.Clear();
                radDropDownList3.Items.Add("OP 1");
                radDropDownList3.Items.Add("OP 2");
                radDropDownList3.Items.Add("OP 3");
                radDropDownList3.Items.Add("OP 4");
                radDropDownList3.Items.Add("OP 5");
                radDropDownList3.Items.Add("OP 6");
                radDropDownList3.Items.Add("OP 7");
                radDropDownList3.Items.Add("OP 8");
                radDropDownList3.SelectedIndex = 0;
                radCheckedDropDownList2.Items.Clear();
                radCheckedDropDownList2.Items.Add("OP 1");
                radCheckedDropDownList2.Items.Add("OP 2");
                radCheckedDropDownList2.Items.Add("OP 3");
                radCheckedDropDownList2.Items.Add("OP 4");
                radCheckedDropDownList2.Items.Add("OP 5");
                radCheckedDropDownList2.Items.Add("OP 6");
                radCheckedDropDownList2.Items.Add("OP 7");
                radCheckedDropDownList2.Items.Add("OP 8");
                radCheckedDropDownList2.Items[0].Checked = true;
            }
        }

        private void radRadioButton12_CheckStateChanged(object sender, EventArgs e)
        {
            if (radRadioButton12.IsChecked == true)
            {
                radDropDownList3.Items.Clear();
                radDropDownList3.Items.Add("M. 1");
                radDropDownList3.Items.Add("M. 2");
                radDropDownList3.Items.Add("M. 3");
                radDropDownList3.Items.Add("M. 4");
                radDropDownList3.Items.Add("M. 5");
                radDropDownList3.Items.Add("M. 6");
                radDropDownList3.Items.Add("M. 7");
                radDropDownList3.Items.Add("M. 8");
                radDropDownList3.SelectedIndex = 0;
                radCheckedDropDownList2.Items.Clear();
                radCheckedDropDownList2.Items.Add("M. 1");
                radCheckedDropDownList2.Items.Add("M. 2");
                radCheckedDropDownList2.Items.Add("M. 3");
                radCheckedDropDownList2.Items.Add("M. 4");
                radCheckedDropDownList2.Items.Add("M. 5");
                radCheckedDropDownList2.Items.Add("M. 6");
                radCheckedDropDownList2.Items.Add("M. 7");
                radCheckedDropDownList2.Items.Add("M. 8");
                radCheckedDropDownList2.Items[0].Checked = true;
            }
        }

        private void radButton25_Click(object sender, EventArgs e)
        {
            RadSaveFileDialog saveFileDialog = new RadSaveFileDialog();
            saveFileDialog.ExpandToCurrentDirectory = false;
            saveFileDialog.InitialDirectory = "export\\";
            saveFileDialog.Filter = "(*.xls)|*.xls|(*.csv)|*.csv";
            DialogResult dr = saveFileDialog.ShowDialog();
            //saveFileDialog.FilterIndex = 2;
            if (dr == System.Windows.Forms.DialogResult.OK)
            {
                var viewModel = saveFileDialog.SaveFileDialogViewModel;
                saveFileDialog.FilterIndex = (int)viewModel.GetType().GetProperty("FilterIndex").GetValue(viewModel) + 1;
                int x = saveFileDialog.FilterIndex;
                string selectedFileName = saveFileDialog.FileName;
                //GridViewSpreadExport spreadExporter = new GridViewSpreadExport(this.radGridView4);
                //SpreadExportRenderer exportRenderer = new SpreadExportRenderer();
                //spreadExporter.RunExport("D:\\exportedFile.xlsx", exportRenderer);
                //Telerik.WinControls.Export.s
                if (x == 1)
                {
                    ExportToExcelML xlsexporter = new ExportToExcelML(this.radGridView4);
                    xlsexporter.HiddenColumnOption = Telerik.WinControls.UI.Export.HiddenOption.DoNotExport;
                    //xlsexporter.SheetMaxRows = ExcelMaxRows._1048576;
                    xlsexporter.SummariesExportOption = SummariesOption.DoNotExport;
                    //string fileName = "D:\\ExportedData123.xls";
                    xlsexporter.RunExport(selectedFileName);
                }
                else if (x == 2)
                {
                    ExportToCSV csvexporter = new ExportToCSV(this.radGridView4);
                    //csvexporter.FileExtension = "csv";
                    csvexporter.SummariesExportOption = SummariesOption.DoNotExport;
                    //fileName = "D:\\ExportedData123.csv";
                    csvexporter.RunExport(selectedFileName);
                }
            }

            //Telerik.WinControls.Export.GridViewPdfExport pdfExporter = new Telerik.WinControls.Export.GridViewPdfExport(this.radGridView4);
            //pdfExporter.HiddenColumnOption = Telerik.WinControls.UI.Export.HiddenOption.DoNotExport;
            //pdfExporter.ShowHeaderAndFooter = true;
            //pdfExporter.HeaderHeight = 30;
            //pdfExporter.HeaderFont = new Font("Arial", 22);
            //pdfExporter.Logo = System.Drawing.Image.FromFile(@"C:\MyLogo.png");
            //pdfExporter.LeftHeader = "[Logo]";
            //pdfExporter.LogoAlignment = ContentAlignment.MiddleLeft;
            //pdfExporter.LogoLayout = Telerik.WinControls.Export.LogoLayout.Fit;

            //pdfExporter.MiddleHeader = "Middle header";
            //pdfExporter.RightHeader = "Right header";
            //pdfExporter.ReverseHeaderOnEvenPages = true;

            //pdfExporter.FooterHeight = 30;
            //pdfExporter.FooterFont = new Font("Arial", 22);
            //pdfExporter.LeftFooter = "Left footer";
            //pdfExporter.MiddleFooter = "Middle footer";
            //pdfExporter.RightFooter = "Right footer";
            //pdfExporter.ReverseFooterOnEvenPages = true;

            //pdfExporter.SummariesExportOption = SummariesOption.ExportAll;

            //pdfExporter.FitToPageWidth = true;

            //pdfExporter.Scale = 1.0;

            //string fileName = "c:\\ExportedData.pdf";
            //pdfExporter.RunExport(fileName, new Telerik.WinControls.Export.PdfExportRenderer());
        }

        private void radTimePicker1_Leave(object sender, EventArgs e)
        {
            //fr UpdateXMLParametersMachinePort(Control control, int machineno)
            //string valuestring = ((DateTime)radTimePicker1.Value).ToString("yyyy-MM-dd HH:mm:ss.fff");
            DateTime dateTime = (DateTime)radTimePicker1.Value;
            TimeSpan timeSpan = new TimeSpan(dateTime.Hour, dateTime.Minute, 0);
            string valuestring = timeSpan.ToString();
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Pagex");
            foreach (XmlNode node in xmlNodeList)
            {
                if (node.SelectSingleNode("ItemString").InnerText == "radTimePicker1")
                {
                    node.SelectSingleNode("ValueString").InnerText = valuestring;
                    xmlDoc.Save("xml/XMLParameters.xml");
                    //control.Text = node.SelectSingleNode("port").InnerText;
                }
            }


        }

        private void radTimePicker2_Leave(object sender, EventArgs e)
        {
            //fr UpdateXMLParametersMachinePort(Control control, int machineno)
            //string valuestring = ((DateTime)radTimePicker1.Value).ToString("yyyy-MM-dd HH:mm:ss.fff");
            DateTime dateTime = (DateTime)radTimePicker2.Value;
            TimeSpan timeSpan = new TimeSpan(dateTime.Hour, dateTime.Minute, 0);
            string valuestring = timeSpan.ToString();
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Pagex");
            foreach (XmlNode node in xmlNodeList)
            {
                if (node.SelectSingleNode("ItemString").InnerText == "radTimePicker2")
                {
                    node.SelectSingleNode("ValueString").InnerText = valuestring;
                    xmlDoc.Save("xml/XMLParameters.xml");
                    //control.Text = node.SelectSingleNode("port").InnerText;
                }
            }

        }

        private void radTimeSpanPicker1_Leave(object sender, EventArgs e)
        {
            //fr UpdateXMLParametersMachinePort(Control control, int machineno)
            //string valuestring = ((DateTime)radTimePicker1.Value).ToString("yyyy-MM-dd HH:mm:ss.fff");
            TimeSpan timeSpan = (TimeSpan)radTimeSpanPicker1.Value;
            string valuestring = timeSpan.ToString();
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Pagex");
            foreach (XmlNode node in xmlNodeList)
            {
                if (node.SelectSingleNode("ItemString").InnerText == "radTimeSpanPicker1")
                {
                    node.SelectSingleNode("ValueString").InnerText = valuestring;
                    xmlDoc.Save("xml/XMLParameters.xml");
                    //control.Text = node.SelectSingleNode("port").InnerText;
                }
            }

        }

        //public static async Task Testscan()
        public static Task Testscan()
        {
            double x = 1.2; long y = 0;
            for (; ; )
            {
                Stopwatch sw = new Stopwatch();
                sw.Start();
                for (int i = 0; i < 10000000; i++)
                {
                    //for(int j=0;j<100000000;j++)
                    //{
                    x = x * 1.1;
                    x = x / 1.1;

                    //}
                }
                sw.Stop();
                y = sw.ElapsedMilliseconds;
                Console.WriteLine("task1 {0}", y);

            }
        }

        static void ScanMachine(object o)
        {
            string strDisplay ;
            string myretstring ;
            int scanmachineno = (int)o;
            SingletonInOut singletonInOut; 
            SingletonMach1 singletonMach1 = SingletonMach1.GetInstance();
            SingletonMach2 singletonMach2 = SingletonMach2.GetInstance();
            SingletonMach3 singletonMach3 = SingletonMach3.GetInstance();
            SingletonMach4 singletonMach4 = SingletonMach4.GetInstance();
            SingletonMach5 singletonMach5 = SingletonMach5.GetInstance();
            SingletonMach6 singletonMach6 = SingletonMach6.GetInstance();
            SingletonMach7 singletonMach7 = SingletonMach7.GetInstance();
            SingletonMach8 singletonMach8 = SingletonMach8.GetInstance();

            for (;;)
            {
                Stopwatch sw = new Stopwatch();
                Stopwatch sw_total = new Stopwatch();


                strDisplay = "";
                myretstring = "[myret]\r\n";


                //------------------ scan --------------------------
                sw_total.Start();

                switch(scanmachineno)
                {
                    case 0:
                        lock(lock1)
                        {
                            singletonInOut = singletonMach1.singletonInOut;
                        }
                        break;
                    case 1:
                        lock (lock2)
                        {
                            singletonInOut = singletonMach2.singletonInOut;
                        }
                        break;
                    case 2:
                        lock (lock3)
                        {
                            singletonInOut = singletonMach3.singletonInOut;
                        }
                        break;
                    case 3:
                        lock (lock4)
                        {
                            singletonInOut = singletonMach4.singletonInOut;
                        }
                        break;
                    case 4:
                        lock (lock5)
                        {
                            singletonInOut = singletonMach5.singletonInOut;
                        }
                        break;
                    case 5:
                        lock (lock6)
                        {
                            singletonInOut = singletonMach6.singletonInOut;
                        }
                        break;
                    case 6:
                        lock (lock7)
                        {
                            singletonInOut = singletonMach7.singletonInOut;
                        }
                        break;
                    case 7:
                        lock (lock8)
                        {
                            singletonInOut = singletonMach8.singletonInOut;
                        }
                        break;
                }
                
                
                

                if (Global.CNCconnection[scanmachineno] == false) // connect to cnc
                {
                    if (Global.cncIP[scanmachineno] != "")
                    {
                        Focas1.focas_ret ret1 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3(Global.cncIP[scanmachineno], (ushort)Global.cncport[scanmachineno], 1, out Global.cncHandle[scanmachineno]);
                        Global.CNCconnection[scanmachineno] = (ret1 == Focas1.EW_OK) ? true : false;
                        if(Global.CNCconnection[scanmachineno] == false)
                        {
                            Thread.Sleep(60*1000); // sleep 60 sec
                        }
                    }
                }

                

                Focas1.ODBST oDBST = new Focas1.ODBST();
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_statinfo
                {                  

                    sw.Restart();
                    Focas1.focas_ret ret2 = (Focas1.focas_ret)Focas1.cnc_statinfo(Global.cncHandle[scanmachineno], oDBST);
                    sw.Stop();

                    if (ret2 < 0)
                    {
                        Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                        Global.CNCconnection[scanmachineno] = false;
                        MessageBox.Show("ret2:"+ret2.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        if(ret0 !=0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }
                    else if(ret2 > 0)
                    {
                        MessageBox.Show("ret2:" + ret2.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }

                    if (ret2 == Focas1.EW_OK) { myretstring += "2:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    else { myretstring += "2:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                }                   


                Focas1.ODBALMMSG2 oDBALMMSG2 = new Focas1.ODBALMMSG2();
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_rdalmmsg2
                {
                    if ((oDBST.emergency != 0) || (oDBST.alarm != 0)) //ALM 
                    {
                        short x2 = 10;

                        sw.Restart();
                        Focas1.focas_ret ret3 = (Focas1.focas_ret)Focas1.cnc_rdalmmsg2(Global.cncHandle[scanmachineno], -1, ref x2, oDBALMMSG2);
                        sw.Stop();

                        if (ret3 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                            Global.CNCconnection[scanmachineno] = false;
                            MessageBox.Show("ret3:" + ret3.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }
                        else if (ret3 > 0)
                        {
                            MessageBox.Show("ret3:" + ret3.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }

                        strDisplay += "<<almmsg2.msg1>>" + "\r\n"
                             + "almno:" + oDBALMMSG2.msg1.alm_no.ToString() + ";\r\n"
                             + "type:" + oDBALMMSG2.msg1.type.ToString() + ";\r\n"
                             + "axis:" + oDBALMMSG2.msg1.axis.ToString() + ";\r\n"
                             + "msg_len:" + oDBALMMSG2.msg1.msg_len.ToString() + ";\r\n"
                             + "alm_msg:" + oDBALMMSG2.msg1.alm_msg.ToString() + ";\r\n";
                        strDisplay += "<<almmsg2.msg2>>" + "\r\n"
                                     + "almno:" + oDBALMMSG2.msg2.alm_no.ToString() + ";\r\n"
                                     + "type:" + oDBALMMSG2.msg2.type.ToString() + ";\r\n"
                                     + "axis:" + oDBALMMSG2.msg2.axis.ToString() + ";\r\n"
                                     + "msg_len:" + oDBALMMSG2.msg2.msg_len.ToString() + ";\r\n"
                                     + "alm_msg:" + oDBALMMSG2.msg2.alm_msg.ToString() + ";\r\n";

                        if (ret3 == Focas1.EW_OK) { myretstring += "3:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "3:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                    }
                }


                if (Global.CNCconnection[scanmachineno] == true)  //cnc_stopophis
                {
                    if ((oDBST.emergency != 0) || (oDBST.alarm != 0)) //ALM 
                    {
                        sw.Restart();
                        Focas1.focas_ret ret4 = (Focas1.focas_ret)Focas1.cnc_stopophis(Global.cncHandle[scanmachineno]);
                        sw.Stop();

                        if (ret4 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                            Global.CNCconnection[scanmachineno] = false;
                            MessageBox.Show("ret4:" + ret4.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }
                        else if (ret4 > 0)
                        {
                            MessageBox.Show("ret4:" + ret4.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }

                        if (ret4 == Focas1.EW_OK) { myretstring += "4:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "4:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                }
                
                
                ushort myhisno = 0;
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_rdalmhisno
                {
                    if ((oDBST.emergency != 0) || (oDBST.alarm != 0)) //ALM 
                    {
                        sw.Restart();
                        Focas1.focas_ret ret5 = (Focas1.focas_ret)Focas1.cnc_rdalmhisno(Global.cncHandle[scanmachineno], out myhisno);
                        sw.Stop();

                        if (ret5 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                            Global.CNCconnection[scanmachineno] = false;
                            MessageBox.Show("ret5:" + ret5.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }
                        else if (ret5 > 0)
                        {
                            MessageBox.Show("ret5:" + ret5.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }

                        if (ret5 == Focas1.EW_OK) { myretstring += "5:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "5:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                }


                Focas1.ODBAHIS5 oDBAHIS5 = new Focas1.ODBAHIS5();
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_rdalmhistry5
                {
                    if ((oDBST.emergency != 0) || (oDBST.alarm != 0)) //ALM 
                    {
                        sw.Restart();
                        Focas1.focas_ret ret6 = (Focas1.focas_ret)Focas1.cnc_rdalmhistry5(Global.cncHandle[scanmachineno], 1, 50, 25804, oDBAHIS5);
                        sw.Stop();

                        if (ret6 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                            Global.CNCconnection[scanmachineno] = false;
                            MessageBox.Show("ret6:" + ret6.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }
                        else if (ret6 > 0)
                        {
                            MessageBox.Show("ret6:" + ret6.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }

                        if (ret6 == Focas1.EW_OK) { myretstring += "6:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "6:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                }


                if (Global.CNCconnection[scanmachineno] == true)  //cnc_startophis
                {
                    if ((oDBST.emergency != 0) || (oDBST.alarm != 0)) //ALM 
                    {
                        sw.Restart();
                        Focas1.focas_ret ret7 = (Focas1.focas_ret)Focas1.cnc_startophis(Global.cncHandle[scanmachineno]);
                        sw.Stop();

                        if (ret7 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                            Global.CNCconnection[scanmachineno] = false;
                            MessageBox.Show("ret7:" + ret7.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }
                        else if (ret7 > 0)
                        {
                            MessageBox.Show("ret7:" + ret7.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        }

                        strDisplay += "<<almhisno>>" + "\r\n"
                                     + "hisno:" + myhisno.ToString() + ";\r\n"
                                     + "<<almhistry5.data1>>" + "\r\n"
                                     + "alm_grp:" + oDBAHIS5.alm_his.data1.alm_grp.ToString() + ";\r\n"
                                     + "alm_no:" + oDBAHIS5.alm_his.data1.alm_no.ToString() + ";\r\n"
                                     + "axis_no:" + oDBAHIS5.alm_his.data1.axis_no.ToString() + ";\r\n"
                                     + "datetime:" + oDBAHIS5.alm_his.data1.year.ToString() + "/"
                                                   + oDBAHIS5.alm_his.data1.month.ToString() + "/"
                                                   + oDBAHIS5.alm_his.data1.day.ToString() + " "
                                                   + oDBAHIS5.alm_his.data1.hour.ToString() + ":"
                                                   + oDBAHIS5.alm_his.data1.minute.ToString() + ":"
                                                   + oDBAHIS5.alm_his.data1.second.ToString() + ";\r\n"
                                     + "len_msg:" + oDBAHIS5.alm_his.data1.len_msg.ToString() + ";\r\n"
                                     + "pth_no:" + oDBAHIS5.alm_his.data1.pth_no.ToString() + ";\r\n"
                                     + "dsp_flg:" + oDBAHIS5.alm_his.data1.dsp_flg.ToString() + ";\r\n"
                                     + "axis_num:" + oDBAHIS5.alm_his.data1.axis_num.ToString() + ";\r\n"
                                     + "alm_msg:" + oDBAHIS5.alm_his.data1.alm_msg.ToString() + ";\r\n";

                        if (ret7 == Focas1.EW_OK) { myretstring += "7:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "7:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                }


                Focas1.IODBPSD_1 iODBPSD_1_1 = new Focas1.IODBPSD_1();
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_rdparam : 6711
                {
                    
                    sw.Restart();
                    Focas1.focas_ret ret8 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[scanmachineno], 6711, 0, 8, iODBPSD_1_1);  // param 6711 : PARTS COUNT
                    sw.Stop();

                    if (ret8 < 0)
                    {
                        Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                        Global.CNCconnection[scanmachineno] = false;
                        MessageBox.Show("ret8:" + ret8.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }
                    else if (ret8 > 0)
                    {
                        MessageBox.Show("ret8:" + ret8.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }

                    if (ret8 == Focas1.EW_OK) { myretstring += "8:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    else { myretstring += "8:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    
                }


                Focas1.IODBPSD_1 iODBPSD_1_2 = new Focas1.IODBPSD_1();
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_rdparam : 6712
                {
                    
                    sw.Restart();
                    Focas1.focas_ret ret9 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[scanmachineno], 6712, 0, 8, iODBPSD_1_2);  // param 6712 : PARTS TOTAL
                    sw.Stop();

                    if (ret9 < 0)
                    {
                        Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                        Global.CNCconnection[scanmachineno] = false;
                        MessageBox.Show("ret9:" + ret9.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }
                    else if (ret9 > 0)
                    {
                        MessageBox.Show("ret9:" + ret9.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }

                    if (ret9 == Focas1.EW_OK) { myretstring += "9:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    else { myretstring += "9:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }              
                }


                Focas1.IODBPSD_1 iODBPSD_1_3 = new Focas1.IODBPSD_1();
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_rdparam : 6713
                {
                    
                    sw.Restart();
                    Focas1.focas_ret ret10 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.cncHandle[scanmachineno], 6713, 0, 8, iODBPSD_1_3);  // param 6713 : PARTS REQUIRED
                    sw.Stop();

                    if (ret10 < 0)
                    {
                        Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                        Global.CNCconnection[scanmachineno] = false;
                        MessageBox.Show("ret10:" + ret10.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }
                    else if (ret10 > 0)
                    {
                        MessageBox.Show("ret10:" + ret10.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }

                    strDisplay += "<<param>>" + "\r\n"
                                               + "parts count:" + iODBPSD_1_1.ldata.ToString() + ";\r\n"
                                               + "parts total:" + iODBPSD_1_2.ldata.ToString() + ";\r\n"
                                               + "parts required:" + iODBPSD_1_3.ldata.ToString() + ";\r\n";
                    if (ret10 == Focas1.EW_OK) { myretstring += "10:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    else { myretstring += "10:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                }


                Focas1.ODBM oDBM = new Focas1.ODBM();
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_rdmacro : 4120
                {

                    string strVal;
                    int intmytoolno = 0;

                    sw.Restart();
                    Focas1.focas_ret ret11 = (Focas1.focas_ret)Focas1.cnc_rdmacro(Global.cncHandle[scanmachineno], 4120, 10, oDBM);   // macro 4120 : tool number
                    sw.Stop();

                    if (ret11 < 0)
                    {
                        Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                        Global.CNCconnection[scanmachineno] = false;
                        MessageBox.Show("ret11:" + ret11.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }
                    else if (ret11 > 0)
                    {
                        MessageBox.Show("ret11:" + ret11.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }
                    if (ret11 == Focas1.EW_OK)
                    {
                        strVal = string.Format("{0:d9}", Math.Abs(oDBM.mcr_val));
                        if (0 < oDBM.dec_val) strVal = strVal.Insert(9 - oDBM.dec_val, ".");
                        if (oDBM.mcr_val < 0) strVal = "-" + strVal;
                        intmytoolno = (int)Convert.ToDouble(strVal);
                    }

                    strDisplay += "<<tool no>>" + "\r\n"
                                  + "tool no:" + intmytoolno.ToString() + ";\r\n";
                    if (ret11 == Focas1.EW_OK) { myretstring += "11:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    else { myretstring += "11:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                }

                int prog_no;
                int blk_no;
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_rdactpt : prog no,blk no
                {

                    sw.Restart();
                    Focas1.focas_ret ret12 = (Focas1.focas_ret)Focas1.cnc_rdactpt(Global.cncHandle[scanmachineno], out int my_prog_no, out int my_blk_no);
                    sw.Stop();
                    prog_no = my_blk_no;
                    blk_no = my_blk_no;

                    if (ret12 < 0)
                    {
                        Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                        Global.CNCconnection[scanmachineno] = false;
                        MessageBox.Show("ret12:" + ret12.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }
                    else if (ret12 > 0)
                    {
                        MessageBox.Show("ret12:" + ret12.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }

                    strDisplay += "<<blk label>>" + "\r\n"
                                                 + "blk label:" + blk_no.ToString() + ";\r\n"
                                                 + "prog no:" + prog_no.ToString() + ";\r\n";

                    if (ret12 == Focas1.EW_OK) { myretstring += "12:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    else { myretstring += "12:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                }


                Focas1.OPMSG3 oPMSG3 = new Focas1.OPMSG3();
                if (Global.CNCconnection[scanmachineno] == true)  //cnc_rdopmsg3
                {
                    short temp = 1;

                    sw.Restart();
                    Focas1.focas_ret ret13 = (Focas1.focas_ret)Focas1.cnc_rdopmsg3(Global.cncHandle[scanmachineno], -1, ref temp, oPMSG3);
                    sw.Stop();

                    if (ret13 < 0)
                    {
                        Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.cncHandle[scanmachineno]);
                        Global.CNCconnection[scanmachineno] = false;
                        MessageBox.Show("ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        if (ret0 != 0) MessageBox.Show("ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }
                    else if (ret13 > 0)
                    {
                        MessageBox.Show("ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                    }

                    strDisplay += "<<opmsg>>" + "\r\n"
                                                 + "data:" + oPMSG3.msg1.data.ToString() + ";\r\n"
                                                 + "datano:" + oPMSG3.msg1.datano.ToString() + ";\r\n"
                                                 + "type:" + oPMSG3.msg1.type.ToString() + ";\r\n";
                    if (ret13 == Focas1.EW_OK) { myretstring += "13:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    else { myretstring += "13:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                }


                sw_total.Stop();
                myretstring += "(totaltime)\r\n" + sw_total.ElapsedMilliseconds.ToString() + "\r\n" ;


                string test = strDisplay + myretstring ;
                int x =0;

                switch (scanmachineno)
                {
                    case 0:
                        lock (lock1)
                        {
                            singletonMach1.singletonInOut.teststring = test;
                        }
                        break;
                    case 1:
                        lock (lock2)
                        {
                            singletonMach2.singletonInOut.teststring = test;
                        }
                        break;
                    case 2:
                        lock (lock3)
                        {
                            singletonMach3.singletonInOut.teststring = test;
                        }
                        break;
                    case 3:
                        lock (lock4)
                        {
                            singletonMach4.singletonInOut.teststring = test;
                        }
                        break;
                    case 4:
                        lock (lock5)
                        {
                            singletonMach5.singletonInOut.teststring = test;
                        }
                        break;
                    case 5:
                        lock (lock6)
                        {
                            singletonMach6.singletonInOut.teststring = test;
                        }
                        break;
                    case 6:
                        lock (lock7)
                        {
                            singletonMach7.singletonInOut.teststring = test;
                        }
                        break;
                    case 7:
                        lock (lock8)
                        {
                            singletonMach8.singletonInOut.teststring = test;
                        }
                        break;
                }


            } // for(;;)






        }

        //public void readfrsingleton(ref SingletonInOut singletonInOut, int machno)
        //{
        //    //SingletonInOut singletonInOut;
        //    switch (machno)
        //    {
        //        case 2:
        //            SingletonMach2 singletonMach2 = SingletonMach2.GetInstance();
        //            singletonInOut = singletonMach2.singletonInOut;
        //            break;
        //        case 1:
        //            SingletonMach1 singletonMach1 = SingletonMach1.GetInstance();
        //            singletonInOut = singletonMach1.singletonInOut;
        //            break;
        //        default:
        //            break;
                    
        //    }
            
        //    //return singletonInOut;
        //}

        void radGridView5_CellFormatting(object sender, CellFormattingEventArgs e)
        {
            //if (e.CellElement.ColumnInfo.Name == "UnitsOnOrder" && e.CellElement.Value != null)
            //{
            //    if ((short)e.CellElement.Value <= 0)
            //    {
            //        e.CellElement.DrawFill = true;
            //        e.CellElement.GradientStyle = GradientStyles.Solid;
            //        e.CellElement.BackColor = Color.Red;
            //        e.CellElement.BorderBoxStyle = BorderBoxStyle.SingleBorder;
            //    }
            //    else
            //    {
            //        e.CellElement.ResetValue(LightVisualElement.DrawFillProperty, ValueResetFlags.Local);
            //        e.CellElement.ResetValue(LightVisualElement.GradientStyleProperty, ValueResetFlags.Local);
            //        e.CellElement.ResetValue(VisualElement.BackColorProperty, ValueResetFlags.Local);
            //        e.CellElement.ResetValue(LightVisualElement.BorderBoxStyleProperty, ValueResetFlags.Local);
            //    }
            //}
            //else
            //{
            //    e.CellElement.ResetValue(LightVisualElement.DrawFillProperty, ValueResetFlags.Local);
            //    e.CellElement.ResetValue(LightVisualElement.GradientStyleProperty, ValueResetFlags.Local);
            //    e.CellElement.ResetValue(VisualElement.BackColorProperty, ValueResetFlags.Local);
            //    e.CellElement.ResetValue(LightVisualElement.BorderBoxStyleProperty, ValueResetFlags.Local);
            //}
        }

        private void radGridView2_RowFormatting(object sender, RowFormattingEventArgs e)
        {
            //if (Convert.ToString(e.RowElement.RowInfo.Cells["State text"].Value) == "Offline")
            //{
            //    //e.RowElement.DrawFill = true;
            //    //e.RowElement.GradientStyle = GradientStyles.Solid;
            //    //e.RowElement.BackColor = Color.Green;
            //    e.RowElement.RowInfo.Cells["State text"].Style.BackColor = Color.Green;
            //}
            //else
            //{
            //    //e.RowElement.ResetValue(LightVisualElement.BackColorProperty, ValueResetFlags.Local);
            //    //e.RowElement.ResetValue(LightVisualElement.GradientStyleProperty, ValueResetFlags.Local);
            //    //e.RowElement.ResetValue(LightVisualElement.DrawFillProperty, ValueResetFlags.Local);
            //}
        }

        private void radGridView2_CellFormatting(object sender, CellFormattingEventArgs e)
        {
            if (e.CellElement.ColumnInfo.Name == "State text")
            {
                string mystring = Convert.ToString(e.CellElement.Value);

                switch (mystring)
                {
                    case "Offline":
                        e.CellElement.BackColor = Color.Gray;
                        break;
                    case "Running":
                        e.CellElement.BackColor = Color.Green;
                        break;
                    case "Standby":
                        e.CellElement.BackColor = Color.Yellow;
                        break;
                    case "Warning":
                        e.CellElement.BackColor = Color.Red;
                        break;
                    case "Active":
                        e.CellElement.BackColor = Color.SlateGray;
                        break;
                    case "Deactive":
                        e.CellElement.BackColor = Color.DarkGray;
                        break;
                    default:
                        break;
                } 
                
            }
            //else
            //{
            //    e.CellElement.ResetValue(LightVisualElement.DrawFillProperty, ValueResetFlags.Local);
            //    e.CellElement.ResetValue(LightVisualElement.GradientStyleProperty, ValueResetFlags.Local);
            //    e.CellElement.ResetValue(VisualElement.BackColorProperty, ValueResetFlags.Local);
            //    //e.CellElement.ResetValue(LightVisualElement.BorderBoxStyleProperty, ValueResetFlags.Local);
            //}
        }
    }

    class SingletonMach1
    {
        // 多執行緒，lock 使用
        private static readonly object thisLock = new object();

        public SingletonInOut singletonInOut;
        //public string s1;
        //string s2;

        // 將唯一實例設為 private static
        private static SingletonMach1 instance;

        // 設為 private，外界不能 new
        private SingletonMach1()
        {
        }

        // 外界只能使用靜態方法取得實例
        public static SingletonMach1 GetInstance()
        {
            // 先判斷目前有沒有實例，沒有的話才開始 lock，
            // 此次的判斷，是避免在有實例的情況，也執行 lock ，影響效能
            if (null == instance)
            {
                // 避免多執行緒可能會產生兩個以上的實例，所以 lock
                lock (thisLock)
                {
                    // lock 後，再判斷一次目前有無實例
                    // 此次的判斷，是避免多執行緒，同時通過前一次的 null == instance 判斷
                    if (null == instance)
                    {
                        instance = new SingletonMach1();
                    }
                }
            }

            return instance;
        }

    }

    class SingletonMach2
    {
        // 多執行緒，lock 使用
        private static readonly object thisLock = new object();

        public SingletonInOut singletonInOut;
        //public string s1;
        //string s2;

        // 將唯一實例設為 private static
        private static SingletonMach2 instance;

        // 設為 private，外界不能 new
        private SingletonMach2()
        {
        }

        // 外界只能使用靜態方法取得實例
        public static SingletonMach2 GetInstance()
        {
            // 先判斷目前有沒有實例，沒有的話才開始 lock，
            // 此次的判斷，是避免在有實例的情況，也執行 lock ，影響效能
            if (null == instance)
            {
                // 避免多執行緒可能會產生兩個以上的實例，所以 lock
                lock (thisLock)
                {
                    // lock 後，再判斷一次目前有無實例
                    // 此次的判斷，是避免多執行緒，同時通過前一次的 null == instance 判斷
                    if (null == instance)
                    {
                        instance = new SingletonMach2();
                    }
                }
            }

            return instance;
        }

    }

    class SingletonMach3
    {
        // 多執行緒，lock 使用
        private static readonly object thisLock = new object();

        public SingletonInOut singletonInOut;
        //public string s1;
        //string s2;

        // 將唯一實例設為 private static
        private static SingletonMach3 instance;

        // 設為 private，外界不能 new
        private SingletonMach3()
        {
        }

        // 外界只能使用靜態方法取得實例
        public static SingletonMach3 GetInstance()
        {
            // 先判斷目前有沒有實例，沒有的話才開始 lock，
            // 此次的判斷，是避免在有實例的情況，也執行 lock ，影響效能
            if (null == instance)
            {
                // 避免多執行緒可能會產生兩個以上的實例，所以 lock
                lock (thisLock)
                {
                    // lock 後，再判斷一次目前有無實例
                    // 此次的判斷，是避免多執行緒，同時通過前一次的 null == instance 判斷
                    if (null == instance)
                    {
                        instance = new SingletonMach3();
                    }
                }
            }

            return instance;
        }

    }

    class SingletonMach4
    {
        // 多執行緒，lock 使用
        private static readonly object thisLock = new object();

        public SingletonInOut singletonInOut;
        //public string s1;
        //string s2;

        // 將唯一實例設為 private static
        private static SingletonMach4 instance;

        // 設為 private，外界不能 new
        private SingletonMach4()
        {
        }

        // 外界只能使用靜態方法取得實例
        public static SingletonMach4 GetInstance()
        {
            // 先判斷目前有沒有實例，沒有的話才開始 lock，
            // 此次的判斷，是避免在有實例的情況，也執行 lock ，影響效能
            if (null == instance)
            {
                // 避免多執行緒可能會產生兩個以上的實例，所以 lock
                lock (thisLock)
                {
                    // lock 後，再判斷一次目前有無實例
                    // 此次的判斷，是避免多執行緒，同時通過前一次的 null == instance 判斷
                    if (null == instance)
                    {
                        instance = new SingletonMach4();
                    }
                }
            }

            return instance;
        }

    }

    class SingletonMach5
    {
        // 多執行緒，lock 使用
        private static readonly object thisLock = new object();

        public SingletonInOut singletonInOut;
        //public string s1;
        //string s2;

        // 將唯一實例設為 private static
        private static SingletonMach5 instance;

        // 設為 private，外界不能 new
        private SingletonMach5()
        {
        }

        // 外界只能使用靜態方法取得實例
        public static SingletonMach5 GetInstance()
        {
            // 先判斷目前有沒有實例，沒有的話才開始 lock，
            // 此次的判斷，是避免在有實例的情況，也執行 lock ，影響效能
            if (null == instance)
            {
                // 避免多執行緒可能會產生兩個以上的實例，所以 lock
                lock (thisLock)
                {
                    // lock 後，再判斷一次目前有無實例
                    // 此次的判斷，是避免多執行緒，同時通過前一次的 null == instance 判斷
                    if (null == instance)
                    {
                        instance = new SingletonMach5();
                    }
                }
            }

            return instance;
        }

    }

    class SingletonMach6
    {
        // 多執行緒，lock 使用
        private static readonly object thisLock = new object();

        public SingletonInOut singletonInOut;
        //public string s1;
        //string s2;

        // 將唯一實例設為 private static
        private static SingletonMach6 instance;

        // 設為 private，外界不能 new
        private SingletonMach6()
        {
        }

        // 外界只能使用靜態方法取得實例
        public static SingletonMach6 GetInstance()
        {
            // 先判斷目前有沒有實例，沒有的話才開始 lock，
            // 此次的判斷，是避免在有實例的情況，也執行 lock ，影響效能
            if (null == instance)
            {
                // 避免多執行緒可能會產生兩個以上的實例，所以 lock
                lock (thisLock)
                {
                    // lock 後，再判斷一次目前有無實例
                    // 此次的判斷，是避免多執行緒，同時通過前一次的 null == instance 判斷
                    if (null == instance)
                    {
                        instance = new SingletonMach6();
                    }
                }
            }

            return instance;
        }

    }

    class SingletonMach7
    {
        // 多執行緒，lock 使用
        private static readonly object thisLock = new object();

        public SingletonInOut singletonInOut;
        //public string s1;
        //string s2;

        // 將唯一實例設為 private static
        private static SingletonMach7 instance;

        // 設為 private，外界不能 new
        private SingletonMach7()
        {
        }

        // 外界只能使用靜態方法取得實例
        public static SingletonMach7 GetInstance()
        {
            // 先判斷目前有沒有實例，沒有的話才開始 lock，
            // 此次的判斷，是避免在有實例的情況，也執行 lock ，影響效能
            if (null == instance)
            {
                // 避免多執行緒可能會產生兩個以上的實例，所以 lock
                lock (thisLock)
                {
                    // lock 後，再判斷一次目前有無實例
                    // 此次的判斷，是避免多執行緒，同時通過前一次的 null == instance 判斷
                    if (null == instance)
                    {
                        instance = new SingletonMach7();
                    }
                }
            }

            return instance;
        }

    }

    class SingletonMach8
    {
        // 多執行緒，lock 使用
        private static readonly object thisLock = new object();

        public SingletonInOut singletonInOut;
        //public string s1;
        //string s2;

        // 將唯一實例設為 private static
        private static SingletonMach8 instance;

        // 設為 private，外界不能 new
        private SingletonMach8()
        {
        }

        // 外界只能使用靜態方法取得實例
        public static SingletonMach8 GetInstance()
        {
            // 先判斷目前有沒有實例，沒有的話才開始 lock，
            // 此次的判斷，是避免在有實例的情況，也執行 lock ，影響效能
            if (null == instance)
            {
                // 避免多執行緒可能會產生兩個以上的實例，所以 lock
                lock (thisLock)
                {
                    // lock 後，再判斷一次目前有無實例
                    // 此次的判斷，是避免多執行緒，同時通過前一次的 null == instance 判斷
                    if (null == instance)
                    {
                        instance = new SingletonMach8();
                    }
                }
            }

            return instance;
        }

    }




}




