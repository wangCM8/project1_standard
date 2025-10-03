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
using System.Threading.Tasks;
using CellFormattingEventArgs = Telerik.WinControls.UI.CellFormattingEventArgs;
using Cursor = System.Windows.Forms.Cursor;
using System.Collections;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using System.Net.Mail;
using Newtonsoft.Json;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Net;
using System.Transactions;
using System.Xml.Linq;
using ChartArea = System.Windows.Forms.DataVisualization.Charting.ChartArea;
using LegendItem = System.Windows.Forms.DataVisualization.Charting.LegendItem;
using System.Resources;
using System.Reflection;
using TelerikWinFormsApp5.Properties;
using System.Globalization;
using TelerikWinFormsApp5.Functions;
using MachineControlsLib;
using MessageBox = System.Windows.Forms.MessageBox;
using Application = System.Windows.Forms.Application;
using TelerikWinFormsApp5.Dialogs.FileTransfer;
using TelerikWinFormsApp5.Dialogs.Statistics;
using TelerikWinFormsApp5.MyControls;
using TelerikWinFormsApp5.Dialogs;

namespace TelerikWinFormsApp5
{

    public struct Global
    {
        public static List<bool> IsConnected = new List<bool>();
        public static List<ushort> LibHndls = new List<ushort>();
        public static List<string> IPs = new List<string>();
        public static List<int> Ports = new List<int>();

        //public static bool[] CNCconnection;
        //public static ushort[] cncHandle;
        //public static string[] cncIP;
        //public static int[] cncport;


        public static int intStaffID { get; set; }//;   //read from Staff sqltable
        public static string strName;
        public static string strPosition;
        //public static bool boolAuthority_1; 
        //public static bool boolAuthority_2;
        //public static bool boolAuthority_3;
        //public static bool boolAuthority_4;
        //public static bool boolAuthority_5;
        //public static bool boolAuthority_6;
        //public static bool boolAuthority_7;
        //public static bool boolAuthority_8;
        //public static bool boolAuthority_9;
        //public static bool boolAuthority_10;
        //public static bool boolAuthority_11;
        //public static bool boolAuthority_12;
        //public static bool boolAuthority_13;
        //public static bool boolAuthority_14;
        //public static bool boolAuthority_15;
        //public static bool boolAuthority_16;
        //public static bool boolAuthority_17;
        //public static bool boolAuthority_18;
        //public static bool boolAuthority_19;
        //public static bool boolAuthority_20;
        public static string strAccount;
        public static string strPassword;

        public static List<string> MachineNames = new List<string>();
        public static List<Focas1.ODBSYS> SystemInfo = new List<Focas1.ODBSYS>(); // cnc_sysinfo
        public static List<Focas1.ODBSYSEX> SystemInfo2 = new List<Focas1.ODBSYSEX>(); // cnc_sysinfo_ex
        public static List<Focas1.ODBEXAXISNAME> AxisNames = new List<Focas1.ODBEXAXISNAME>(); // cnc_exaxisname
        public static List<Focas1.ODBEXAXISNAME> SpindleNames = new List<Focas1.ODBEXAXISNAME>(); // cnc_exaxisname
        public static List<string[]> ctrl_axname = new List<string[]>();
        public static List<string[]> spdl_axname = new List<string[]>();
        public static List<string> EncodingStr = new List<string>();

        public static Dictionary<int, Focas1.ODBM> OilTempDict = new Dictionary<int, Focas1.ODBM>();

        public static int selectedmachineno = 0;
        public static int MachineCount = 0;
       

        
    }

    public struct SingletonInOut
    {
        // from scanmachine
        public bool IsConnected { get; set; }
        public Focas1.ODBST StatusInfo { get; set; }
        public Focas1.ODBALMMSG2 AlarmMsgs { get; set; }
        public ushort hisno { get; set; }
        public Focas1.ODBAHIS5 AlarmData { get; set; }
        public Focas1.IODBPSD_1 Parameter { get; set; }
        public Focas1.IODBPSD_1 Parameter2 { get; set; }
        public Focas1.IODBPSD_1 Parameter3 { get; set; }
        public Focas1.ODBM CustomMacroVar { get; set; }
        public Focas1.ODBM CustomMacroVar2 { get; set; }
        public Focas1.ODBM CustomMacroVar3 { get; set; }
        public Focas1.ODBM CustomMacroVar4 { get; set; }
        public Focas1.ODBM CustomMacroVar5 { get; set; }
        public Focas1.ODBM OilTempMacro { get; set; } // 封裝 D2500
        public int prog_no { get; set; }
        public int blk_no { get; set; }
        public Focas1.OPMSG3 OperatorMsg { get; set; }
        public byte[] PMCbytes { get; set; } // = new byte[24]; PMCbytes = PMCbytes;
        public char[] execprog_data { get; set; } // = new char[200]; //execprog_data = execprog_data;
        public Focas1.ODBDY2_1 VariousData { get; set; }
        public Focas1.ODBSPLOAD SpindleData { get; set; }
        public Focas1.IODBTIME TimerData { get; set; }
        public Focas1.IODBTIME TimerData2 { get; set; }
        public int[] par6750 { get; set; }
        public Focas1.ODBSVLOAD ServoLoad { get; set; }
        public byte[] PMCbytesY { get; set; }
        public string teststring { get; set; }
        public string strConnectionError { get; set; }
        public byte[] cycleStart { get; set; }

        // public short OilTempRaw { get; set; }         // 原始 D2500 整數值 250709
        // public string OilTempString { get; set; }     // 顯示用格式化字串 "°C"


    };

    // Sql table format
    public struct SqlHistoryFormat
    {
        public int intHistoryID { get; set; }
        public bool boolHistoryID { get; set; }
        public int intMachineID { get; set; }
        public bool boolMachineID { get; set; }
        public int intStaffID { get; set; }
        public bool boolStaffID { get; set; }
        public string stringTime { get; set; }
        public bool boolTime { get; set; }
        public int intState { get; set; } // 0 : gray light  1 : green light  2 : yellow light  3 : red light 
        public bool boolState { get; set; }
        public float floatSpindleLoading { get; set; }
        public bool boolSpindleLoading { get; set; }
        public float floatSpindleSpeed { get; set; }
        public bool boolSpindleSpeed { get; set; }
        public float floatFeed { get; set; }
        public bool boolFeed { get; set; }
        public int intT_number { get; set; }
        public bool boolT_number { get; set; }
        public string stringProgramName { get; set; }
        public bool boolProgramName { get; set; }
        public int intBlklabel { get; set; }
        public bool boolBlklabel { get; set; }
        public int intPartscount { get; set; }
        public bool boolPartscount { get; set; }
        public int intPartstotal { get; set; }
        public bool boolPartstotal { get; set; }
        public int intPartsrequired { get; set; }
        public bool boolPartsrequired { get; set; }
        public int displayColor { get; set; }
    };

    public struct SqlAlarmFormat
    {
        public string stringAlarmID { get; set; }
        public string stringAlarmMsg { get; set; }
        public string stringAlmSecondaryID { get; set; }
    };

    public struct AlmMsgLast
    {
        public Focas1.ODBALMMSG2_data[] AlmMsg;
    };

    public struct OpMsgLast
    {
        public Focas1.OPMSG3_data[] OpMsg;
    };

    public struct AlmMsgEmail
    {
        public int MachineID;
        public string AlarmID;
        public string AlarmMsg;
        public string AlmSecondaryID;
        public string ProgramName;
        public int intBlklabel;
        public int intT_number;
        public string stringTime;
    };

    public struct MessageBoardItem
    {
        public string strNo;
        public string strAlarmed;
        public string strRecorddatetime;
        public string strAlarmdate;
        public string strAlarmtime;
        public DateTime dateTimeAlarmDateTime;
        public string strTitle;
        public string strText;
    };

    public struct UtilizationExcel
    {
        public string Machines;
        public string StartDate;
        public string EndDate;
        public string StartTime;
        public string EndTime;
        public string RestTime;
    };

    public partial class MainForm : Telerik.WinControls.UI.RadForm
    {
        private static List<object> lockList = new List<object>();
        private static object lock1 = new object();
        private static object lock2 = new object();
        private static object lock3 = new object();
        private static object lock4 = new object();
        private static object lock5 = new object();
        private static object lock6 = new object();
        private static object lock7 = new object();
        private static object lock8 = new object();

        //sql table declare
        List<SqlHistoryFormat> sqlHistory = new List<SqlHistoryFormat>();
        List<SqlHistoryFormat> sqlHistoryLast = new List<SqlHistoryFormat>();
        List<SqlAlarmFormat> sqlAlarm = new List<SqlAlarmFormat>();
        List<SqlAlarmFormat> sqlOPmsg = new List<SqlAlarmFormat>();

        List<SingletonInOut> singletonInOutLast = new List<SingletonInOut>();
        int[] OPmsgstate = new int[8];
        int[] OPmsgstateLast = new int[8] { 0, 0, 0, 0, 0, 0, 0, 0 };
        List<int> myStaffID = new List<int>();
        List<int> myStaffIDLast = new List<int>();

        List<int> runkeepfg = new List<int>();
        List<int> haltkeepfg = new List<int>();

        Focas1.ODBALMMSG2_data[] AlmMsg = new Focas1.ODBALMMSG2_data[10];
        string[] AlmMsgEncodedstr = new string[10];
        List<AlmMsgLast> almMsgLasts = new List<AlmMsgLast>();
        List<OpMsgLast> opMsgLasts = new List<OpMsgLast>();
        Focas1.OPMSG3_data[] OpMsg = new Focas1.OPMSG3_data[5];
        string[] OpMsgEncodedstr = new string[5];

        static string myPath = System.Environment.CurrentDirectory;

        Image imageIconMessageboardEnable;
        Image imageIconMessageboardDisable;


        Image[] imgDashboardLight_off = new Image[40];
        Image[] imgDashboardLight_on = new Image[40];

        private readonly string UserPhotoFilePath = "Pictures/Staffs/";

        Image[] imageMachinePictures = new Image[8]; // no use

        List<AlmMsgEmail> AlmMsgEmailList = new List<AlmMsgEmail>();
        BindingList<KeyValuePair<int, string>> _machineNamesByNum = new BindingList<KeyValuePair<int, string>>();
        Dictionary<int, string> _staffsById = new Dictionary<int, string>();

        UtilizationExcel utilizationExcel = new UtilizationExcel();
        List<double[]> utilizationExcelStatetime = new List<double[]>();
        //double[][] utilizationExcelStatetime ;
        //Task[] task;
        List<Task> task = new List<Task>();
        bool DeBugMode = false;

        int dashboard_servopageno = 0;
        int dashboard_spdlpageno = 0;
        int ipsetPanelPage = 0; //ip設定頁數

        Dictionary<string, string> stringDisplayDic = new Dictionary<string, string>();
        //----------------------3/14新增----------------------------------------------------------
        Dictionary<int, string> ipDic = new Dictionary<int, string>();
        Dictionary<int, Task> taskDic = new Dictionary<int, Task>();
        string strLanguageSelected = Settings.Default.Language;
        List<string> languagetypeList = new List<string> { };
        List<Machine> machines = new List<Machine>();
        List<IpPortSetting> ipSets = new List<IpPortSetting>();
        //List<Address> listIp = new List<Address>();
        static List<SingletonMach1> macList = new List<SingletonMach1>();
        //----------------------3/14新增----------------------------------------------------------
        private readonly string projectName = Assembly.GetEntryAssembly().GetName().Name;
        private readonly Dictionary<string, CultureInfo> Languages = new Dictionary<string, CultureInfo>
        {
            { "中文", new CultureInfo("zh-TW") },
            { "English", new CultureInfo("en") },
        };
        private const int stateNum = 5; 
        private CultureInfo culture;
        public CultureInfo Culture
        {
            get
            {
                if (culture == null)
                {
                    culture = Languages[Settings.Default.Language];
                }
                return culture;
            }
            set
            {
                if (value != culture)
                {
                    culture = value;
                    CultureChanged();
                    OnNotifyPropertyChanged("Culture");
                }
            }
        }
        private readonly decimal MACHINE_MAX_COUNT;
        readonly string IpXmlFile = "xml/IpParameters.xml";
        string Desktop, MyComputer;
        private readonly LogOutPanel logOutPanel;
        private readonly List<Image> _icons = new List<Image>();
        private readonly List<Image> _icons_off = new List<Image>();
        public MainForm()
        {

            //InitializeComponent();
            //this.Icon = new Icon("logo_r_optimized_32x32.ico");
            try
            {
                CultureInfo.CurrentUICulture = Languages[Settings.Default.Language];
                InitializeComponent();
                logOutPanel = new LogOutPanel();
                #region DataBinding
                BindingSource bs = new BindingSource(Languages, null);
                #region Culture相關
                logInPanel.DataBindings.Add(new Binding("Culture", this, "Culture"));
                logOutPanel.DataBindings.Add(new Binding("Culture", this, "Culture"));
                timePicker_utilStartTime.DataBindings.Add(new Binding("Culture", this, "Culture"));
                timePicker_utilEndTime.DataBindings.Add(new Binding("Culture", this, "Culture"));
                dateTimePicker_utilStartDate.DataBindings.Add(new Binding("Culture", this, "Culture"));
                dateTimePicker_utilEndDate.DataBindings.Add(new Binding("Culture", this, "Culture"));
                radDateTimePicker3.DataBindings.Add(new Binding("Culture", this, "Culture"));
                radDateTimePicker4.DataBindings.Add(new Binding("Culture", this, "Culture"));
                radDateTimePicker5.DataBindings.Add(new Binding("Culture", this, "Culture"));
                radDateTimePicker6.DataBindings.Add(new Binding("Culture", this, "Culture"));
                timeSpanPicker_utilRestTime.DataBindings.Add(new Binding("Culture", this, "Culture"));
                #endregion
                #region 機台名稱相關的下拉選單
                // 如果直接把所有元件的DataSource都設定為BindingList的話，只要有任何一個選單有選擇項目
                // 其餘的選單都會同步選擇該項目，所以要用獨立的BindingSource
                bs = new BindingSource(_machineNamesByNum, null);
                dropDownList_almHistory.DataSource = bs;
                dropDownList_almHistory.DisplayMember = "Value";
                dropDownList_almHistory.ValueMember = "Key";
                bs = new BindingSource(_machineNamesByNum, null);
                checkedDropDownList_almHistory.DataSource = bs;
                checkedDropDownList_almHistory.DisplayMember = "Value";
                checkedDropDownList_almHistory.ValueMember = "Key";
                bs = new BindingSource(_machineNamesByNum, null);
                dropDownList_util.DataSource = bs;
                dropDownList_util.DisplayMember = "Value";
                dropDownList_util.ValueMember = "Key";
                bs = new BindingSource(_machineNamesByNum, null);
                checkedDropDownList_util.DataSource = bs;
                checkedDropDownList_util.DisplayMember = "Value";
                checkedDropDownList_util.ValueMember = "Key";
                radioButton_perfMachine.CheckState = CheckState.Unchecked;
                radioButton_perfMachine.CheckState = CheckState.Checked;
                #endregion
                #endregion
                ThemeResolutionService.ApplicationThemeName = "FluentDark";

                label_version.Text = "V" + GetType().Assembly.GetName().Version.ToString(3);
                logInPanel.Account = Settings.Default.LastUser;

                DeBugMode = bool.Parse(ConfigurationManager.AppSettings["DeBugMode"].ToString());

                logOutPanel.LogOut += LoggedInOut;
                #region 機台數量
                FormNumberSetting form = new FormNumberSetting();
                if (form.ShowDialog() != DialogResult.OK)
                {
                    Environment.Exit(0);
                }
                Global.MachineCount = form.MachineCount;
                MACHINE_MAX_COUNT = form.MaxMachineNumber;
                CheckMachineCountFromSql();
                #endregion
                //進入登入頁面前畫面 開始
                Thread t = new Thread(new ThreadStart(StartForm));
                t.Start();
                int machineno;
                for (int i = 0; i < Global.MachineCount; i++)
                {
                    AddGlobal();
                    //建立ip的xml檔
                    //Address ipXmlFormat = new Address();
                    //ipXmlFormat.No = (i + 1);
                    //ipXmlFormat.Ip = "";
                    //ipXmlFormat.Port = 8193;
                    //listIp.Add(ipXmlFormat);

                    runkeepfg.Add(0);
                    haltkeepfg.Add(0);
                    myStaffID.Add(0);
                    myStaffIDLast.Add(0);

                    // 建立物件
                    sqlHistory.Add(new SqlHistoryFormat());
                    sqlHistoryLast.Add(new SqlHistoryFormat());
                    sqlAlarm.Add(new SqlAlarmFormat());
                    sqlOPmsg.Add(new SqlAlarmFormat());
                    almMsgLasts.Add(new AlmMsgLast());
                    opMsgLasts.Add(new OpMsgLast());
                    utilizationExcelStatetime.Add(new double[9]);
                }

                #region 讀取xml裡的ip和port
                try
                {
                    XDocument doc = XDocument.Load(IpXmlFile);
                    int machineNodeCount = doc.Root.Elements().Count();

                    if (machineNodeCount > Global.MachineCount)
                    {
                        // 移除多餘的elements
                        // 為避免xml中的機台編號可能有出錯(重複、空值)的狀況，所以利用index選擇移除的對象
                        doc.Root.Elements("Machine")
                                .Where((machineNode, index) =>
                                {
                                    if (index + 1 > Global.MachineCount)
                                    {
                                        return true;
                                    }
                                    return false;
                                })
                                .Select(x => x)
                                .Remove();
                        doc.Save(IpXmlFile);
                    }
                    else if (machineNodeCount < Global.MachineCount)
                    {
                        // 把不足的節點補上
                        for (int i = machineNodeCount; i < Global.MachineCount; i++)
                        {
                            doc.Root.Add(new XElement("Machine",
                                new XElement("No", i + 1),
                                new XElement("Ip"),
                                new XElement("Port", 8193)));
                        }
                        doc.Save(IpXmlFile);
                    }
                    // 機台數量正確後，讀取
                    // Root底下的element只有Machine，data代表的就是Machine element
                    doc.Root.Elements()
                            .Select((data, index) => new { data, index = Convert.ToInt16(index) })
                            .ToList()
                            .ForEach(set =>
                            {
                                ValidateAndWriteInAddress(set.index, set.data.Element("Ip").Value);
                                short port = 8193;
                                if (short.TryParse(set.data.Element("Port").Value, out port))
                                {
                                    Global.Ports[set.index] = port;
                                }
                            });
                }
                // 沒有xml時，新增一個有相應機台數量的xml
                catch (FileNotFoundException)
                {
                    List<XElement> elements = new List<XElement>();
                    for (int i = 0; i < Global.MachineCount; i++)
                    {
                        elements.Add(
                        new XElement("Machine",
                        new XElement("No", i + 1),
                        new XElement("Ip"),
                        new XElement("Port", 8193)));
                    }
                    XElement root = new XElement("Machines", elements);
                    root.Save(IpXmlFile, SaveOptions.None);
                }
                #endregion
                int jMax = Convert.ToInt32(Math.Ceiling((double)(Global.MachineCount) / 4));

                if (jMax > 2)
                {
                    pageMachineState.AutoScroll = true;
                    pageMachineState.AutoScrollMargin = new Size(10, 5);
                    pageMachineState.AutoScrollMinSize = new Size(5, 5);
                    pageMachineState.Size = new Size(1920, 194);
                }

                for (int machineNum = 1; machineNum <= Global.MachineCount; machineNum++)
                {
                    AddMachineControl(machineNum);
                    AddIpPortControl(machineNum - 1);
                    lockList.Add(new object());
                    macList.Add(SingletonMach1.GetInstance(machineNum - 1));
                }
                if (Global.MachineCount < MACHINE_MAX_COUNT)
                {
                    AddMachineStatus addMachineButton = new AddMachineStatus();
                    addMachineButton.addClick += AddMachine;
                    flowLayoutPanel_machineStatus.Controls.Add(addMachineButton);
                }

                XmlDocument xmlDoc = new XmlDocument();
                xmlDoc.Load("xml/XMLParameters.xml");
                XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Pagex");
                foreach (XmlNode node in xmlNodeList)
                {
                    if (node.SelectSingleNode("ItemString").InnerText == "radTimePicker1")
                    {
                        timePicker_utilStartTime.Value = DateTime.Parse(node.SelectSingleNode("ValueString").InnerText);
                    }
                    else if (node.SelectSingleNode("ItemString").InnerText == "radTimePicker2")
                    {
                        timePicker_utilEndTime.Value = DateTime.Parse(node.SelectSingleNode("ValueString").InnerText);
                    }
                    else if (node.SelectSingleNode("ItemString").InnerText == "radTimeSpanPicker1")
                    {
                        timeSpanPicker_utilRestTime.Value = TimeSpan.Parse(node.SelectSingleNode("ValueString").InnerText);
                    }
                }

                xmlNodeList = xmlDoc.SelectNodes("/Parameters/Email");
                Dictionary<string, Control> EmailControls = new Dictionary<string, Control>
                {
                    { "To", textBox20 },
                    { "CC", textBox21 },
                    { "Subject", textBox22 },
                    { "Username", textBox23 },
                    { "Password", textBox24 },
                    { "Port", textBox25 },
                    { "SMTP", textBox26 }
                };
                foreach (XmlNode node in xmlNodeList)
                {
                    Control control;
                    if (EmailControls.TryGetValue(node.SelectSingleNode("Item").InnerText, out control))
                        control.Text = node.SelectSingleNode("ValueString").InnerText;
                }

                xmlNodeList = xmlDoc.SelectNodes("/Parameters/Setting");
                Dictionary<string, Control> SettingControls = new Dictionary<string, Control>
                {
                    { "OutputDir", textBox_outputDirctory }
                };
                foreach (XmlNode node in xmlNodeList)
                {
                    Control control;
                    if (SettingControls.TryGetValue(node.SelectSingleNode("Item").InnerText, out control))
                        control.Text = node.SelectSingleNode("ValueString").InnerText;
                }

                for (int i = 0; i < Global.MachineCount; i++)
                {
                    Global.IsConnected[i] = false;

                }

                DeleteAndInsertOneIntoSqlHistoryRealTime(); // delete from [HistoryRealTime] and insert 8 rows into (one for each machine)

                CheckLastAndInsertRowsForTurnOnPCintoSqlTest(); //check and insert Row into sql for last time shutting down

                string[] iconNames =
                {
                    "statusView",
                    "alarmReview",
                    "statistics",
                    "information",
                    "autoAlarm",
                    "fileTransfer",
                    "ebook",
                    "set",
                };
                foreach (string iconName in iconNames)
                {
                    _icons.Add(ResizeImage(Image.FromFile($"Pictures/Icons/{iconName}.png"), 100, 100));
                    _icons_off.Add(ResizeImage(Image.FromFile($"Pictures/Icons/{iconName}_off.png"), 100, 100));
                }

                Stopwatch sw1 = new Stopwatch();
                Stopwatch sw2 = new Stopwatch();

                // endDate 和 startDate初始化順序不可調換，否則會出錯
                dateTimePicker_utilEndDate.Value = DateTime.Now.Date;
                dateTimePicker_utilStartDate.Value = DateTime.Now.Date;
                radDateTimePicker3.Value = DateTime.Now.Date;
                radDateTimePicker4.Value = DateTime.Now.Date;
                radDateTimePicker5.Value = DateTime.Now.Date;
                radDateTimePicker6.Value = DateTime.Now.Date;

                for (int i = 0; i < Global.MachineCount; i++)
                {
                    task.Add(new Task(ScanMachine, i, cts.Token));
                }

                for (int i = 0; i < Global.MachineCount; i++)
                {
                    task[i].Start();
                }

                for (int i = 0; i < Global.MachineCount; i++)
                {
                    machines[i].StateIndex = -1;
                }

                for (int i = 0; i < Global.MachineCount; i++)
                {
                    singletonInOutLast.Add(new SingletonInOut()
                    {
                        IsConnected = new bool(),
                        StatusInfo = new Focas1.ODBST(),
                        AlarmMsgs = new Focas1.ODBALMMSG2(),
                        hisno = new ushort(),
                        AlarmData = new Focas1.ODBAHIS5(),
                        Parameter = new Focas1.IODBPSD_1(),
                        Parameter2 = new Focas1.IODBPSD_1(),
                        Parameter3 = new Focas1.IODBPSD_1(),
                        CustomMacroVar = new Focas1.ODBM(),
                        prog_no = new int(),
                        blk_no = new int(),
                        OperatorMsg = new Focas1.OPMSG3(),
                        CustomMacroVar2 = new Focas1.ODBM(),
                        PMCbytes = new byte[24],
                        execprog_data = new char[200],
                        VariousData = new Focas1.ODBDY2_1(),
                        CustomMacroVar3 = new Focas1.ODBM(),
                        CustomMacroVar4 = new Focas1.ODBM(),
                        CustomMacroVar5 = new Focas1.ODBM(),
                        SpindleData = new Focas1.ODBSPLOAD(),
                        TimerData = new Focas1.IODBTIME(),
                        TimerData2 = new Focas1.IODBTIME(),
                        par6750 = new int[72],
                        ServoLoad = new Focas1.ODBSVLOAD(),
                        PMCbytesY = new byte[9],
                        cycleStart = new byte[9],
                        teststring = "",
                        strConnectionError = ""
                    });

                    singletonInOutLast[i].VariousData.pos.absolute = new int[32]; //210412 ? is this way correct?
                    singletonInOutLast[i].VariousData.pos.machine = new int[32];  //210412
                    singletonInOutLast[i].VariousData.pos.relative = new int[32]; //210412
                    singletonInOutLast[i].VariousData.pos.distance = new int[32]; //210412
                }

                for (int i = 0; i < 10; i++)
                {
                    AlmMsg[i] = new Focas1.ODBALMMSG2_data();
                    AlmMsgEncodedstr[i] = "";  //Porter 211014
                }
                for (int i = 0; i < Global.MachineCount; i++)
                {
                    var almMsgLastsStruct = almMsgLasts[i];
                    almMsgLastsStruct.AlmMsg = new Focas1.ODBALMMSG2_data[10];
                    for (int j = 0; j < 10; j++) almMsgLastsStruct.AlmMsg[j] = new Focas1.ODBALMMSG2_data();
                    almMsgLasts[i] = almMsgLastsStruct;
                }
                for (int i = 0; i < 5; i++)
                {
                    OpMsg[i] = new Focas1.OPMSG3_data();
                    OpMsgEncodedstr[i] = "";
                }
                for (int i = 0; i < Global.MachineCount; i++)
                {
                    var opMsgLastsStruct = opMsgLasts[i];
                    opMsgLastsStruct.OpMsg = new Focas1.OPMSG3_data[5];
                    for (int j = 0; j < 5; j++) opMsgLastsStruct.OpMsg[j] = new Focas1.OPMSG3_data();
                    opMsgLasts[i] = opMsgLastsStruct;
                }

                timer1.Enabled = true;

                AuthorityUpdate();
                string stringValue;
                for (int i = 0; i < Global.MachineCount; i++)
                {
                    machines[i].Image = "/Pictures/Machines/machine" + (i + 1).ToString() + ".bmp";
                }
                Thread.Sleep(5000);
                // read Staff Name
                using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                {
                    using (SqlCommand cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "SELECT * FROM [Staff] ORDER BY StaffID";
                        conn.Open();
                        SqlDataReader reader = cmd.ExecuteReader();
                        while (reader.Read())
                        {
                            _staffsById.Add(Convert.ToInt32(reader["StaffID"]), reader["Name"].ToString());
                        }
                        reader.Close();
                    }
                }
                chart_perf.Series.Clear();
                chart_perf.Series.Add("Target");
                chart_perf.Series.Add("Actual");
                ResourceManager rm = new ResourceManager(typeof(Resx.Performance.List));
                chart_perf.Series["Target"].LegendText = rm.GetString("expectedPartCount");
                chart_perf.Series["Actual"].LegendText = rm.GetString("actualPartCount");
                SetPageAlarmStateGridViewsHeaderTexts();

                rm = new ResourceManager(typeof(Resx.FileTransfer.Dialogs));
                Desktop = rm.GetString("desktop");
                MyComputer = rm.GetString("myComputer");

                CommandBarButton btn = new CommandBarButton();

                for (int i = 0; i < 40; i++)
                {
                    imgDashboardLight_off[i] = Image.FromFile("Pictures/Dashboard/0" + (i + 1).ToString() + ".png");
                    imgDashboardLight_on[i] = Image.FromFile("Pictures/Dashboard/0" + (i + 1).ToString() + "_on.png");
                }
                t.Abort();
            }
            catch (Exception e)
            {
                //MessageBox.Show(e.ToString());
                Task.Factory.StartNew(() =>
                {
                    MessageBox.Show("Size 3" + " Error.\r\n" + "Message : " + e.Message);
                });
            }
        }

        private void AddGlobal()
        {
            Global.MachineNames.Add("");
            Global.IPs.Add("");
            Global.Ports.Add(new int());
            Global.LibHndls.Add(new ushort());
            Global.IsConnected.Add(false);
            Global.SystemInfo.Add(new Focas1.ODBSYS());
            Global.SystemInfo2.Add(new Focas1.ODBSYSEX());
            Global.AxisNames.Add(new Focas1.ODBEXAXISNAME());
            Global.SpindleNames.Add(new Focas1.ODBEXAXISNAME());
            Global.ctrl_axname.Add(new string[32]);
            Global.spdl_axname.Add(new string[32]);
            for (int j = 0; j < 32; j++)
            {
                Global.ctrl_axname.Last()[j] = "";
                Global.spdl_axname.Last()[j] = "";
            }
            Global.EncodingStr.Add("Shift-JIS");
        }

        /// <summary>
        /// 在狀態監視畫面上新增機台控制項。
        /// </summary>
        /// <param name="machineNumber"></param>
        private void AddMachineControl(int machineNumber)
        {
            Machine machine = new Machine
            {
                Margin = new Padding(0, 0, 50, 20),
                Culture = Culture,
                Number = machineNumber
            };
            machine.almBtnClick += Machine_almButton_Click;
            machine.infoBtnClick += Machine_infoButton_Click;
            if (machineNumber % 4 == 0)
            {
                flowLayoutPanel_machineStatus.SetFlowBreak(machine, true); // 每4個換行
            }
            flowLayoutPanel_machineStatus.Controls.Add(machine);
            machines.Add(machine);
        }

        /// <summary>
        /// 在設定畫面上新增ip和port的控制項。
        /// </summary>
        /// <param name="id"></param>
        private void AddIpPortControl(int id)
        {
            IpPortSetting ipset = new IpPortSetting
            {
                Number = id + 1,
                IP = Global.IPs[id],
                Port = Global.Ports[id].ToString(),
                Name = string.Format("{0}", id + 1)
            };

            ipset.ConnectClick += IpSet_connectButton_Click;
            ipset.ValuesUpdated += UpdateIPAndPort;
            button_settingMachine.Click += ipset.ChangeGroupboxName;
            ipset.DataBindings.Add(new Binding("Culture", this, "Culture"));
            flowLayoutPanel_ip.Controls.Add(ipset);
            ipSets.Add(ipset);
        }

        /// <summary>
        /// 確認資料庫裡的機台個數，也重新整理Machine dataTable。
        /// </summary>
        private void CheckMachineCountFromSql()
        {
            using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
            {
                SqlCommand sqlCommand = new SqlCommand("SELECT COUNT(MachineID) FROM Machine", conn);
                conn.Open();
                SqlDataReader reader = sqlCommand.ExecuteReader();
                reader.Read();
                int storedMachineCount = reader.GetInt32(0);
                reader.Close();

                // 避免有機台被刪除造成機台編號不連貫的情況
                sqlCommand = new SqlCommand("dbo.usp_setting_refreshDataTable_Machine", conn)
                {
                    CommandType = CommandType.StoredProcedure
                };
                sqlCommand.ExecuteNonQuery();

                int countDiff = Global.MachineCount - storedMachineCount;
                for (int i = 0, j = 1; i < countDiff; i++, j++)
                {
                    sqlCommand = new SqlCommand($"INSERT INTO Machine(Name) VALUES('M{Global.MachineCount - countDiff + j}')", conn);
                    sqlCommand.ExecuteNonQuery();
                }
            }
        }

        public void StartForm()
        {
            Application.Run(new ShapedForm1());
        }

        private async void radPageView1_SelectedPageChanged(object sender, EventArgs e)
        {
            if (radPageView1.SelectedPage == pageFileTransfer)
            {
                // 清空所有相關 UI
                treeView_pc.Nodes.Clear();
                listView_pc.Items.Clear();
                treeView_nc.Nodes.Clear();
                listView_nc.Items.Clear();
                listView_nc.AllowDrop = false;
                textBox_nc.Text = "";
                textBox_pc.Text = "";

                #region PC
                TreeNode rootNode;
                try
                {
                    rootNode = new TreeNode
                    {
                        Tag = Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                        Text = Desktop,
                    };
                    treeView_pc.Nodes.Add(rootNode);
                    treeView_pc.SelectedNode = rootNode;

                    rootNode.Nodes.Add(new TreeNode
                    {
                        Tag = MyComputer,
                        Text = MyComputer,
                    });
                    // 取得桌面的所有資料夾
                    GetSubfolders_PC(rootNode);
                    // 取得所有桌面資料夾下的子資料夾
                    rootNode.Expand();
                }
                catch (Exception ex)
                {
                    string Msg = ex.Message;
                }
                #endregion

                #region NC
                rootNode = new TreeNode
                {
                    Tag = "Machines",
                    Text = "Machines"
                };
                treeView_nc.Nodes.Add(rootNode);
                MyTreeNode parentNode, node;
                ushort libHndl = 0;
                SynchronizationContext mainContext = SynchronizationContext.Current;
                treeView_nc.Cursor = Cursors.WaitCursor;
                await Task.Run(() =>
                {
                    for (int i = 0; i < Global.MachineCount; i++)
                    {
                        if (singletonInOutLast[i].IsConnected)
                        {
                            Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_allclibhndl3(Global.IPs[i], (ushort)Global.Ports[i], 1, out libHndl);
                            if (ret == Focas1.EW_OK)
                            {
                                // 機台
                                node = new MyTreeNode(Global.IPs[i], machines[i].Name.Replace("\r\n", " "));

                                mainContext.Send(obj => rootNode.Nodes.Add(node), null);
                                mainContext.Send(obj => node.EnsureVisible(), null);
                                parentNode = node;

                                Focas1.ODBPDFDRV oDBPDFDRV = new Focas1.ODBPDFDRV();
                                ret = (Focas1.focas_ret)Focas1.cnc_rdpdf_drive(libHndl, oDBPDFDRV);
                                int driveNum = oDBPDFDRV.max_num;
                                string[] driveNames = new string[16] { oDBPDFDRV.drive1, oDBPDFDRV.drive2, oDBPDFDRV.drive3, oDBPDFDRV.drive4,
                                                                                       oDBPDFDRV.drive5, oDBPDFDRV.drive6, oDBPDFDRV.drive7, oDBPDFDRV.drive8,
                                                                                       oDBPDFDRV.drive9, oDBPDFDRV.drive10, oDBPDFDRV.drive11, oDBPDFDRV.drive12,
                                                                                       oDBPDFDRV.drive13, oDBPDFDRV.drive14, oDBPDFDRV.drive15, oDBPDFDRV.drive16};
                                if (ret == Focas1.EW_OK)
                                {
                                    // 機台下的第一層資料夾
                                    for (int j = 0; j < driveNum; j++)
                                    {
                                        node = new MyTreeNode(parentNode, driveNames[j]);
                                        mainContext.Send(obj => parentNode.Nodes.Add(node), null);
                                        GetSubfolders_NC("//" + driveNames[j] + "/", node, mainContext);
                                    }
                                }
                            }
                        }
                    }

                });
                treeView_nc.Cursor = Cursors.Default;
                Focas1.cnc_freelibhndl(libHndl);
                #endregion

                if (Directory.Exists(selectedPath))
                {
                    setCurrentPath(selectedPath);
                }
                else
                {
                    setCurrentPath("home");
                }
            }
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
            string strFilePath = "C://Users/porte/source/repos/TelerikWinFormsApp5/Pictures/Staffs/";
            string strFileName = "Porter2";
            this.pageUser.Image = Image.FromFile($"{strFilePath}{strFileName}.bmp");
        }

        int tickcount = 0;


        private void timer1_Tick(object sender, EventArgs e)
        {
            //string[] strDisplay = new string[8]; // "", strDisplay2 = "", strDisplay3 = "", strDisplay4 = "", strDisplay5 = "", strDisplay6 = "", strDisplay7 = "", strDisplay8 = "";
            //string[] myretstring = new string[8];
            DateTime myDateTime = DateTime.Now;
            string sqlFormattedDate = myDateTime.ToString("yyyy-MM-dd HH:mm:ss.fff");
            SingletonMach1 singletonMach1 = null;
            try
            {
                for (int i = 0; i < Global.MachineCount; i++)
                {
                    var sqlHistoryStruct = sqlHistory[i];
                    sqlHistoryStruct.stringTime = sqlFormattedDate;
                    sqlHistory[i] = sqlHistoryStruct;
                } //sqlHistory[i].stringTime = sqlFormattedDate; 
                string strDisplay = "";
                string myretstring = "sw:";
                string qstring = "qc:";
                int[] Statetotal = new int[6] { 0, 0, 0, 0, 0, 0 };
                //for (int no = 0; no < Global.machineCount; no++)
                //{
                //    if (macList.Count >= Global.machineCount) break;
                //    macList.Add(SingletonMach1.GetInstance(no));

                //}

                SingletonInOut singletonInOut = new SingletonInOut();

                Queue<Focas1.ODBALMMSG2_data> AlmMsgQ = new Queue<Focas1.ODBALMMSG2_data>();
                Queue<Focas1.OPMSG3_data> OpMsgQ = new Queue<Focas1.OPMSG3_data>();


                

                if (tickcount >= 10)
                    tickcount = 0;
                tickcount++; //tickcount : 1~10



                Stopwatch sw = new Stopwatch();
                Stopwatch sw_total = new Stopwatch();
                sw_total.Start();


                // 抓狀態
                for (int i = 0; i < Global.MachineCount; i++)
                {
                    sw.Restart();
                    int qcount = 0;
                    int run_edge = 0; // 0 : not change  1 : rising edge  -1 : falling edge
                    int halt_edge = 0; // 0 : not change  1: rising edge    -1 : falling edge
                    int partstotal_edge = 0; // 0 : not change   1: rising

                    qcount = macList[i].singletonInOutQ.Count;//----3/14

                    for (int j = 0; j < qcount; j++)
                    {
                        //------------3/14-----------------------------------------------
                        lock (lock1)
                        {
                            singletonInOut = macList[i].singletonInOutQ.Dequeue();
                        }
                        //------------3/14-----------------------------------------------

                        if (singletonInOut.strConnectionError != "")
                        {
                            LogRecorder.WriteLog(singletonInOut.strConnectionError);
                        }

                        // 讀取油冷溫度 D2500
                        // ushort libHndl = Global.LibHndls[i];
                        // short d2500 = 0;
                        // byte[] buf = new byte[2];
                        // short ret = Focas1.pmc_rdpmcrng(libHndl, 9, 1, 100, 100, 10, buf);
                        // if (ret == Focas1.EW_OK)
                        // {
                        //     d2500 = (short)(buf[0] | (buf[1] << 8));

                        //     if (i == Global.selectedmachineno) // 只更新當前選中機台的畫面
                        //     {
                        //         label888.Text = $"{d2500} °C (0x{d2500:X4})";
                        //         radLinearGauge1.Value = d2500;
                        //     }

                        //     singletonInOut.OilTempRaw = d2500;
                        //     singletonInOut.OilTempString = $"{d2500} °C";
                        // }
                        // else
                        // {
                        //     string debug = "";
                        //     for (int k = 0; k < buf.Length; k++)
                        //     {
                        //         debug += $"buf[{k}] = 0x{buf[k]:X2}\n";
                        //     }
                        //     // MessageBox.Show(debug);
                        //      //MessageBox.Show($"讀取失敗，ret = {ret}");

                        //     if (i == Global.selectedmachineno)
                        //     {
                        //         label888.Text = "-- °C";
                        //         radLinearGauge1.Value = 0;
                        //     }

                        //     singletonInOut.OilTempRaw = -1;
                        //     singletonInOut.OilTempString = "-- °C";
                        // }


                        //int run_edge = 0; // 0 : not change  1 : rising edge  -1 : falling edge
                        //int halt_edge = 0; // 0 : not change  1: rising edge    -1 : falling edge
                        //int partstotal_edge = 0; // 0 : not change   1: rising
                        // parts count/total/required
                        var sqlHistoryStruct = sqlHistory[i];
                        sqlHistoryStruct.intPartscount = singletonInOut.Parameter.ldata;
                        sqlHistoryStruct.intPartstotal = singletonInOut.Parameter2.ldata;
                        sqlHistoryStruct.intPartsrequired = singletonInOut.Parameter3.ldata;
                        //sqlHistory[i] = sqlHistoryStruct;
                        // edge judge
                        /*----------------------fr Ross---------------------------*/
                        if ((singletonInOutLast[i].Parameter2.ldata + 1) == singletonInOut.Parameter2.ldata) partstotal_edge = 1;
                        if (singletonInOutLast[i].StatusInfo.run != 3 && singletonInOut.StatusInfo.run == 3 && partstotal_edge == 0)
                            run_edge = 1;
                        if (singletonInOutLast[i].StatusInfo.run == 3 && singletonInOut.StatusInfo.run != 3) run_edge = -1;
                        if (singletonInOutLast[i].StatusInfo.run != 2 && singletonInOut.StatusInfo.run == 2) halt_edge = 1;
                        if (singletonInOutLast[i].StatusInfo.run == 2 && singletonInOut.StatusInfo.run != 2) halt_edge = -1;
                        /*----------------------fr Ross---------------------------*/

                        /*----------------------fr Ross---------------------------*/
                        if (run_edge == 1)
                        {
                            //sqlHistory[i].intState = 1; // start
                            //runkeepfg[i] = 1;
                            haltkeepfg[i] = 0;
                        }
                        if (partstotal_edge == 1)
                        {
                            haltkeepfg[i] = 1;
                        }
                        /*----------------------fr Ross---------------------------*/


                        // status display
                        if (singletonInOut.IsConnected == false) // RGB triple lighter
                        {
                            sqlHistoryStruct = sqlHistory[i];
                            sqlHistoryStruct.intState = -1; // offline
                            sqlHistoryStruct.displayColor = -1;
                            runkeepfg[i] = 0;
                            haltkeepfg[i] = 0;

                        }
                        else
                        {
                            //if ((singletonInOut.oDBST.emergency != 0) || (singletonInOut.oDBST.alarm != 0))   // emergency or alarm
                            if ((singletonInOut.StatusInfo.emergency == 1) || (singletonInOut.StatusInfo.alarm != 0)
                                || (singletonInOut.OperatorMsg.msg1.data != string.Empty && singletonInOut.cycleStart[8] <= 64))   // emergency or alarm
                            {
                                if (singletonInOut.StatusInfo.alarm == 2)
                                {
                                    sqlHistoryStruct.intState = 1; // 1:運轉中 存進History Change
                                    sqlHistoryStruct.displayColor = 4; //顯示顏色 存進realtime
                                    runkeepfg[i] = 0;
                                    haltkeepfg[i] = 0;
                                }
                                else
                                {
                                    sqlHistoryStruct.intState = 3; //3:異警 存進History Change
                                    sqlHistoryStruct.displayColor = 3;// alm
                                    runkeepfg[i] = 0;
                                    haltkeepfg[i] = 0;
                                }
                            }
                            else
                            {
                                /*---------------------fr Ross-------------------------*/
                                if (singletonInOut.OperatorMsg.msg1.data != string.Empty
                                    && singletonInOut.StatusInfo.run == 3) //出現操作者訊息不為空
                                {
                                    if (singletonInOut.cycleStart[8] > 64)
                                    {
                                        sqlHistoryStruct.intState = 1; // 1:運轉中 存進History Change
                                        sqlHistoryStruct.displayColor = 4; //顯示顏色 存進realtime
                                    }
                                    else
                                    {
                                        sqlHistoryStruct.intState = 3; // 3:異警中 存進History Change
                                        sqlHistoryStruct.displayColor = 3; //顯示顏色 存進realtime
                                    }

                                }
                                else if (singletonInOut.StatusInfo.run == 2 || haltkeepfg[i] == 1) // halt
                                {
                                    sqlHistoryStruct.intState = 2; // halt
                                    sqlHistoryStruct.displayColor = 2; //顯示顏色 存進realtime

                                }
                                else if (singletonInOut.StatusInfo.run == 3)
                                {
                                    sqlHistoryStruct.intState = 1; // start
                                    sqlHistoryStruct.displayColor = 1; //顯示顏色 存進realtime
                                }
                                else
                                {
                                    sqlHistoryStruct.intState = 0;
                                    sqlHistoryStruct.displayColor = 0; //顯示顏色 存進realtime
                                }
                                /*--------------------fr Ross----------------------------*/
                            }
                        }
                        machines[i].StateIndex = sqlHistory[i].displayColor;

                        // alm status 
                        AlmMsg[0] = singletonInOut.AlarmMsgs.msg1; // originally declared the alm_msg is string and updated to byte , therefore add AlmMsgEncoded str 
                        AlmMsg[1] = singletonInOut.AlarmMsgs.msg2;
                        AlmMsg[2] = singletonInOut.AlarmMsgs.msg3;
                        AlmMsg[3] = singletonInOut.AlarmMsgs.msg4;
                        AlmMsg[4] = singletonInOut.AlarmMsgs.msg5;
                        AlmMsg[5] = singletonInOut.AlarmMsgs.msg6;
                        AlmMsg[6] = singletonInOut.AlarmMsgs.msg7;
                        AlmMsg[7] = singletonInOut.AlarmMsgs.msg8;
                        AlmMsg[8] = singletonInOut.AlarmMsgs.msg9;
                        AlmMsg[9] = singletonInOut.AlarmMsgs.msg10;

                        AlmMsgEncodedstr[0] = (AlmMsg[0].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[0].alm_msg).Split('\0')[0].ToString(); //Porter 211014 
                        AlmMsgEncodedstr[1] = (AlmMsg[1].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[1].alm_msg).Split('\0')[0].ToString();
                        AlmMsgEncodedstr[2] = (AlmMsg[2].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[2].alm_msg).Split('\0')[0].ToString();
                        AlmMsgEncodedstr[3] = (AlmMsg[3].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[3].alm_msg).Split('\0')[0].ToString();
                        AlmMsgEncodedstr[4] = (AlmMsg[4].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[4].alm_msg).Split('\0')[0].ToString();
                        AlmMsgEncodedstr[5] = (AlmMsg[5].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[5].alm_msg).Split('\0')[0].ToString();
                        AlmMsgEncodedstr[6] = (AlmMsg[6].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[6].alm_msg).Split('\0')[0].ToString();
                        AlmMsgEncodedstr[7] = (AlmMsg[7].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[7].alm_msg).Split('\0')[0].ToString();
                        AlmMsgEncodedstr[8] = (AlmMsg[8].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[8].alm_msg).Split('\0')[0].ToString();
                        AlmMsgEncodedstr[9] = (AlmMsg[9].alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsg[9].alm_msg).Split('\0')[0].ToString();


                        List<AlarmMsg> alarmMsg = new List<AlarmMsg>();
                        string AlarmMsgstring = "[";
                        for (int m = 0; m < 10; m++)
                        {
                            if (AlmMsg[m].alm_no != 0)
                            {
                                if (m != 0) AlarmMsgstring += ",";
                                //AlarmMsgstring += "[" + AlmMsg[m].alm_no.ToString() + "/" + AlmMsg[m].type.ToString() + "/" + AlmMsg[m].axis.ToString() + "," + AlmMsg[m].alm_msg.ToString() + "," + AlmMsg[m].msg_len.ToString() + "]";
                                //AlarmMsgstring += "[" + AlmMsg[m].alm_no.ToString() + "/" + AlmMsg[m].type.ToString() + "/" + AlmMsg[m].axis.ToString() + "," + AlmMsgEncodedstr[m] + "," + AlmMsg[m].msg_len.ToString() + "]"; // 211216
                                AlarmMsgstring += "[" + AlmMsg[m].alm_no.ToString() + "," + AlmMsgEncodedstr[m] + "," + AlmMsg[m].msg_len.ToString() + "]"; // 211216
                                //alarmMsg.Add(new AlarmMsg((i + 1).ToString(), AlmMsg[m].alm_no.ToString() + "/" + AlmMsg[m].type.ToString() + "/" + AlmMsg[m].axis.ToString(), AlmMsg[m].alm_msg.ToString(), AlmMsg[m].msg_len.ToString()));
                                //alarmMsg.Add(new AlarmMsg((i + 1).ToString(), AlmMsg[m].alm_no.ToString() + "/" + AlmMsg[m].type.ToString() + "/" + AlmMsg[m].axis.ToString(), AlmMsgEncodedstr[m], AlmMsg[m].msg_len.ToString())); // 211216
                                alarmMsg.Add(new AlarmMsg((i + 1).ToString(), AlmMsg[m].alm_no.ToString(), AlmMsgEncodedstr[m], AlmMsg[m].msg_len.ToString())); // 211216

                            }
                        }
                        AlarmMsgstring += "]"; //old data type
                        string alarmMsgStrJson = Newtonsoft.Json.JsonConvert.SerializeObject(alarmMsg); //new data type



                        for (int k = 0; k < 10; k++) // new
                        {
                            int samefg = 0;
                            for (int kk = 0; kk < 10; kk++) // last
                            {
                                if (almMsgLasts[i].AlmMsg[kk].alm_no == AlmMsg[k].alm_no) // just alm_no is ok ? there are still axis/type/....
                                {
                                    samefg = 1;
                                    break;
                                }
                            }
                            if (samefg == 0 && AlmMsg[k].alm_no != 0)
                            {
                                AlmMsgQ.Enqueue(AlmMsg[k]);
                            }
                        }

                        AlmMsg.CopyTo(almMsgLasts[i].AlmMsg, 0);

                        // tool number
                        string strVal1;

                        strVal1 = string.Format("{0:d9}", Math.Abs(singletonInOut.CustomMacroVar.mcr_val));
                        if (0 < singletonInOut.CustomMacroVar.dec_val) strVal1 = strVal1.Insert(9 - singletonInOut.CustomMacroVar.dec_val, ".");
                        if (singletonInOut.CustomMacroVar.mcr_val < 0) strVal1 = "-" + strVal1;
                        sqlHistoryStruct.intT_number = (int)Convert.ToDouble(strVal1);

                        // blk_no/prog_no 
                        sqlHistoryStruct.intBlklabel = singletonInOut.blk_no;
                        if (singletonInOut.prog_no == -1) sqlHistoryStruct.stringProgramName = "MDI";
                        else sqlHistoryStruct.stringProgramName = singletonInOut.prog_no.ToString();
                        //sqlHistory[i].stringProgramName = singletonInOut.prog_no.ToString();

                        sqlHistory[i] = sqlHistoryStruct;
                        // cnc login user 
                        string strVal2;
                        strVal2 = string.Format("{0:d9}", Math.Abs(singletonInOut.CustomMacroVar2.mcr_val));
                        if (0 < singletonInOut.CustomMacroVar2.dec_val) strVal2 = strVal2.Insert(9 - singletonInOut.CustomMacroVar2.dec_val, ".");
                        if (singletonInOut.CustomMacroVar2.mcr_val < 0) strVal2 = "-" + strVal2;

                        myStaffID[i] = (int)Convert.ToDouble(strVal2);

                        // op message
                        OpMsg[0] = singletonInOut.OperatorMsg.msg1;
                        OpMsg[1] = singletonInOut.OperatorMsg.msg2;
                        OpMsg[2] = singletonInOut.OperatorMsg.msg3;
                        OpMsg[3] = singletonInOut.OperatorMsg.msg4;
                        OpMsg[4] = singletonInOut.OperatorMsg.msg5;
                        //OpMsgEncodedstr[0] = System.Text.Encoding.GetEncoding(Global.EncodingStr[i]).GetString(OpMsg[0].data).Split('\0')[0].ToString();  //Porter 211014 

                        List<AlarmMsg> operatorMsg = new List<AlarmMsg>();
                        string OpMsgstring = "[";
                        for (int n = 0; n < 5; n++)
                        {
                            if (OpMsg[n].datano != 0 && OpMsg[n].datano != -1)
                            {
                                if (n != 0) OpMsgstring += ",";
                                //OpMsgstring += "[" + OpMsg[n].datano.ToString() + "/" + OpMsg[n].type.ToString() + "," + OpMsg[n].data.ToString() + "," + OpMsg[n].char_num.ToString() + "]";
                                //operatorMsg.Add(new AlarmMsg((i + 1).ToString(), OpMsg[n].datano.ToString() + "/" + OpMsg[n].type.ToString(), OpMsg[n].data.ToString(), OpMsg[n].char_num.ToString()));
                                OpMsgstring += "[" + OpMsg[n].datano.ToString() + "," + OpMsg[n].data.ToString() + "," + OpMsg[n].char_num.ToString() + "]"; // 211216
                                operatorMsg.Add(new AlarmMsg((i + 1).ToString(), OpMsg[n].datano.ToString(), OpMsg[n].data.ToString(), OpMsg[n].char_num.ToString())); // 211216

                            }
                        }
                        OpMsgstring += "]"; //old data type
                        string operatorMsgStrJson = Newtonsoft.Json.JsonConvert.SerializeObject(operatorMsg); //new data type


                        for (int k = 0; k < 5; k++) // new
                        {
                            int samefg = 0;
                            for (int kk = 0; kk < 5; kk++) // last
                            {
                                if (opMsgLasts[i].OpMsg[kk].datano == OpMsg[k].datano) // just datano is ok ? there are still axis/type/....
                                {
                                    samefg = 1;
                                    break;
                                }
                            }
                            if (samefg == 0 && OpMsg[k].datano != 0 && OpMsg[k].datano != -1) //what -1 means
                            {
                                OpMsgQ.Enqueue(OpMsg[k]);
                            }
                        }

                        OpMsg.CopyTo(opMsgLasts[i].OpMsg, 0);

                        //dashboard 
                        string dashboardjson = "";
                        string[] strAxisName = new string[5] { "X", "Y", "Z", "B", "C" };
                        string[] strCurPos = new string[5] { "0.000", "0.000", "0.000", "0.000", "0.000" };
                        string[] strResPos = new string[5] { "0.000", "0.000", "0.000", "0.000", "0.000" };
                        string[] strWpPos = new string[5] { "0.000", "0.000", "0.000", "0.000", "0.000" };
                        string[] strRPos = new string[5] { "0.000", "0.000", "0.000", "0.000", "0.000" };
                        string strProgramContent = "";
                        string[] strProcessInfo = new string[7] { "0", "0", "0", "0", "0", "0","0" };
                        string[] strAxisLoad = new string[5] { "0", "0", "0", "0", "0" };
                        string strSpindleLoad = "0";
                        string[] strGaugeValue = new string[3] { "0", "0", "0" };
                        string strModeSelect = "0"; // 1 ~ 7
                        string strModeName = "0";
                        string strPrgnum = "0";
                        string strSeqnum = "0";
                        string[] strSignals = new string[33] { "0", "0", "0", "0", "0", "0", "0", "0", "0", "0",
                                                               "0", "0", "0", "0", "0", "0", "0", "0", "0", "0",
                                                               "0", "0", "0", "0", "0", "0", "0", "0", "0", "0",
                                                               "0", "0", "0"}; // 33

                        if (sqlHistory[i].intState != -1)
                        {
                            // if (i == Global.selectedmachineno)
                            // {
                            //     label888.Text = singletonInOutLast[i].OilTempString;
                            //     radLinearGauge1.Value = singletonInOutLast[i].OilTempRaw;
                            // }

                            //dashboard axis name , pos
                            if (singletonInOut.ServoLoad.svload1.name == 0)
                            {
                                strAxisName[0] = "";
                                strCurPos[0] = "";
                                strWpPos[0] = "";
                                strResPos[0] = "";
                                strRPos[0] = "";
                            }
                            else
                            {
                                strAxisName[0] = ((char)singletonInOut.ServoLoad.svload1.name).ToString();
                                strCurPos[0] = ((double)singletonInOut.VariousData.pos.absolute[0] / 1000).ToString();
                                strWpPos[0] = ((double)singletonInOut.VariousData.pos.machine[0] / 1000).ToString();
                                strResPos[0] = ((double)singletonInOut.VariousData.pos.distance[0] / 1000).ToString();
                                strRPos[0] = ((double)singletonInOut.VariousData.pos.relative[0] / 1000).ToString();
                            }
                            if (singletonInOut.ServoLoad.svload2.name == 0)
                            {
                                strAxisName[1] = "";
                                strCurPos[1] = "";
                                strWpPos[1] = "";
                                strResPos[1] = "";
                                strRPos[1] = "";
                            }
                            else
                            {
                                strAxisName[1] = ((char)singletonInOut.ServoLoad.svload2.name).ToString();
                                strCurPos[1] = ((double)singletonInOut.VariousData.pos.absolute[1] / 1000).ToString();
                                strWpPos[1] = ((double)singletonInOut.VariousData.pos.machine[1] / 1000).ToString();
                                strResPos[1] = ((double)singletonInOut.VariousData.pos.distance[1] / 1000).ToString();
                                strRPos[1] = ((double)singletonInOut.VariousData.pos.relative[1] / 1000).ToString();
                            }
                            if (singletonInOut.ServoLoad.svload3.name == 0)
                            {
                                strAxisName[2] = "";
                                strCurPos[2] = "";
                                strWpPos[2] = "";
                                strResPos[2] = "";
                                strRPos[2] = "";
                            }
                            else
                            {
                                strAxisName[2] = ((char)singletonInOut.ServoLoad.svload3.name).ToString();
                                strCurPos[2] = ((double)singletonInOut.VariousData.pos.absolute[2] / 1000).ToString();
                                strWpPos[2] = ((double)singletonInOut.VariousData.pos.machine[2] / 1000).ToString();
                                strResPos[2] = ((double)singletonInOut.VariousData.pos.distance[2] / 1000).ToString();
                                strRPos[2] = ((double)singletonInOut.VariousData.pos.relative[2] / 1000).ToString();
                            }
                            if (singletonInOut.ServoLoad.svload4.name == 0)
                            {
                                strAxisName[3] = "";
                                strCurPos[3] = "";
                                strWpPos[3] = "";
                                strResPos[3] = "";
                                strRPos[3] = "";
                            }
                            else
                            {
                                strAxisName[3] = ((char)singletonInOut.ServoLoad.svload4.name).ToString();
                                strCurPos[3] = ((double)singletonInOut.VariousData.pos.absolute[3] / 1000).ToString();
                                strWpPos[3] = ((double)singletonInOut.VariousData.pos.machine[3] / 1000).ToString();
                                strResPos[3] = ((double)singletonInOut.VariousData.pos.distance[3] / 1000).ToString();
                                strRPos[3] = ((double)singletonInOut.VariousData.pos.relative[3] / 1000).ToString();
                            }
                            if (singletonInOut.ServoLoad.svload5.name == 0)
                            {
                                strAxisName[4] = "";
                                strCurPos[4] = "";
                                strWpPos[4] = "";
                                strResPos[4] = "";
                                strRPos[4] = "";
                            }
                            else
                            {
                                strAxisName[4] = ((char)singletonInOut.ServoLoad.svload5.name).ToString();
                                strCurPos[4] = ((double)singletonInOut.VariousData.pos.absolute[4] / 1000).ToString();
                                strWpPos[4] = ((double)singletonInOut.VariousData.pos.machine[4] / 1000).ToString();
                                strResPos[4] = ((double)singletonInOut.VariousData.pos.distance[4] / 1000).ToString();
                                strRPos[4] = ((double)singletonInOut.VariousData.pos.relative[4] / 1000).ToString();
                            }

                            //dashboard executing program
                            string strbuf = new string(singletonInOut.execprog_data);
                            strProgramContent = strbuf.Replace("\n", "\r\n").TrimEnd('\0');
                            //dashboard M S F
                            string strMVal;
                            int intM = 0;
                            strMVal = string.Format("{0:d9}", Math.Abs(singletonInOut.CustomMacroVar3.mcr_val));
                            if (0 < singletonInOut.CustomMacroVar3.dec_val) strMVal = strMVal.Insert(9 - singletonInOut.CustomMacroVar3.dec_val, ".");
                            if (singletonInOut.CustomMacroVar3.mcr_val < 0) strMVal = "-" + strMVal;
                            intM = (int)Convert.ToDouble(strMVal);
                            strProcessInfo[0] = intM.ToString();

                            string strSVal;
                            int intS = 0;
                            strSVal = string.Format("{0:d9}", Math.Abs(singletonInOut.CustomMacroVar4.mcr_val));
                            if (0 < singletonInOut.CustomMacroVar4.dec_val) strSVal = strSVal.Insert(9 - singletonInOut.CustomMacroVar4.dec_val, ".");
                            if (singletonInOut.CustomMacroVar4.mcr_val < 0) strSVal = "-" + strSVal;
                            intS = (int)Convert.ToDouble(strSVal);
                            strProcessInfo[1] = intS.ToString();

                            string strFVal;
                            int intF = 0;
                            strFVal = string.Format("{0:d9}", Math.Abs(singletonInOut.CustomMacroVar5.mcr_val));
                            if (0 < singletonInOut.CustomMacroVar5.dec_val) strFVal = strFVal.Insert(9 - singletonInOut.CustomMacroVar5.dec_val, ".");
                            if (singletonInOut.CustomMacroVar5.mcr_val < 0) strFVal = "-" + strFVal;
                            intF = (int)Convert.ToDouble(strFVal);
                            strProcessInfo[2] = intF.ToString();

                            // 250710 油冷顯示
                            string strOilTemp = "-- °C";
                            double temp = 0.0;
                            bool isValidOilTemp = false;  // 判斷是否為有效油溫

                            if (Global.OilTempDict.ContainsKey(i))
                            {
                                var oilTemp = Global.OilTempDict[i];

                                if (oilTemp.mcr_val != -1)
                                {
                                    temp = oilTemp.mcr_val / Math.Pow(10, oilTemp.dec_val);
                                    strOilTemp = temp.ToString("0.0");
                                    isValidOilTemp = true;  // 有效值
                                }
                            }

                            // 寫入 資料庫processInfo 裡
                            strProcessInfo[6] = isValidOilTemp ? strOilTemp : "--";

                            if (i == Global.selectedmachineno)
                            {
                                if (isValidOilTemp)
                                {
                                    label888.Text = strOilTemp + " °C";
                                    radLinearGauge1.Value = (int)temp;
                                    label888.Visible = true;
                                    radLinearGauge1.Visible = true;
                                    label887.Visible = true;
                                }
                                else
                                {
                                    label888.Visible = false;
                                    radLinearGauge1.Visible = false;
                                    label887.Visible = false;
                                }
                            }
                            // 250710 油冷顯示 結束

                            int H = 0, M = 0, S = 0; // 211208 Porter
                            H = (int)Math.Floor((double)singletonInOut.par6750[2] / 60);
                            M = singletonInOut.par6750[2] % 60;
                            S = (int)Math.Floor((double)singletonInOut.par6750[1] / 1000);
                            //strProcessInfo[4] = H.ToString() + ":" + M.ToString("00") + ":" + S.ToString("00") + ";\r\n";
                            strProcessInfo[4] = H.ToString() + " H " + M.ToString("00") + " M " + S.ToString("00") + " S;\r\n"; //211216

                            //bytes = BitConverter.GetBytes(singletonInOut.iODBTIME_2.minute);
                            //newbytes = new byte[] { bytes[3], bytes[2], bytes[1], bytes[0] };
                            //Minute = BitConverter.ToInt32(newbytes, 0);

                            //bytes = BitConverter.GetBytes(singletonInOut.iODBTIME_2.msec);
                            //newbytes = new byte[] { bytes[3], bytes[2], bytes[1], bytes[0] };
                            //Msec = BitConverter.ToInt32(newbytes, 0);

                            //strProcessInfo[5] = Minute.ToString() + ":" + Msec.ToString() + ";\r\n";

                            //H = (int)Math.Floor((double)singletonInOut.iODBTIME_2.minute / 60); // removed at 211208
                            //M = singletonInOut.iODBTIME_2.minute % 60;
                            //S = (int)Math.Floor((double)singletonInOut.iODBTIME_2.msec / 1000);
                            //strProcessInfo[5] = H.ToString() + ":" + M.ToString("00") + ":" + S.ToString("00") + ";\r\n"; // on 31iHMI

                            H = (int)Math.Floor((double)singletonInOut.par6750[8] / 60); // 211208 Porter
                            M = singletonInOut.par6750[8] % 60;
                            S = (int)Math.Floor((double)singletonInOut.par6750[7] / 1000);
                            //strProcessInfo[5] = H.ToString() + ":" + M.ToString("00") + ":" + S.ToString("00") + ";\r\n"; // on 31iHMI
                            strProcessInfo[5] = H.ToString() + " H " + M.ToString("00") + " M " + S.ToString("00") + " S;\r\n"; // on 31iHMI // 211216

                            //int hour = (int)Math.Ceiling((double)(Minute / 60));
                            //int minute = Minute - (hour * 60);
                            //double msec = (double)(Msec) / 1000;
                            //strProcessInfo[4] = singletonInOut.iODBTIME_1.minute.ToString() + ":" + singletonInOut.iODBTIME_1.msec.ToString() + ";\r\n";
                            //strProcessInfo[5] = singletonInOut.iODBTIME_2.minute.ToString() + ":" + singletonInOut.iODBTIME_2.msec.ToString() + ";\r\n";

                            //WK current
                            //strProcessInfo[3] =
                            //dashboard spindle load
                            strSpindleLoad = singletonInOut.SpindleData.spload1.spload.data.ToString();
                            //dashboard servo load
                            strAxisLoad[0] = (singletonInOut.ServoLoad.svload1.name == 0) ? "" : singletonInOut.ServoLoad.svload1.data.ToString();
                            strAxisLoad[1] = (singletonInOut.ServoLoad.svload2.name == 0) ? "" : singletonInOut.ServoLoad.svload2.data.ToString();
                            strAxisLoad[2] = (singletonInOut.ServoLoad.svload3.name == 0) ? "" : singletonInOut.ServoLoad.svload3.data.ToString();
                            strAxisLoad[3] = (singletonInOut.ServoLoad.svload4.name == 0) ? "" : singletonInOut.ServoLoad.svload4.data.ToString();
                            strAxisLoad[4] = (singletonInOut.ServoLoad.svload5.name == 0) ? "" : singletonInOut.ServoLoad.svload5.data.ToString();

                            int aut = singletonInOut.StatusInfo.aut;
                            switch (aut)
                            {
                                case 0:
                                    strModeName = "MDI";
                                    break;
                                case 1:
                                    //strModeName = "AUTO";
                                    strModeName = "MEM";
                                    break;
                                case 2:
                                    strModeName = "****";
                                    break;
                                case 3:
                                    strModeName = "EDIT";
                                    break;
                                case 4:
                                    //strModeName = "HANDLE";
                                    strModeName = "HND";
                                    break;
                                case 5:
                                    strModeName = "JOG";
                                    break;
                                case 6:
                                    strModeName = "TEACH";
                                    break;
                                case 7:
                                    strModeName = "TEACH";
                                    break;
                                case 8:
                                    strModeName = "INC";
                                    break;
                                case 9:
                                    strModeName = "REF";
                                    break;
                                case 10:
                                    //strModeName = "REMOTE";
                                    strModeName = "RMT";
                                    break;
                                default:
                                    strModeName = "---";
                                    break;
                            };

                            strPrgnum = singletonInOut.VariousData.prgnum.ToString("0000");
                            strSeqnum = singletonInOut.VariousData.seqnum.ToString();

                            //dashboard io
                            var bits = new BitArray(singletonInOut.PMCbytes);
                            var bitsY = new BitArray(singletonInOut.PMCbytesY);
                            string[] strbits = new string[bits.Length];
                            for (int k = 0; k < bits.Length; k++) strbits[k] = (bits[k] == true) ? "1" : "0";
                            string[] strbitsY = new string[bitsY.Length];
                            for (int k = 0; k < bitsY.Length; k++) strbitsY[k] = (bitsY[k] == true) ? "1" : "0";

                            int intdashboardMode = 0;
                            if (bits[172] == true) intdashboardMode += 1;
                            if (bits[173] == true) intdashboardMode += 2;
                            if (bits[174] == true) intdashboardMode += 4;
                            strModeSelect = intdashboardMode.ToString();


                            //dashboardArea1(bits[80], bits[81], bits[74], bits[72], bits[82], bits[75], bits[73], bits[83]);
                            //dashboardArea2(bits[89], bits[91], bits[88], bits[90]);
                            //dashboardArea3(bits[76], bits[77], bits[87], bits[78], bits[86], bits[84], bits[85], bits[94], bits[93]); // second bits[84] is wrong , second 84 changed to 85
                            //dashboardArea4(bits[69], bits[66], bits[70], bits[71], bits[65], bits[79], bitsY[6], bits[67], bits[68], bits[64], bits[92], bits[95]); // second bits[79] is wrong, second 79 changed to Y6

                            //string[] strmySignals = new string[33] { strbits[80], strbits[81], strbits[73], strbits[74], strbits[72],strbits[75], strbits[83], strbits[82],
                            //                                     strbits[88], strbits[89], strbits[90], strbits[91],
                            //                                     strbits[87], strbits[71], strbits[93], strbits[76], strbits[78], strbits[84], strbits[86], "0", strbits[94],
                            //                                     strbits[69], strbits[68], strbits[65], strbits[66], strbits[92], strbits[64], strbits[79], strbits[70], "0", strbits[71], strbits[67], strbits[95]}; // 33
                            string[] strmySignals = new string[33] { strbits[80], strbits[81], strbits[74], strbits[72], strbits[82], strbits[75], strbits[73], strbits[83],
                                                                     strbits[89], strbits[91], strbits[88], strbits[90],
                                                                     strbits[76], strbits[77], strbits[87], strbits[78], strbits[86], strbits[84], strbits[85], strbits[94], strbits[93],
                                                                     strbits[69], strbits[66], strbits[70], strbits[71], strbits[65], strbits[79], strbitsY[69], strbits[67], strbits[68], strbits[64], strbits[92], strbits[95]}; // 33

                                             

                            ////dashboard override
                            int intdashboardFeedRateOverride = 0;
                            if (bits[152] == false) intdashboardFeedRateOverride += 1;
                            if (bits[153] == false) intdashboardFeedRateOverride += 2;
                            if (bits[154] == false) intdashboardFeedRateOverride += 4;
                            if (bits[155] == false) intdashboardFeedRateOverride += 8;
                            if (bits[156] == false) intdashboardFeedRateOverride += 16;
                            strGaugeValue[0] = (intdashboardFeedRateOverride * 10).ToString();
                            //strGaugeValue[0] = (float)(intdashboardFeedRateOverride * 10);

                            int intdashboardRapidRateOverride = 0;
                            if (bits[157] == false) intdashboardRapidRateOverride += 1;
                            if (bits[158] == false) intdashboardRapidRateOverride += 2;
                            if (intdashboardRapidRateOverride == 3) intdashboardRapidRateOverride = 4;
                            strGaugeValue[1] = (intdashboardRapidRateOverride * 25).ToString();

                            int intdashboardSpindleRateOverride = 0;
                            if (bits[168] == false) intdashboardSpindleRateOverride += 1;
                            if (bits[169] == false) intdashboardSpindleRateOverride += 2;
                            if (bits[170] == false) intdashboardSpindleRateOverride += 4;
                            strGaugeValue[2] = (intdashboardSpindleRateOverride * 10 + 50).ToString();

                            // from Al
                            DashBoard dashboard = new DashBoard();
                            dashboard.AxisName = new Dictionary<string, string>() { { "First", strAxisName[0] }, { "Second", strAxisName[1] }, { "Third", strAxisName[2] }, { "Fourth", strAxisName[3] }, { "Fifth", strAxisName[4] } };
                            dashboard.CurPos = new CoordinatePos(strCurPos[0], strCurPos[1], strCurPos[2], strCurPos[3], strCurPos[4]);
                            dashboard.ResPos = new CoordinatePos(strResPos[0], strResPos[1], strResPos[2], strResPos[3], strResPos[4]);
                            dashboard.WpPos = new CoordinatePos(strWpPos[0], strWpPos[1], strWpPos[2], strWpPos[3], strWpPos[4]);
                            dashboard.RPos = new CoordinatePos(strRPos[0], strRPos[1], strRPos[2], strRPos[3], strRPos[4]);
                            dashboard.ProgramContent = strProgramContent;
                            dashboard.ProcessInfo = new Dictionary<string, string>() { { "M", strProcessInfo[0] }, { "S", strProcessInfo[1] }, { "FC", strProcessInfo[2] }, { "WkCurrent", strProcessInfo[3] }, { "RunTime", strProcessInfo[4] }, { "CycleTime", strProcessInfo[5] } ,{ "OilTemp", strProcessInfo[6] } }; // , { "OilTemp", singletonInOut.oilMacro }
                            dashboard.AxisLoad = new CoordinatePos(strAxisLoad[0], strAxisLoad[1], strAxisLoad[2], strAxisLoad[3], strAxisLoad[4]);
                            dashboard.SpindleLoad = strSpindleLoad;
                            dashboard.GaugeValue = new Dictionary<string, string>() { { "FEEDRATE", strGaugeValue[0] }, { "RAPID", strGaugeValue[1] }, { "SPINDLE", strGaugeValue[2] } };
                            dashboard.ModeSelect = strModeSelect; // 1 ~ 7
                            dashboard.ModeName = strModeName;
                            dashboard.Prgnum = strPrgnum;
                            dashboard.Seqnum = strSeqnum;
                            dashboard.Signals = new List<string>(strmySignals.ToList());
                            //dashboard.ProcessInfo["OilTemp"] = strOilTemp;
                            //轉成JSON格式, 須在Web.config中設中MaxJsonLength
                            string json = JsonConvert.SerializeObject(dashboard);
                            dashboardjson = json;
                            ////dashboard machine name
                            //Control[] controls = new Control[8] { radLabel57, radLabel58, radLabel60, radLabel61, radLabel62, radLabel63, radLabel64, radLabel65 };
                            //label300.Text = machines[selectedmachineno].machineName; no use

                        }


                        // sql update
                        // sql 0 insert History

                        // 更新History_RealTime
                        using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                        {
                            using (SqlCommand cmd = conn.CreateCommand())
                            {
                                #region cmd text & parameters
                                cmd.CommandText = "UPDATE History_RealTime " +
                                    "SET StaffID = @StaffID," +
                                    "Time = @Time, " +
                                    "State = @State, " +
                                    "SpindleLoading = @SpindleLoading, " +
                                    "T_Number = @T_Number, " +
                                    "[Program Name] = @ProgramName, " +
                                    "[Blk label] = @Blklabel, " +
                                    "[Parts count] = @Partscount, " +
                                    "[Parts total] = @Partstotal, " +
                                    "[Parts required] = @Partsrerquired, " +
                                    "IP = @IP, " +
                                    "Dashboard = @Dashboard, " +
                                    "AlarmMsg = @AlarmMsg, " +
                                    "OperatorMsg = @OperatorMsg " +
                                    "WHERE MachineID = @MachineID";
                                cmd.Parameters.AddWithValue("@StaffID", myStaffID[i]);
                                cmd.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime);
                                cmd.Parameters.AddWithValue("@State", sqlHistory[i].displayColor);
                                cmd.Parameters.AddWithValue("@SpindleLoading", sqlHistory[i].floatSpindleLoading);
                                cmd.Parameters.AddWithValue("@T_Number", sqlHistory[i].intT_number);
                                cmd.Parameters.AddWithValue("@ProgramName", sqlHistory[i].stringProgramName ?? "");
                                cmd.Parameters.AddWithValue("@Blklabel", sqlHistory[i].intBlklabel);
                                cmd.Parameters.AddWithValue("@Partscount", sqlHistory[i].intPartscount);
                                cmd.Parameters.AddWithValue("@Partstotal", sqlHistory[i].intPartstotal);
                                cmd.Parameters.AddWithValue("@Partsrerquired", sqlHistory[i].intPartsrequired);
                                cmd.Parameters.AddWithValue("@IP", Global.IPs[i]);
                                cmd.Parameters.AddWithValue("@Dashboard", dashboardjson);
                                cmd.Parameters.AddWithValue("@AlarmMsg", alarmMsgStrJson);
                                cmd.Parameters.AddWithValue("@OperatorMsg", operatorMsgStrJson);
                                cmd.Parameters.AddWithValue("@MachineID", i + 1);
                                #endregion
                                conn.Open();
                                cmd.ExecuteNonQuery();
                            }
                        }
                        //// sql 1 update History_RealTime
                        //Global.sqlCommand.Parameters.Clear();
                        //Global.sqlCommand.CommandText = "UPDATE History_RealTime " +
                        //                                "SET StaffID = @StaffID, " +
                        //                                    "Time = @Time, " +
                        //                                    "State = @State, " +
                        //                                    "SpindleLoading = @SpindleLoading, " +
                        //                                    "T_Number = @T_Number, " +
                        //                                    "[Program Name] = @ProgramName, " +
                        //                                    "[Blk label] = @Blklabel, " +
                        //                                    "[Parts count] = @Partscount, " +
                        //                                    "[Parts total] = @Partstotal, " +
                        //                                    "[Parts required] = @Partsrerquired, " +
                        //                                    "IP = @IP, " +                       //210324
                        //                                    "Dashboard = @Dashboard, " +         //210324
                        //                                    "AlarmMsg = @AlarmMsg, " +           //210324
                        //                                    "OperatorMsg = @OperatorMsg " +      //210324
                        //                                "WHERE MachineID = @MachineID";

                        //string s1 = sqlHistory[i].stringProgramName;
                        //if (s1 == null) { s1 = ""; }

                        //try
                        //{
                        //    Global.connection1.Open();
                        //    Global.sqlCommand.ExecuteNonQuery();
                        //    Global.connection1.Close();
                        //}
                        //catch (Exception ex)
                        //{
                        //    //Global.connection1.Close();
                        //    string Msg = ex.Message;
                        //    Task.Factory.StartNew(() =>
                        //    {
                        //        MessageBox.Show("timer1_Tick 1" + " Error.\r\n" + "Message : " + ex.Message);
                        //    });
                        //}

                        // 插入新項目至History_Changed
                        int ChangedReason = 0;
                        if (sqlHistoryLast[i].intState != sqlHistory[i].intState) { ChangedReason++; }
                        if (myStaffIDLast[i] != myStaffID[i]) { ChangedReason += 10; }
                        if (sqlHistoryLast[i].stringProgramName != sqlHistory[i].stringProgramName) { ChangedReason += 100; }
                        if (sqlHistoryLast[i].intPartscount != sqlHistory[i].intPartscount) { ChangedReason += 1000; }
                        if (sqlHistoryLast[i].intPartstotal != sqlHistory[i].intPartstotal) { ChangedReason += 10000; }
                        if (sqlHistoryLast[i].intPartsrequired != sqlHistory[i].intPartsrequired) { ChangedReason += 100000; }
                        if (ChangedReason != 0)
                        {
                            using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                            {
                                using (SqlCommand cmd = conn.CreateCommand())
                                {
                                    #region cmd text and parameters
                                    cmd.CommandText = "INSERT INTO [History_Changed] (MachineID,StaffID,Time,State,[Program Name],[Parts count],[Parts total],[Parts required],ChangedReason)" +
                                        " VALUES(@MachineID,@StaffID,@Time,@State,@ProgramName,@Partscount,@Partstotal,@Partsrerquired,@ChangedReason)";
                                    cmd.Parameters.AddWithValue("@MachineID", i + 1);
                                    cmd.Parameters.AddWithValue("@StaffID", myStaffID[i]);
                                    cmd.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime);
                                    cmd.Parameters.AddWithValue("@State", sqlHistory[i].intState);
                                    cmd.Parameters.AddWithValue("@ProgramName", sqlHistory[i].stringProgramName ?? "");
                                    cmd.Parameters.AddWithValue("@Partscount", sqlHistory[i].intPartscount);
                                    cmd.Parameters.AddWithValue("@Partstotal", sqlHistory[i].intPartstotal);
                                    cmd.Parameters.AddWithValue("@Partsrerquired", sqlHistory[i].intPartsrequired);
                                    cmd.Parameters.AddWithValue("@ChangedReason", sqlHistoryLast[i].intState != sqlHistory[i].intState ? 1 : 0);
                                    #endregion
                                    conn.Open();
                                    cmd.ExecuteNonQuery();
                                    cmd.Parameters["@ChangedReason"].Value = 2;
                                    cmd.ExecuteNonQuery();
                                }
                            }
                            #region old
                            //Global.sqlCommand.Parameters.Clear();
                            //Global.sqlCommand.CommandText = "insert into [History_Changed] (MachineID,StaffID,Time,State,[Program Name],[Parts count],[Parts total],[Parts required],ChangedReason) "
                            //    + "values(@MachineID,@StaffID,@Time,@State,@ProgramName,@Partscount,@Partstotal,@Partsrerquired,@ChangedReason)";
                            //Global.sqlCommand.Parameters.AddWithValue("@MachineID", i + 1);
                            //Global.sqlCommand.Parameters.AddWithValue("@StaffID", myStaffID[i]);
                            //Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime);
                            //Global.sqlCommand.Parameters.AddWithValue("@State", sqlHistory[i].intState);
                            //string s2 = sqlHistory[i].stringProgramName;
                            //if (s2 == null) { s2 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s2);
                            //Global.sqlCommand.Parameters.AddWithValue("@Partscount", sqlHistory[i].intPartscount);
                            //Global.sqlCommand.Parameters.AddWithValue("@Partstotal", sqlHistory[i].intPartstotal);
                            //Global.sqlCommand.Parameters.AddWithValue("@Partsrerquired", sqlHistory[i].intPartsrequired);
                            //if (sqlHistoryLast[i].intState != sqlHistory[i].intState)// just care about state change , others later
                            //{
                            //    Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", 1);
                            //}
                            //else
                            //{
                            //    Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", 0);
                            //}

                            //Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", ChangedReason);
                            //try
                            //{
                            //    Global.connection1.Open();
                            //    Global.sqlCommand.ExecuteNonQuery();
                            //    Global.connection1.Close();
                            //}
                            //catch (Exception ex)
                            //{
                            //    string Msg = ex.Message;
                            //    Task.Factory.StartNew(() =>
                            //    {
                            //        MessageBox.Show("timer1_Tick 2" + " Error.\r\n" + "Message : " + ex.Message);
                            //    });
                            //}

                            //Global.sqlCommand.Parameters.Clear();
                            //Global.sqlCommand.CommandText = "insert into [History_Changed] (MachineID,StaffID,Time,State,[Program Name],[Parts count],[Parts total],[Parts required],ChangedReason) "
                            //    + "values(@MachineID,@StaffID,@Time,@State,@ProgramName,@Partscount,@Partstotal,@Partsrerquired,@ChangedReason)";
                            //Global.sqlCommand.Parameters.AddWithValue("@MachineID", i + 1);
                            //Global.sqlCommand.Parameters.AddWithValue("@StaffID", myStaffID[i]);
                            //Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime);
                            //Global.sqlCommand.Parameters.AddWithValue("@State", sqlHistory[i].intState);
                            //string s3 = sqlHistory[i].stringProgramName;
                            //if (s3 == null) { s3 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s3);
                            //Global.sqlCommand.Parameters.AddWithValue("@Partscount", sqlHistory[i].intPartscount);
                            //Global.sqlCommand.Parameters.AddWithValue("@Partstotal", sqlHistory[i].intPartstotal);
                            //Global.sqlCommand.Parameters.AddWithValue("@Partsrerquired", sqlHistory[i].intPartsrequired);
                            //Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", 2);
                            //try
                            //{
                            //    Global.connection1.Open();
                            //    Global.sqlCommand.ExecuteNonQuery();
                            //    Global.connection1.Close();
                            //}
                            //catch (Exception ex)
                            //{
                            //    string Msg = ex.Message;
                            //    Task.Factory.StartNew(() =>
                            //    {
                            //        MessageBox.Show("timer1_Tick 3" + " Error.\r\n" + "Message : " + ex.Message);
                            //    });
                            //}
                            #endregion 
                        }

                        // sql 3 insert alarm
                        int AlmQcount = AlmMsgQ.Count;
                        var sqlAlarmStruct = sqlAlarm[i];
                        for (int k = 0; k < AlmQcount; k++)
                        {
                            Focas1.ODBALMMSG2_data oDBALMMSG2_data = AlmMsgQ.Dequeue();

                            //sqlAlarm[i].stringAlarmID = oDBALMMSG2_data.alm_no.ToString() + "/" + oDBALMMSG2_data.type.ToString() + "/" + oDBALMMSG2_data.axis.ToString();
                            sqlAlarmStruct.stringAlarmID = oDBALMMSG2_data.alm_no.ToString(); // + "/" + oDBALMMSG2_data.type.ToString() + "/" + oDBALMMSG2_data.axis.ToString(); //211208
                            //sqlAlarm[i].stringAlarmMsg = oDBALMMSG2_data.alm_msg.ToString();
                            sqlAlarmStruct.stringAlarmMsg = oDBALMMSG2_data.alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(oDBALMMSG2_data.alm_msg).Split('\0')[0].ToString();  //Porter 211014 
                            sqlAlarmStruct.stringAlmSecondaryID = oDBALMMSG2_data.msg_len.ToString();

                            using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                            {
                                using (SqlCommand cmd = conn.CreateCommand())
                                {
                                    cmd.CommandText = "INSERT INTO [Alarm] (MachineID,AlarmID,AlarmMsg,AlmSecondaryID,[Program Name],[Blk label],T_number,Time) "
                                                                     + "VALUES(@MachineID,@AlarmID,@AlarmMsg,@AlmSecondaryID,@ProgramName,@Blklabel,@T_Number,@Time)";
                                    cmd.Parameters.AddWithValue("@MachineID", i + 1);
                                    cmd.Parameters.AddWithValue("@AlarmID", sqlAlarmStruct.stringAlarmID ?? "");
                                    cmd.Parameters.AddWithValue("@AlarmMsg", sqlAlarmStruct.stringAlarmMsg ?? "");
                                    cmd.Parameters.AddWithValue("@AlmSecondaryID", sqlAlarmStruct.stringAlmSecondaryID ?? "");
                                    cmd.Parameters.AddWithValue("@ProgramName", sqlHistory[i].stringProgramName ?? "");
                                    cmd.Parameters.AddWithValue("@Blklabel", sqlHistory[i].intBlklabel);
                                    cmd.Parameters.AddWithValue("@T_Number", sqlHistory[i].intT_number);
                                    cmd.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime);
                                    conn.Open();
                                    cmd.ExecuteNonQuery();
                                }
                            }
                            #region old
                            //Global.sqlCommand.Parameters.Clear();
                            //Global.sqlCommand.CommandText = "insert into [Alarm] (MachineID,AlarmID,AlarmMsg,AlmSecondaryID,[Program Name],[Blk label],T_number,Time) "
                            //                                         + "values(@MachineID,@AlarmID,@AlarmMsg,@AlmSecondaryID,@ProgramName,@Blklabel,@T_Number,@Time)";
                            //Global.sqlCommand.Parameters.AddWithValue("@MachineID", i + 1);
                            //string s4 = sqlAlarmStruct.stringAlarmID;
                            //if (s4 == null) { s4 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@AlarmID", s4);
                            //string s5 = sqlAlarmStruct.stringAlarmMsg;
                            //if (s5 == null) { s5 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@AlarmMsg", s5);
                            //string s6 = sqlAlarmStruct.stringAlmSecondaryID;
                            //if (s6 == null) { s6 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@AlmSecondaryID", s6);
                            //string s7 = sqlHistory[i].stringProgramName;
                            //if (s7 == null) { s7 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s7);
                            //Global.sqlCommand.Parameters.AddWithValue("@Blklabel", sqlHistory[i].intBlklabel);
                            //Global.sqlCommand.Parameters.AddWithValue("@T_Number", sqlHistory[i].intT_number);
                            //Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime); ;

                            //try
                            //{
                            //    Global.connection1.Open();
                            //    Global.sqlCommand.ExecuteNonQuery();
                            //    Global.connection1.Close();
                            //}
                            //catch (Exception ex)
                            //{
                            //    string Msg = ex.Message;
                            //    Task.Factory.StartNew(() =>
                            //    {
                            //        MessageBox.Show("timer1_Tick 4" + " Error.\r\n" + "Message : " + ex.Message);
                            //    });
                            //}
                            #endregion
                            AlmMsgEmail almMsgEmail = new AlmMsgEmail();
                            almMsgEmail.MachineID = i + 1; // 1~8
                            almMsgEmail.AlarmID = sqlAlarmStruct.stringAlarmID ?? "";
                            almMsgEmail.AlarmMsg = sqlAlarmStruct.stringAlarmMsg ?? "";
                            almMsgEmail.AlmSecondaryID = sqlAlarmStruct.stringAlmSecondaryID ?? "";
                            almMsgEmail.ProgramName = sqlHistory[i].stringProgramName ?? "";
                            almMsgEmail.intBlklabel = sqlHistory[i].intBlklabel;
                            almMsgEmail.intT_number = sqlHistory[i].intT_number;
                            almMsgEmail.stringTime = sqlHistory[i].stringTime;
                            AlmMsgEmailList.Add(almMsgEmail);
                        }
                        sqlAlarm[i] = sqlAlarmStruct;

                        int OpQcount = OpMsgQ.Count;
                        var sqlOPmsgStruct = sqlOPmsg[i];
                        for (int k = 0; k < OpQcount; k++)
                        {
                            Focas1.OPMSG3_data oPMSG3_data = OpMsgQ.Dequeue();

                            sqlOPmsgStruct.stringAlarmID = oPMSG3_data.datano.ToString();// + "/" + oPMSG3_data.type.ToString(); //211208
                            sqlOPmsgStruct.stringAlarmMsg = oPMSG3_data.data.ToString();
                            sqlOPmsgStruct.stringAlmSecondaryID = oPMSG3_data.char_num.ToString();
                            using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                            {
                                using (SqlCommand cmd = conn.CreateCommand())
                                {
                                    cmd.CommandText = "INSERT INTO [Alarm] (MachineID,AlarmID,AlarmMsg,AlmSecondaryID,[Program Name],[Blk label],T_number,Time) "
                                                    + "VALUES(@MachineID,@AlarmID,@AlarmMsg,@AlmSecondaryID,@ProgramName,@Blklabel,@T_Number,@Time)";
                                    cmd.Parameters.AddWithValue("@MachineID", i + 1);
                                    cmd.Parameters.AddWithValue("@AlarmID", sqlOPmsgStruct.stringAlarmID ?? "");
                                    string message = sqlOPmsgStruct.stringAlarmMsg ?? "";
                                    if (message.Length > 50)
                                    {
                                        message = message.Substring(0, 50);
                                    }
                                    cmd.Parameters.AddWithValue("@AlarmMsg", message);
                                    cmd.Parameters.AddWithValue("@AlmSecondaryID", sqlOPmsgStruct.stringAlmSecondaryID ?? "");
                                    cmd.Parameters.AddWithValue("@ProgramName", sqlHistory[i].stringProgramName ?? "");
                                    cmd.Parameters.AddWithValue("@Blklabel", sqlHistory[i].intBlklabel);
                                    cmd.Parameters.AddWithValue("@T_Number", sqlHistory[i].intT_number);
                                    cmd.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime);
                                    conn.Open();
                                    cmd.ExecuteNonQuery();
                                }
                            }
                            #region 
                            //Global.sqlCommand.Parameters.Clear();
                            //Global.sqlCommand.CommandText = "insert into [Alarm] (MachineID,AlarmID,AlarmMsg,AlmSecondaryID,[Program Name],[Blk label],T_number,Time) "
                            //                                         + "values(@MachineID,@AlarmID,@AlarmMsg,@AlmSecondaryID,@ProgramName,@Blklabel,@T_Number,@Time)";
                            //Global.sqlCommand.Parameters.AddWithValue("@MachineID", i + 1);
                            //string s8 = sqlOPmsgStruct.stringAlarmID;
                            //if (s8 == null) { s8 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@AlarmID", s8);
                            //string s9 = sqlOPmsgStruct.stringAlarmMsg;
                            //if (s9 == null) { s9 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@AlarmMsg", s9.Remove(50)); // 211103 DB wrong happen due to the AlmMsg char amount is over , 211112 exception : startindex less than length
                            //if (s9.Length > 50) s9 = s9.Substring(0, 50); //211112
                            //Global.sqlCommand.Parameters.AddWithValue("@AlarmMsg", s9); //211112
                            //string s10 = sqlOPmsgStruct.stringAlmSecondaryID;
                            //if (s10 == null) { s10 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@AlmSecondaryID", s10);
                            //string s11 = sqlHistory[i].stringProgramName;
                            //if (s11 == null) { s11 = ""; }
                            //Global.sqlCommand.Parameters.AddWithValue("@ProgramName", s11);
                            //Global.sqlCommand.Parameters.AddWithValue("@Blklabel", sqlHistory[i].intBlklabel);
                            //Global.sqlCommand.Parameters.AddWithValue("@T_Number", sqlHistory[i].intT_number);
                            //Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime); ;

                            //try
                            //{
                            //    Global.connection1.Open();
                            //    Global.sqlCommand.ExecuteNonQuery();
                            //    Global.connection1.Close();
                            //}
                            //catch (Exception ex)
                            //{
                            //    //Global.connection1.Close();
                            //    string Msg = ex.Message;
                            //    Task.Factory.StartNew(() =>
                            //    {
                            //        MessageBox.Show("timer1_Tick 5" + " Error.\r\n" + "Message : " + ex.Message);
                            //    });
                            //}
                            #endregion
                        }
                        sqlOPmsg[i] = sqlOPmsgStruct;


                        // update Last data
                        sqlHistoryLast[i] = sqlHistory[i];
                        singletonInOutLast[i] = singletonInOut;
                        myStaffIDLast = myStaffID;

                    }//for (int j=0;j<qcount;j++)

                    // sql update History_Changed last time
                    //Global.sqlCommand.Parameters.Clear();
                    //Global.sqlCommand.CommandText = "SET DEADLOCK_PRIORITY -1;" +
                    //    "BEGIN TRAN;" +
                    //    "WITH CTE AS(SELECT TOP (1) * FROM History_Changed WHERE MachineID = @MachineID ORDER BY HistoryID DESC)" +
                    //    "UPDATE CTE SET Time = @Time;" +
                    //    "COMMIT;";
                    //Global.sqlCommand.Parameters.AddWithValue("@MachineID", i + 1);
                    //Global.sqlCommand.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime);
                    //Global.connection1.Open();
                    using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                    {
                        using (SqlCommand cmd = conn.CreateCommand())
                        {
                            cmd.CommandText = "SET DEADLOCK_PRIORITY -1;" +
                                "BEGIN TRAN;" +
                                "WITH CTE AS(SELECT TOP (1) * FROM History_Changed WHERE MachineID = @MachineID ORDER BY HistoryID DESC)" +
                                "UPDATE CTE SET Time = @Time;" +
                                "COMMIT;";
                            cmd.Parameters.AddWithValue("@MachineID", i + 1);
                            cmd.Parameters.AddWithValue("@Time", sqlHistory[i].stringTime);
                            conn.Open();
                            try
                            {
                                cmd.ExecuteNonQuery();
                            }
                            // 寫入時間的交易與稼動率的預存程序有很大的可能會產生死結。
                            // 若使用者想知道稼動率的話，稼動率的優先權應該要高於寫入時間
                            // 所以將寫入新時間的陳述式死結優先權設為<0 (<Normal)
                            // 失敗後再重新執行一次即可
                            catch (SqlException)
                            {
                                cmd.ExecuteNonQuery();
                            }
                        }
                    }
                    //try
                    //{
                    //    Global.sqlCommand.ExecuteNonQuery();
                    //}
                    //// 寫入時間的交易與稼動率的預存程序有很大的可能會產生死結。
                    //// 若使用者想知道稼動率的話，稼動率的優先權應該要高於寫入時間
                    //// 所以將寫入新時間的陳述式死結優先權設為<0 (<Normal)
                    //// 失敗後再重新執行一次即可
                    //catch (SqlException)
                    //{
                    //    Global.sqlCommand.ExecuteNonQuery();
                    //}
                    //catch (Exception ex)
                    //{
                    //    string Msg = ex.Message;
                    //    Task.Factory.StartNew(() =>
                    //    {
                    //        MessageBox.Show("timer1_Tick 6" + " Error.\r\n" + "Message : " + ex.Message);
                    //    });
                    //}
                    //Global.connection1.Close();

                    switch (sqlHistoryLast[i].intState)
                    {
                        case -1:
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
                        case 0:
                            Statetotal[4]++;
                            break;
                        default://others
                            Statetotal[5]++;
                            break;
                    }
                    label5.Text = Statetotal[1].ToString(); //running
                    label20.Text = Statetotal[2].ToString(); //standby
                    label21.Text = Statetotal[3].ToString(); //warning
                    label181.Text = Statetotal[4].ToString(); //idle  
                    int notexistmachineno = 0;
                    for (int j = 0; j < Global.MachineCount; j++)
                    {
                        if (Global.IPs[j] == "")
                        {
                            notexistmachineno++;

                        }
                    }
                    //label22.Text = Statetotal[0].ToString(); //offline
                    label22.Text = (Global.MachineCount - notexistmachineno - Statetotal[1] - Statetotal[2] - Statetotal[3] - Statetotal[4]).ToString(); //offline

                    sw.Stop();
                    qstring += qcount.ToString() + "/";
                    myretstring += sw.ElapsedMilliseconds.ToString() + "/";

                } //for (int i = 0; i < 8; i++)
                qstring += "\r\n";
                myretstring += "\r\n";


                BindingList<AlmMsgRealTime> almMsgRealTimelist = new BindingList<AlmMsgRealTime>();
                for (int i = 0; i < Global.MachineCount; i++)
                {
                    Focas1.ODBALMMSG2_data[] AlmMsgRealTime = new Focas1.ODBALMMSG2_data[10];
                    string[] AlmMsgRealTimeEncodedstr = new string[10];
                    AlmMsgRealTime[0] = singletonInOutLast[i].AlarmMsgs.msg1;
                    AlmMsgRealTime[1] = singletonInOutLast[i].AlarmMsgs.msg2;
                    AlmMsgRealTime[2] = singletonInOutLast[i].AlarmMsgs.msg3;
                    AlmMsgRealTime[3] = singletonInOutLast[i].AlarmMsgs.msg4;
                    AlmMsgRealTime[4] = singletonInOutLast[i].AlarmMsgs.msg5;
                    AlmMsgRealTime[5] = singletonInOutLast[i].AlarmMsgs.msg6;
                    AlmMsgRealTime[6] = singletonInOutLast[i].AlarmMsgs.msg7;
                    AlmMsgRealTime[7] = singletonInOutLast[i].AlarmMsgs.msg8;
                    AlmMsgRealTime[8] = singletonInOutLast[i].AlarmMsgs.msg9;
                    AlmMsgRealTime[9] = singletonInOutLast[i].AlarmMsgs.msg10;
                    AlmMsgRealTimeEncodedstr[0] = AlmMsgRealTime[0].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[0].alm_msg).Split('\0')[0].ToString();  //Porter 211014 
                    AlmMsgRealTimeEncodedstr[1] = AlmMsgRealTime[1].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[1].alm_msg).Split('\0')[0].ToString();
                    AlmMsgRealTimeEncodedstr[2] = AlmMsgRealTime[2].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[2].alm_msg).Split('\0')[0].ToString();
                    AlmMsgRealTimeEncodedstr[3] = AlmMsgRealTime[3].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[3].alm_msg).Split('\0')[0].ToString();
                    AlmMsgRealTimeEncodedstr[4] = AlmMsgRealTime[4].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[4].alm_msg).Split('\0')[0].ToString();
                    AlmMsgRealTimeEncodedstr[5] = AlmMsgRealTime[5].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[5].alm_msg).Split('\0')[0].ToString();
                    AlmMsgRealTimeEncodedstr[6] = AlmMsgRealTime[6].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[6].alm_msg).Split('\0')[0].ToString();
                    AlmMsgRealTimeEncodedstr[7] = AlmMsgRealTime[7].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[7].alm_msg).Split('\0')[0].ToString();
                    AlmMsgRealTimeEncodedstr[8] = AlmMsgRealTime[8].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[8].alm_msg).Split('\0')[0].ToString();
                    AlmMsgRealTimeEncodedstr[9] = AlmMsgRealTime[9].alm_msg == null ? "" : Encoding.GetEncoding(Global.EncodingStr[i]).GetString(AlmMsgRealTime[9].alm_msg).Split('\0')[0].ToString();

                    for (int j = 0; j < 10; j++)
                    {
                        if (AlmMsgRealTime[j].alm_no != 0)
                        {
                            almMsgRealTimelist.Add(new AlmMsgRealTime(machines[i].Name, AlmMsgRealTime[j].alm_no.ToString(), AlmMsgRealTimeEncodedstr[j], AlmMsgRealTime[j].msg_len.ToString())); //Porter 211208 
                        }
                    }
                }
                gridView_almStateAlarm.DataSource = almMsgRealTimelist;
                gridView_almStateAlarm.Columns[0].FieldName = "strMachinename";
                gridView_almStateAlarm.Columns[1].FieldName = "stringAlarmID";
                gridView_almStateAlarm.Columns[2].FieldName = "stringAlarmMsg";
                gridView_almStateAlarm.Columns[3].FieldName = "stringAlmSecondaryID";

                BindingList<AlmMsgRealTime> opMsgRealTimelist = new BindingList<AlmMsgRealTime>();
                for (int i = 0; i < Global.MachineCount; i++)
                {
                    Focas1.OPMSG3_data[] OpMsgRealTime = new Focas1.OPMSG3_data[5];
                    OpMsgRealTime[0] = singletonInOutLast[i].OperatorMsg.msg1;
                    OpMsgRealTime[1] = singletonInOutLast[i].OperatorMsg.msg2;
                    OpMsgRealTime[2] = singletonInOutLast[i].OperatorMsg.msg3;
                    OpMsgRealTime[3] = singletonInOutLast[i].OperatorMsg.msg4;
                    OpMsgRealTime[4] = singletonInOutLast[i].OperatorMsg.msg5;

                    for (int j = 0; j < 5; j++)
                    {
                        //opMsgRealTimelist.Add(new AlmMsgRealTime(i + 1, "1001/2", "who knows" , "9"));
                        if (OpMsgRealTime[j].datano != 0 && OpMsgRealTime[j].datano != -1)
                        {
                            //opMsgRealTimelist.Add(new AlmMsgRealTime(i + 1, OpMsgRealTime[j].datano.ToString() + "/" + OpMsgRealTime[j].type.ToString(), OpMsgRealTime[j].data.ToString(), OpMsgRealTime[j].char_num.ToString()));

                            //opMsgRealTimelist.Add(new AlmMsgRealTime(Machinename, OpMsgRealTime[j].datano.ToString() + "/" + OpMsgRealTime[j].type.ToString(), OpMsgRealTime[j].data.ToString(), OpMsgRealTime[j].char_num.ToString()));
                            opMsgRealTimelist.Add(new AlmMsgRealTime(machines[i].Name, OpMsgRealTime[j].datano.ToString(), OpMsgRealTime[j].data.ToString(), OpMsgRealTime[j].char_num.ToString())); //211208
                        }
                    }
                }
                gridView_almStateOperator.DataSource = opMsgRealTimelist;
                gridView_almStateOperator.Columns[0].FieldName = "strMachinename";
                gridView_almStateOperator.Columns[1].FieldName = "stringAlarmID";
                gridView_almStateOperator.Columns[2].FieldName = "stringAlarmMsg";
                gridView_almStateOperator.Columns[3].FieldName = "stringAlmSecondaryID";


                //string[] stringValue = new string[3];                                                 //211118                                                                   
                //stringDisplayDic.TryGetValue("_page14_string3", out stringValue[0]);   //211118
                //stringDisplayDic.TryGetValue("_page14_string4", out stringValue[1]);   //211118
                //stringDisplayDic.TryGetValue("_page14_string5", out stringValue[2]);   //211118

                for (int i = 0; i < Global.MachineCount; i++)
                {
                    int connectionState = sqlHistoryLast[i].intState;
                    // 顯示"連線"
                    if (connectionState == -1 || connectionState == 101)
                    {
                        ipSets[i].IsConnecting = false;
                    }
                    // 顯示"斷線"
                    else
                    {
                        ipSets[i].IsConnecting = true;
                    }

                    //// 離線
                    //if (connectionState == -1) ipsets[i].ConnectBtnText = stringValue[0] + "...";
                    //// 狀態中
                    //else if (connectionState == 0 || connectionState == 1
                    //    || connectionState == 2 || connectionState == 3)
                    //{ 
                    //    ipsets[i].ConnectBtnText = stringValue[1]; 
                    //}
                    //// 軟體開啟
                    //else if (connectionState == 101) ipsets[i].ConnectBtnText = stringValue[0] + "..";
                    //else ipsets[i].ConnectBtnText = stringValue[2];
                }

                //dashboard -- just show the selected machine status
                //int selectedmachineno = 0; //0~7
                if (sqlHistoryLast[Global.selectedmachineno].intState != -1 && (Global.IsConnected[Global.selectedmachineno] == true))
                {
                    if (Global.SystemInfo2[Global.selectedmachineno].ctrl_axis > 5)
                    {
                        button2.Enabled = true;
                        button2.Visible = true;
                    }
                    else
                    {
                        button2.Enabled = false;
                        button2.Visible = false;
                    }

                    if (Global.SystemInfo2[Global.selectedmachineno].ctrl_spdl > 1)
                    {
                        button4.Enabled = true;
                        button4.Visible = true;
                    }
                    else
                    {
                        button4.Enabled = false;
                        button4.Visible = false;
                    }
                    if (Global.MachineCount > 8)
                    {
                        ipsetPageDown.Visible = true;
                    }
                    else
                    {
                        ipsetPageDown.Visible = false;
                    }

                    //dashboard axis name 
                    Control[][] dashboard_axisname_controls = new Control[5][];
                    dashboard_axisname_controls[0] = new Control[5] { label254, label264, label269, label308, label344 }; // 1st row axis name , all these labels text are same
                    dashboard_axisname_controls[1] = new Control[5] { label255, label265, label270, label309, label343 }; // 2nd row axis name
                    dashboard_axisname_controls[2] = new Control[5] { label256, label266, label271, label310, label342 }; // 3rd row axis name
                    dashboard_axisname_controls[3] = new Control[5] { label257, label267, label272, label311, label341 }; // 4th row axis name
                    dashboard_axisname_controls[4] = new Control[5] { label258, label268, label273, label312, label340 }; // 5th row axis name

                    for (int i = 0; i < 5; i++) // there are 5 rows
                    {
                        if ((dashboard_servopageno * 5 + i) < Global.SystemInfo2[Global.selectedmachineno].ctrl_axis)
                        {
                            for (int j = 0; j < 5; j++)
                                dashboard_axisname_controls[i][j].Text = Global.ctrl_axname[Global.selectedmachineno][dashboard_servopageno * 5 + i];
                        }
                        else
                        {
                            for (int j = 0; j < 5; j++)
                                dashboard_axisname_controls[i][j].Text = "";
                        }
                    }

                    //dashboard coordinate , dashboard servo load
                    Control[][] dashboard_axisvalue_controls = new Control[5][];
                    dashboard_axisvalue_controls[0] = new Control[5] { label259, label274, label279, label313, label292 }; // 1st row axis value , [0]~[3]:coor  [4]:load
                    dashboard_axisvalue_controls[1] = new Control[5] { label260, label275, label280, label314, label293 }; // 2nd row axis value
                    dashboard_axisvalue_controls[2] = new Control[5] { label261, label276, label281, label315, label294 }; // 3rd row axis value
                    dashboard_axisvalue_controls[3] = new Control[5] { label262, label277, label282, label316, label295 }; // 4th row axis value
                    dashboard_axisvalue_controls[4] = new Control[5] { label263, label278, label283, label317, label296 }; // 5th row axis value
                    RadProgressBar[] radProgressBars = new RadProgressBar[5] { radProgressBar1, radProgressBar2, radProgressBar3, radProgressBar4, radProgressBar5 };
                    //Focas1.LOADELM[] lOADELM1 = new Focas1.LOADELM[8] 
                    //{
                    //    singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload1 , singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload2,
                    //    singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload3 , singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload4,
                    //    singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload5 , singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload6,
                    //    singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload7 , singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload8
                    //};
                    Focas1.LOADELM[] lOADELM1 = new Focas1.LOADELM[10] //211118
                    {
                        singletonInOutLast[Global.selectedmachineno].ServoLoad.svload1 , singletonInOutLast[Global.selectedmachineno].ServoLoad.svload2,
                        singletonInOutLast[Global.selectedmachineno].ServoLoad.svload3 , singletonInOutLast[Global.selectedmachineno].ServoLoad.svload4,
                        singletonInOutLast[Global.selectedmachineno].ServoLoad.svload5 , singletonInOutLast[Global.selectedmachineno].ServoLoad.svload6,
                        singletonInOutLast[Global.selectedmachineno].ServoLoad.svload7 , singletonInOutLast[Global.selectedmachineno].ServoLoad.svload8,
                        singletonInOutLast[Global.selectedmachineno].ServoLoad.svload9 , singletonInOutLast[Global.selectedmachineno].ServoLoad.svload10
                    };

                    for (int i = 0; i < 5; i++) // there are 5 rows
                    {
                        if ((dashboard_servopageno * 5 + i) < Global.SystemInfo2[Global.selectedmachineno].ctrl_axis)
                        {
                            dashboard_axisvalue_controls[i][0].Text = ((double)singletonInOutLast[Global.selectedmachineno].VariousData.pos.absolute[dashboard_servopageno * 5 + i] / 1000).ToString("F3");
                            dashboard_axisvalue_controls[i][1].Text = ((double)singletonInOutLast[Global.selectedmachineno].VariousData.pos.distance[dashboard_servopageno * 5 + i] / 1000).ToString("F3");
                            dashboard_axisvalue_controls[i][2].Text = ((double)singletonInOutLast[Global.selectedmachineno].VariousData.pos.machine[dashboard_servopageno * 5 + i] / 1000).ToString("F3");
                            dashboard_axisvalue_controls[i][3].Text = ((double)singletonInOutLast[Global.selectedmachineno].VariousData.pos.relative[dashboard_servopageno * 5 + i] / 1000).ToString("F3");
                            dashboard_axisvalue_controls[i][4].Text = lOADELM1[dashboard_servopageno * 5 + i].data.ToString();
                            if (lOADELM1[dashboard_servopageno * 5 + i].data > radProgressBars[i].Maximum)   //211110
                                radProgressBars[i].Value1 = radProgressBars[i].Maximum;
                            else if (lOADELM1[dashboard_servopageno * 5 + i].data < radProgressBars[i].Minimum)
                                radProgressBars[i].Value1 = radProgressBars[i].Minimum;
                            else
                                radProgressBars[i].Value1 = lOADELM1[dashboard_servopageno * 5 + i].data;
                        }
                        else
                        {
                            for (int j = 0; j < 5; j++)
                            {
                                dashboard_axisvalue_controls[i][j].Text = "";
                            }
                            radProgressBars[i].Value1 = 0;
                        }
                    }



                    //dashboard executing program
                    string strbuf = new string(singletonInOutLast[Global.selectedmachineno].execprog_data);
                    label285.Text = strbuf.Replace("\n", "\r\n").TrimEnd('\0');
                    //dashboard M S F WKcurrent 
                    string strMVal;
                    int intM = 0;
                    strMVal = string.Format("{0:d9}", Math.Abs(singletonInOutLast[Global.selectedmachineno].CustomMacroVar3.mcr_val));
                    if (0 < singletonInOutLast[Global.selectedmachineno].CustomMacroVar3.dec_val) strMVal = strMVal.Insert(9 - singletonInOutLast[Global.selectedmachineno].CustomMacroVar3.dec_val, ".");
                    if (singletonInOutLast[Global.selectedmachineno].CustomMacroVar3.mcr_val < 0) strMVal = "-" + strMVal;
                    intM = (int)Convert.ToDouble(strMVal);
                    label286.Text = intM.ToString();

                    string strSVal;
                    int intS = 0;
                    strSVal = string.Format("{0:d9}", Math.Abs(singletonInOutLast[Global.selectedmachineno].CustomMacroVar4.mcr_val));
                    if (0 < singletonInOutLast[Global.selectedmachineno].CustomMacroVar4.dec_val) strSVal = strSVal.Insert(9 - singletonInOutLast[Global.selectedmachineno].CustomMacroVar4.dec_val, ".");
                    if (singletonInOutLast[Global.selectedmachineno].CustomMacroVar4.mcr_val < 0) strSVal = "-" + strSVal;
                    intS = (int)Convert.ToDouble(strSVal);
                    label287.Text = intS.ToString();

                    string strFVal;
                    int intF = 0;
                    strFVal = string.Format("{0:d9}", Math.Abs(singletonInOutLast[Global.selectedmachineno].CustomMacroVar5.mcr_val));
                    if (0 < singletonInOutLast[Global.selectedmachineno].CustomMacroVar5.dec_val) strFVal = strFVal.Insert(9 - singletonInOutLast[Global.selectedmachineno].CustomMacroVar5.dec_val, ".");
                    if (singletonInOutLast[Global.selectedmachineno].CustomMacroVar5.mcr_val < 0) strFVal = "-" + strFVal;
                    intF = (int)Convert.ToDouble(strFVal);
                    label288.Text = intF.ToString();

                    label291.Text = singletonInOutLast[Global.selectedmachineno].SpindleData.spload1.spload.data.ToString();

                    //dashboard op time cycle time
                    //int Minute, Msec;
                    //byte[] bytes = BitConverter.GetBytes(singletonInOutLast[selectedmachineno].iODBTIME_1.minute);
                    //byte[] newbytes = new byte[] { bytes[3], bytes[2], bytes[1], bytes[0] };
                    //Minute = BitConverter.ToInt32(newbytes, 0);

                    //bytes = BitConverter.GetBytes(singletonInOutLast[selectedmachineno].iODBTIME_1.msec);
                    //newbytes = new byte[] { bytes[3], bytes[2], bytes[1], bytes[0] };
                    //Msec = BitConverter.ToInt32(newbytes, 0);

                    //label289.Text = Minute.ToString() + ":" + Msec.ToString() + ";\r\n"; // on simulator
                    //int H = 0 , M = 0 , S = 0;
                    //H = (int)Math.Floor((double)singletonInOutLast[Global.selectedmachineno].iODBTIME_1.minute / 60);
                    //M = singletonInOutLast[Global.selectedmachineno].iODBTIME_1.minute % 60;
                    //S = (int)Math.Floor((double)singletonInOutLast[Global.selectedmachineno].iODBTIME_1.msec / 1000);
                    //label289.Text = H.ToString() + ":" + M.ToString("00") + ":" + S.ToString("00") + "\r\n"; // on 31iHMI

                    int H = 0, M = 0, S = 0; // 211208 Porter
                    H = (int)Math.Floor((double)singletonInOutLast[Global.selectedmachineno].par6750[2] / 60);
                    M = singletonInOutLast[Global.selectedmachineno].par6750[2] % 60;
                    S = (int)Math.Floor((double)singletonInOutLast[Global.selectedmachineno].par6750[1] / 1000);
                    label289.Text = H.ToString() + " H " + M.ToString("00") + " M " + S.ToString("00") + " S\r\n"; // 211117

                    //bytes = BitConverter.GetBytes(singletonInOutLast[selectedmachineno].iODBTIME_2.minute);
                    //newbytes = new byte[] { bytes[3], bytes[2], bytes[1], bytes[0] };
                    //Minute = BitConverter.ToInt32(newbytes, 0);

                    //bytes = BitConverter.GetBytes(singletonInOutLast[selectedmachineno].iODBTIME_2.msec);
                    //newbytes = new byte[] { bytes[3], bytes[2], bytes[1], bytes[0] };
                    //Msec = BitConverter.ToInt32(newbytes, 0);

                    //label290.Text = Minute.ToString() + ":" + Msec.ToString() + ";\r\n"; // on simulator
                    //H = (int)Math.Floor((double)singletonInOutLast[Global.selectedmachineno].iODBTIME_2.minute / 60);
                    //M = singletonInOutLast[Global.selectedmachineno].iODBTIME_2.minute % 60;
                    //S = (int)Math.Floor((double)singletonInOutLast[Global.selectedmachineno].iODBTIME_2.msec / 1000);
                    //label290.Text = H.ToString() + ":" + M.ToString("00") + ":" + S.ToString("00") + "\r\n"; // on 31iHMI

                    H = (int)Math.Floor((double)singletonInOutLast[Global.selectedmachineno].par6750[8] / 60); // 211208 Porter
                    M = singletonInOutLast[Global.selectedmachineno].par6750[8] % 60;
                    S = (int)Math.Floor((double)singletonInOutLast[Global.selectedmachineno].par6750[7] / 1000);
                    label290.Text = H.ToString() + " H " + M.ToString("00") + " M " + S.ToString("00") + " S\r\n"; // 211117

                    //label289.Text = singletonInOutLast[selectedmachineno].iODBTIME_1.minute.ToString() + ":" + singletonInOutLast[selectedmachineno].iODBTIME_1.msec.ToString() + ";\r\n";
                    //label290.Text = singletonInOutLast[selectedmachineno].iODBTIME_2.minute.ToString() + ":" + singletonInOutLast[selectedmachineno].iODBTIME_2.msec.ToString() + ";\r\n";

                    //dashboard spindle load
                    Focas1.LOADELM[] lOADELM2 = new Focas1.LOADELM[4]
                    {
                        singletonInOutLast[Global.selectedmachineno].SpindleData.spload1.spload , singletonInOutLast[Global.selectedmachineno].SpindleData.spload2.spload,
                        singletonInOutLast[Global.selectedmachineno].SpindleData.spload3.spload , singletonInOutLast[Global.selectedmachineno].SpindleData.spload4.spload
                    };

                    //label346.Text = "主軸負載" + Global.spdl_axname[Global.selectedmachineno][dashboard_spdlpageno];
                    string stringValue0;                                                                                //211118
                    stringDisplayDic.TryGetValue("_page12_string1", out stringValue0);                                  //211118
                    label346.Text = stringValue0 + Global.spdl_axname[Global.selectedmachineno][dashboard_spdlpageno]; //211118
                    label347.Text = lOADELM2[dashboard_spdlpageno].data.ToString();
                    if (lOADELM2[dashboard_spdlpageno].data > radProgressBar6.Maximum)
                        radProgressBar6.Value1 = radProgressBar6.Maximum;
                    else if (lOADELM2[dashboard_spdlpageno].data < radProgressBar6.Minimum)
                        radProgressBar6.Value1 = radProgressBar6.Minimum;
                    else
                        radProgressBar6.Value1 = lOADELM2[dashboard_spdlpageno].data;
                    ////dashboard servo load
                    //if (singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload1.name == 0)
                    //{
                    //    //label344.Text = "";
                    //    label292.Text = "";
                    //    radProgressBar1.Value1 = 0;
                    //}
                    //else
                    //{
                    //    //label344.Text = ((char)singletonInOutLast[selectedmachineno].oDBSVLOAD.svload1.name).ToString();
                    //    label292.Text = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload1.data.ToString();
                    //    radProgressBar1.Value1 = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload1.data;
                    //}
                    //if (singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload2.name == 0)
                    //{
                    //    //label343.Text = "";
                    //    label293.Text = "";
                    //    radProgressBar2.Value1 = 0;
                    //}
                    //else
                    //{
                    //    //label343.Text = ((char)singletonInOutLast[selectedmachineno].oDBSVLOAD.svload2.name).ToString();
                    //    label293.Text = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload2.data.ToString();
                    //    radProgressBar2.Value1 = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload2.data;
                    //}
                    //if (singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload3.name == 0)
                    //{
                    //    //label342.Text = "";
                    //    label294.Text = "";
                    //    radProgressBar3.Value1 = 0;
                    //}
                    //else 
                    //{
                    //    //label342.Text = ((char)singletonInOutLast[selectedmachineno].oDBSVLOAD.svload3.name).ToString();
                    //    label294.Text = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload3.data.ToString();
                    //    radProgressBar3.Value1 = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload3.data;
                    //}
                    //if (singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload4.name == 0)
                    //{
                    //    //label341.Text = "";
                    //    label295.Text = "";
                    //    radProgressBar4.Value1 = 0;
                    //}
                    //else 
                    //{
                    //    //label341.Text = ((char)singletonInOutLast[selectedmachineno].oDBSVLOAD.svload4.name).ToString();
                    //    label295.Text = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload4.data.ToString();
                    //    radProgressBar4.Value1 = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload4.data;
                    //}
                    //if (singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload5.name == 0)
                    //{
                    //    //label340.Text = "";
                    //    label296.Text = "";
                    //    radProgressBar5.Value1 = 0;
                    //}
                    //else 
                    //{
                    //    //label340.Text = ((char)singletonInOutLast[selectedmachineno].oDBSVLOAD.svload5.name).ToString();
                    //    label296.Text = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload5.data.ToString();
                    //    radProgressBar5.Value1 = singletonInOutLast[Global.selectedmachineno].oDBSVLOAD.svload5.data;
                    //}

                    //dashboard mode, O, N
                    int aut = singletonInOutLast[Global.selectedmachineno].StatusInfo.aut;
                    switch (aut)
                    {
                        case 0:
                            label348.Text = "MDI";
                            break;
                        case 1:
                            //label348.Text = "AUTO";
                            label348.Text = "MEM";
                            break;
                        case 2:
                            label348.Text = "****";
                            break;
                        case 3:
                            label348.Text = "EDIT";
                            break;
                        case 4:
                            //label348.Text = "HANDLE";
                            label348.Text = "HND";
                            break;
                        case 5:
                            label348.Text = "JOG";
                            break;
                        case 6:
                            label348.Text = "TEACH";
                            break;
                        case 7:
                            label348.Text = "TEACH";
                            break;
                        case 8:
                            label348.Text = "INC";
                            break;
                        case 9:
                            label348.Text = "REF";
                            break;
                        case 10:
                            //label348.Text = "REMOTE";
                            label348.Text = "RMT";
                            break;
                        default:
                            label348.Text = "---";
                            break;
                    };

                    label350.Text = singletonInOutLast[Global.selectedmachineno].VariousData.prgnum.ToString("0000");
                    label352.Text = singletonInOutLast[Global.selectedmachineno].VariousData.seqnum.ToString();



                    //dashboard io
                    var bits = new BitArray(singletonInOutLast[Global.selectedmachineno].PMCbytes);
                    var bitsY = new BitArray(singletonInOutLast[Global.selectedmachineno].PMCbytesY);

                    int intdashboardMode = 0;
                    if (bits[172] == true) intdashboardMode += 1;
                    if (bits[173] == true) intdashboardMode += 2;
                    if (bits[174] == true) intdashboardMode += 4;
                    switch (intdashboardMode)
                    {
                        case 0:
                            dashboardModeselect(0, 0, 0, 0, 0, 0, 0);
                            break;
                        case 1:
                            //dashboardModeselect(0, 0, 0, 0, 0, 0, 1);
                            dashboardModeselect(0, 0, 0, 0, 0, 1, 0);
                            break;
                        case 2:
                            //dashboardModeselect(0, 0, 0, 0, 0, 1, 0);
                            dashboardModeselect(0, 0, 0, 0, 0, 0, 1);
                            break;
                        case 3:
                            dashboardModeselect(0, 0, 0, 0, 1, 0, 0);
                            break;
                        case 4:
                            dashboardModeselect(0, 0, 0, 1, 0, 0, 0);
                            break;
                        case 5:
                            dashboardModeselect(0, 0, 1, 0, 0, 0, 0);
                            break;
                        case 6:
                            dashboardModeselect(0, 1, 0, 0, 0, 0, 0);
                            break;
                        case 7:
                            dashboardModeselect(1, 0, 0, 0, 0, 0, 0);
                            break;
                    }

                    dashboardArea1(bits[80], bits[81], bits[74], bits[72], bits[82], bits[75], bits[73], bits[83]);
                    dashboardArea2(bits[89], bits[91], bits[88], bits[90]);
                    dashboardArea3(bits[76], bits[77], bits[87], bits[78], bits[86], bits[84], bits[85], bits[94], bits[93]); // second bits[84] is wrong , second 84 changed to 85
                    dashboardArea4(bits[69], bits[66], bits[70], bits[71], bits[65], bits[79], bitsY[69], bits[67], bits[68], bits[64], bits[92], bits[95]); // second bits[79] is wrong, second 79 changed to Y6

                    ////dashboard override
                    int intdashboardFeedRateOverride = 0;
                    if (bits[152] == false) intdashboardFeedRateOverride += 1;
                    if (bits[153] == false) intdashboardFeedRateOverride += 2;
                    if (bits[154] == false) intdashboardFeedRateOverride += 4;
                    if (bits[155] == false) intdashboardFeedRateOverride += 8;
                    if (bits[156] == false) intdashboardFeedRateOverride += 16;
                    //label297.Text = (intdashboardFeedRateOverride * 10).ToString();
                    radRadialGauge1.Value = (float)(intdashboardFeedRateOverride * 10);

                    int intdashboardRapidRateOverride = 0;
                    if (bits[157] == false) intdashboardRapidRateOverride += 1;
                    if (bits[158] == false) intdashboardRapidRateOverride += 2;
                    //label298.Text = (intdashboardRapidRateOverride * 25).ToString();
                    //if (intdashboardRapidRateOverride == 3) intdashboardRapidRateOverride = 4;
                    switch (intdashboardRapidRateOverride)
                    {
                        case 0:
                            radRadialGauge2.Value = 0;
                            //radialGaugeSingleLabel2.Text = "0";
                            label357.Text = "0";
                            break;
                        case 1:
                            radRadialGauge2.Value = 33.33f;
                            //radialGaugeSingleLabel2.Text = "25";
                            label357.Text = "25";
                            break;
                        case 2:
                            radRadialGauge2.Value = 66.67f;
                            //radialGaugeSingleLabel2.Text = "50";
                            label357.Text = "50";
                            break;
                        case 3:
                            radRadialGauge2.Value = 100;
                            //radialGaugeSingleLabel2.Text = "100";
                            label357.Text = "100";
                            break;
                    }


                    int intdashboardSpindleRateOverride = 0;
                    if (bits[168] == false) intdashboardSpindleRateOverride += 1;
                    if (bits[169] == false) intdashboardSpindleRateOverride += 2;
                    if (bits[170] == false) intdashboardSpindleRateOverride += 4;
                    //label299.Text = (intdashboardSpindleRateOverride * 10 + 50).ToString();
                    radRadialGauge3.Value = (float)(intdashboardSpindleRateOverride * 10 + 50);

                    // from Al
                    DashBoard dashboard = new DashBoard();
                    dashboard.CurPos = new CoordinatePos("1.100", "22.220", "333.333", "44.440", "5.500");
                    dashboard.ResPos = new CoordinatePos("1.100", "22.220", "333.333", "44.440", "5.500");
                    dashboard.WpPos = new CoordinatePos("1.100", "22.220", "333.333", "44.440", "5.500");
                    dashboard.RPos = new CoordinatePos("1.100", "22.220", "333.333", "44.440", "5.500");
                    dashboard.ProgramContent = "#573=0;/r/n#574=1;/r/nT0101;/r/nG00X1;/r/nG00X2;/r/nstopre;/r/nG1 Y-45;/r/nM109;/r/nH25=2;/r/nstropre;/r/n";
                    dashboard.ProcessInfo = new Dictionary<string, string>() { { "M", "1.100" }, { "S", "22.220" }, { "FC", "333.333" }, { "WkCurrent", "4444.444" }, { "RunTime", "555.555" }, { "CycleTime", "66.666" } };
                    dashboard.AxisLoad = new CoordinatePos("250", "200", "150", "100", "50");
                    dashboard.SpindleLoad = "30";
                    //dashboard.SpindleLoad = "30";
                    dashboard.GaugeValue = new Dictionary<string, string>() { { "FEEDRATE", "99" }, { "RAPID", "20" }, { "SPINDLE", "50" } };
                    dashboard.ModeSelect = "5"; // 1 ~ 7
                    dashboard.Signals = new List<string>() { "8", "10", "12", "14", "16", "18", "20", "22", "24", "26", "28", "30", "32", "34", "36", "40" }; // 33
                                                                                                                                                              //轉成JSON格式, 須在Web.config中設中MaxJsonLength
                    string json = JsonConvert.SerializeObject(dashboard);

                    //dashboard machine name
                    //Control[] controls = new Control[8] { radLabel57, radLabel58, radLabel60, radLabel61, radLabel62, radLabel63, radLabel64, radLabel65 };
                    label300.Text = machines[Global.selectedmachineno].Name;
                    //label362.Text = controls[Global.selectedmachineno].Text;
                    label358.Text = Global.MachineNames[Global.selectedmachineno];
                }
                else
                {
                    button2.Enabled = false;
                    button2.Visible = false;

                    button4.Enabled = false;
                    button4.Visible = false;

                    //dashboard axis name 
                    Control[][] dashboard_axisname_controls = new Control[5][];
                    dashboard_axisname_controls[0] = new Control[5] { label254, label264, label269, label308, label344 }; // 1st row axis name , all these labels text are same
                    dashboard_axisname_controls[1] = new Control[5] { label255, label265, label270, label309, label343 }; // 2nd row axis name
                    dashboard_axisname_controls[2] = new Control[5] { label256, label266, label271, label310, label342 }; // 3rd row axis name
                    dashboard_axisname_controls[3] = new Control[5] { label257, label267, label272, label311, label341 }; // 4th row axis name
                    dashboard_axisname_controls[4] = new Control[5] { label258, label268, label273, label312, label340 }; // 5th row axis name

                    for (int i = 0; i < 5; i++) // there are 5 rows
                    {
                        for (int j = 0; j < 5; j++)
                        {
                            dashboard_axisname_controls[i][j].Text = "";
                        }
                    }

                    //dashboard coordinate , dashboard servo load
                    Control[][] dashboard_axisvalue_controls = new Control[5][];
                    dashboard_axisvalue_controls[0] = new Control[5] { label259, label274, label279, label313, label292 }; // 1st row axis value , [0]~[3]:coor  [4]:load
                    dashboard_axisvalue_controls[1] = new Control[5] { label260, label275, label280, label314, label293 }; // 2nd row axis value
                    dashboard_axisvalue_controls[2] = new Control[5] { label261, label276, label281, label315, label294 }; // 3rd row axis value
                    dashboard_axisvalue_controls[3] = new Control[5] { label262, label277, label282, label316, label295 }; // 4th row axis value
                    dashboard_axisvalue_controls[4] = new Control[5] { label263, label278, label283, label317, label296 }; // 5th row axis value
                    RadProgressBar[] radProgressBars = new RadProgressBar[5] { radProgressBar1, radProgressBar2, radProgressBar3, radProgressBar4, radProgressBar5 };

                    for (int i = 0; i < 5; i++) // there are 5 rows
                    {
                        for (int j = 0; j < 5; j++)
                        {
                            dashboard_axisvalue_controls[i][j].Text = "";
                        }
                        radProgressBars[i].Value1 = 0;
                    }

                    //dashboard executing program
                    label285.Text = "";

                    //dashboard M S F WKcurrent 
                    label286.Text = "";
                    label287.Text = "";
                    label288.Text = "";
                    label291.Text = "";

                    //dashboard op time cycle time
                    label289.Text = "";
                    label290.Text = "";

                    //dashboard spindle load    
                    //label346.Text = "主軸負載";
                    string stringValue0;                                                                                //211118
                    stringDisplayDic.TryGetValue("_page12_string1", out stringValue0);                                  //211118
                    label346.Text = stringValue0;                                                                      //211118
                    label347.Text = "";
                    radProgressBar6.Value1 = 0;


                    //dashboard mode, O, N
                    label348.Text = "";
                    label350.Text = "";
                    label352.Text = "";

                    //dashboard io
                    dashboardModeselect(0, 0, 0, 0, 0, 0, 0);
                    dashboardArea1(false, false, false, false, false, false, false, false);
                    dashboardArea2(false, false, false, false);
                    dashboardArea3(false, false, false, false, false, false, false, false, false);
                    dashboardArea4(false, false, false, false, false, false, false, false, false, false, false, false);

                    ////dashboard override                        
                    radRadialGauge1.Value = 0;
                    radRadialGauge2.Value = 0;
                    label357.Text = "0";
                    radRadialGauge3.Value = 0;

                    //dashboard machine name
                    //Control[] controls = new Control[8] { radLabel57, radLabel58, radLabel60, radLabel61, radLabel62, radLabel63, radLabel64, radLabel65 };
                    //if ((Global.cncIP[0] == "") && (Global.cncIP[1] == "") && (Global.cncIP[2] == "") && (Global.cncIP[3] == "")
                    //    && (Global.cncIP[4] == "") && (Global.cncIP[5] == "") && (Global.cncIP[6] == "") && (Global.cncIP[7] == ""))
                    if (Global.IPs.Any<string>())
                    {
                        label300.Text = "";
                        //label362.Text = "";
                        label358.Text = "";
                    }
                    else
                    {
                        label300.Text = machines[Global.selectedmachineno].Name;
                        //label362.Text = controls[Global.selectedmachineno].Text;
                        label358.Text = Global.MachineNames[Global.selectedmachineno];
                    }
                }



                //myStaffIDLast = myStaffID;
                string strAlmMsgEmail = "";
                if (AlmMsgEmailList.Count != 0 && emailsending == false)
                {
                    string[] stringValueEmail = new string[8];
                    ResourceManager rm = new ResourceManager(typeof(Resx.Email));
                    stringValueEmail[0] = rm.GetString("machineNo");
                    stringValueEmail[1] = rm.GetString("alarmNo");
                    stringValueEmail[2] = rm.GetString("alarmMsg");
                    stringValueEmail[3] = rm.GetString("type");
                    stringValueEmail[4] = rm.GetString("program");
                    stringValueEmail[5] = rm.GetString("block");
                    stringValueEmail[6] = rm.GetString("tool");
                    stringValueEmail[7] = rm.GetString("time");
                    //stringDisplayDic.TryGetValue("_page11_emailstring1", out stringValueEmail[0]);
                    //stringDisplayDic.TryGetValue("_page11_emailstring2", out stringValueEmail[1]);
                    //stringDisplayDic.TryGetValue("_page11_emailstring3", out stringValueEmail[2]);
                    //stringDisplayDic.TryGetValue("_page11_emailstring4", out stringValueEmail[3]);
                    //stringDisplayDic.TryGetValue("_page11_emailstring5", out stringValueEmail[4]);
                    //stringDisplayDic.TryGetValue("_page11_emailstring6", out stringValueEmail[5]);
                    //stringDisplayDic.TryGetValue("_page11_emailstring7", out stringValueEmail[6]);
                    //stringDisplayDic.TryGetValue("_page11_emailstring8", out stringValueEmail[7]);

                    for (int i = 0; i < AlmMsgEmailList.Count; i++)
                    {
                        //strAlmMsgEmail += "<" + "機台編號:" + AlmMsgEmailList[i].MachineID.ToString() + "> \r\n"
                        //                + "[" + "異警號碼:" + AlmMsgEmailList[i].AlarmID + "] \r\n"
                        //                + "[" + "異警訊息:" + AlmMsgEmailList[i].AlarmMsg + "] \r\n"
                        //                + "[" + "異警次號碼:" + AlmMsgEmailList[i].AlmSecondaryID + "] \r\n"
                        //                + "(" + "程式號:" + AlmMsgEmailList[i].ProgramName + ") \r\n"
                        //                + "(" + "單節號:" + AlmMsgEmailList[i].intBlklabel.ToString() + ") \r\n"
                        //                + "(" + "刀號:" + AlmMsgEmailList[i].intT_number.ToString() + ") \r\n"
                        //                + "(" + "時間:" + AlmMsgEmailList[i].stringTime + ") \r\n"
                        //                + "----------------------------------------\r\n";
                        strAlmMsgEmail += "<" + stringValueEmail[0] + AlmMsgEmailList[i].MachineID.ToString() + " > \r\n"
                                        + "[" + stringValueEmail[1] + AlmMsgEmailList[i].AlarmID + "] \r\n"
                                        + "[" + stringValueEmail[2] + AlmMsgEmailList[i].AlarmMsg + "] \r\n"
                                        + "[" + stringValueEmail[3] + AlmMsgEmailList[i].AlmSecondaryID + "] \r\n"
                                        + "(" + stringValueEmail[4] + AlmMsgEmailList[i].ProgramName + ") \r\n"
                                        + "(" + stringValueEmail[5] + AlmMsgEmailList[i].intBlklabel.ToString() + ") \r\n"
                                        + "(" + stringValueEmail[6] + AlmMsgEmailList[i].intT_number.ToString() + ") \r\n"
                                        + "(" + stringValueEmail[7] + AlmMsgEmailList[i].stringTime + ") \r\n"
                                        + "----------------------------------------\r\n";
                    };
                    if (checkBox2.Checked == true) sendGmail(strAlmMsgEmail);
                    AlmMsgEmailList.Clear();
                }


                sw_total.Stop();
            }
            catch (Exception ex)
            {
                string Msg = ex.Message;
                Task.Factory.StartNew(() =>
                {
                    MessageBox.Show("timer1_Tick 7" + " Error.\r\n" + "Message : " + ex.Message);
                });
            }
        }


        private void MainForm_Load(object sender, EventArgs e)
        {
            staffTableAdapter1.Fill(kafoDataSet.Staff);
            machineTableAdapter.FillByMachineCount(kafoDataSet.Machine, Global.MachineCount);
            SetMachineNamesRelatedItems();
        }

        private void radPageView1_PageIndexChanged(object sender, RadPageViewIndexChangedEventArgs e)
        {
            var x = radPageView1.SelectedPage;
            int y = 0;
        }

        private void LoggedInOut(object sender, EventArgs e)
        {
            AuthorityUpdate();
            bool loggedIn = sender is LogInPanel;
            radPageView1.SelectedPage = loggedIn ? pageMachineState : pageUser;
            timer2.Enabled = loggedIn;

            var sqlHistoryStruct = sqlHistory[0];
            sqlHistoryStruct.intStaffID = Global.intStaffID;
            sqlHistory[0] = sqlHistoryStruct;

            // 變更圖片
            if (!loggedIn)
            {
                logInPanel.UserImage = Image.FromFile($"{UserPhotoFilePath}Null.bmp");
            }
            Image userImg = logInPanel.UserImage;
            pageUser.Image = userImg;
            logOutPanel.UserImage = userImg;

            // 切換panel
            UserControl currentPanel, toChangePanel;
            if (loggedIn)
            {
                currentPanel = logInPanel;
                toChangePanel = logOutPanel;
                logOutPanel.UserName = logInPanel.UserName;
            }
            else
            {
                currentPanel = logOutPanel;
                toChangePanel = logInPanel;
            }
            tableLayoutPanel4.Controls.Remove(currentPanel);
            tableLayoutPanel4.Controls.Add(toChangePanel, 1, 1);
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
        /// <summary>
        /// 讀取resx裡的字串，顯示錯誤訊息用
        /// </summary>
        /// <param name="key"></param>
        public void ShowDialog(string key)
        {
            ResourceManager rm = new ResourceManager($"{projectName}.Resx.Dialogs", Assembly.GetExecutingAssembly());
            MessageBox.Show(rm.GetString(key));
        }
        enum State2Number
        {
            offline = -1,
            idle = 0,
            run = 1,
            prepare = 2,
            alarm = 3,
            softwareClosed = 100,
            softwareOpen = 101
        }
        /// <summary>
        /// 取得狀態字串
        /// </summary>
        /// <param name="cultureName">選擇性parameter</param>
        /// <returns></returns>
        private Dictionary<string, string> GetStates(string cultureName = null)
        {
            Dictionary<string, string> states = new Dictionary<string, string>();
            ResourceManager rm = new ResourceManager($"{projectName}.Resx.MachineStates", Assembly.GetExecutingAssembly());
            CultureInfo culture = cultureName == null ? CultureInfo.CurrentUICulture : CultureInfo.GetCultureInfo(cultureName);
            ResourceSet rs = rm.GetResourceSet(culture, true, true);
            foreach (DictionaryEntry entry in rs)
            { states.Add(entry.Key.ToString(), entry.Value.ToString()); }
            return states;
        }
        #region 稼動率
        /// <summary>
        /// 開始日期晚於結束日期時，跳回選擇前的日期，反之則不會。
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void dateTimePicker_utilDate_ValueChanging(object sender, ValueChangingEventArgs e)
        {
            // 切換語言時會把日期轉換為字串，然後invoke event
            // 但是因為不是需要處理的狀況，所以直接return即可
            if (e.NewValue.GetType() == typeof(string))
            { return; }

            RadDateTimePicker timePicker = (RadDateTimePicker)sender;
            DateTime newDateTime = (DateTime)e.NewValue;
            if (timePicker.Name == "dateTimePicker_utilStartDate" && newDateTime > dateTimePicker_utilEndDate.Value.Date
                || timePicker.Name == "dateTimePicker_utilEndDate" && dateTimePicker_utilStartDate.Value.Date > newDateTime)
            {
                e.Cancel = true;
                // 顯示提示時要用Task，dateTimePicker才不會有顯示錯誤
                Task.Run(() =>
                {
                    ShowDialog("dateSpanError");
                });
            }
        }

        //Utilization[] Utilizations;
        DataTable utilList;
        DataSet[] utilSQLResults;
        List<int> itemIndices;
        private async void button_utilShowChart_Click(object sender, EventArgs e)
        {
            if (Global.IPs.Where(ip => string.IsNullOrEmpty(ip)).Count() == Global.MachineCount)
            {
                ShowDialog("noConnectedMachine");
                return;
            }
            #region 圖表語言
            Dictionary<string, string> states = GetStates();
            ResourceManager rm = new ResourceManager($"{projectName}.Resx.Utilization.Export", Assembly.GetExecutingAssembly());
            states.Add("utilization", rm.GetString("utilization"));

            rm = new ResourceManager($"{projectName}.Resx.Utilization.List", Assembly.GetExecutingAssembly());
            ResourceSet rs = rm.GetResourceSet(CultureInfo.CurrentUICulture, true, true);
            Dictionary<string, string> listTitles = new Dictionary<string, string>();
            foreach (DictionaryEntry entry in rs)
            { listTitles.Add(entry.Key.ToString().ToLower(), entry.Value.ToString()); }
            #endregion
            Cursor.Current = Cursors.WaitCursor;
            #region 時間相關
            DateTime startDateTime = (DateTime)timePicker_utilStartTime.Value;
            TimeSpan startTime_timeSpan = new TimeSpan(startDateTime.Hour, startDateTime.Minute, 0);

            DateTime endDateTime = (DateTime)timePicker_utilEndTime.Value;
            TimeSpan endTime_timeSpan = new TimeSpan(endDateTime.Hour, endDateTime.Minute, 0);

            TimeSpan restTime_timeSpan = (TimeSpan)timeSpanPicker_utilRestTime.Value;

            DateTime dateTimeNow = DateTime.Now;
            DateTime startDate = radioButton_selfDefined.IsChecked ? dateTimePicker_utilStartDate.Value.Date : dateTimeNow.Date;
            DateTime endDate = radioButton_selfDefined.IsChecked ? dateTimePicker_utilEndDate.Value.Date : dateTimeNow.Date;
            startDateTime = startDate + startTime_timeSpan;
            // 確認開始日期時間不是在未來
            if (startDateTime > dateTimeNow)
            {
                ShowDialog("startTimeInTheFutureError");
                return;
            }
            endDateTime = endDate + endTime_timeSpan;
            #region sql連線用
            string sqlStartDate = startDate.ToString("yyyy-MM-dd HH:mm:ss.fff"); // 雖然有時間，但實際會用到的只有日期
            string sqlEndDate = endDate.ToString("yyyy-MM-dd HH:mm:ss.fff"); // 雖然有時間，但實際會用到的只有日期
            string sqlStartTime = startDateTime.ToString("HH:mm");
            string sqlEndTime = endDateTime.ToString("HH:mm");
            #endregion
            #region 判斷時間
            if (startDateTime >= endDateTime)
            {
                ShowDialog("timeSpanError");
                return;
            }
            if (checkBox_restTime.Checked)
            {
                // 總天數 = 天數差 + 1
                double dayDiff = (endDate - startDate).TotalDays; // 天數差
                TimeSpan timeDiff = endTime_timeSpan - startTime_timeSpan;
                if (timeDiff < TimeSpan.Zero)
                { timeDiff += new TimeSpan(24, 0, 0); }
                else
                { dayDiff++; }
                if (restTime_timeSpan.TotalSeconds >= timeDiff.TotalSeconds * dayDiff)
                {
                    ShowDialog("restTimeGreaterThanChosenTimeError");
                    return;
                }
            }
            #endregion
            #endregion
            #region 機台單/多選
            itemIndices = new List<int>();
            if (radioButton_utilMultiMachine.IsChecked)
            {
                itemIndices.AddRange(checkedDropDownList_util.CheckedItems.Select(i => Convert.ToInt32(i.Value)).ToArray());
            }
            else
            {
                itemIndices.Add(Convert.ToInt32(dropDownList_util.SelectedValue));
            }
            itemIndices.Sort();
            utilSQLResults = new DataSet[itemIndices.Count];
            for (int i = 0; i < itemIndices.Count; i++)
            { utilSQLResults[i] = new DataSet(); }
            #endregion
            Task listTask = Task.Run(() =>
            {
                DataTable dt = new DataTable();
                using (SqlConnection Conn = new SqlConnection(Settings.Default.KafoConnectionString))
                {
                    string selectedItemIndices = string.Join(",", itemIndices);
                    SqlCommand cmd = new SqlCommand
                    {
                        CommandText = "dbo.usp_getUtilization_list",
                        Connection = Conn,
                        CommandType = CommandType.StoredProcedure
                    };
                    cmd.Parameters.Add("@MachineID", SqlDbType.NVarChar).Value = selectedItemIndices; // 1,2,3,4,5...
                    cmd.Parameters.Add("@startDate", SqlDbType.DateTime).Value = sqlStartDate;
                    cmd.Parameters.Add("@endDate", SqlDbType.DateTime).Value = sqlEndDate;
                    cmd.Parameters.Add("@startTime", SqlDbType.DateTime).Value = sqlStartTime;
                    cmd.Parameters.Add("@endTime", SqlDbType.DateTime).Value = sqlEndTime;

                    Conn.Open();
                    SqlDataReader dataReader = cmd.ExecuteReader();
                    dt.Load(dataReader);
                    dataReader.Close();
                    Conn.Close();
                }
                // 狀態和時間調整顯示方式
                DataColumn columnState = new DataColumn("State_Text", typeof(string));
                DataColumn columnTime = new DataColumn("FormattedTime", typeof(string));
                dt.Columns.Add(columnState);
                dt.Columns.Add(columnTime);
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    dt.Rows[i]["State_Text"] = states[((State2Number)Convert.ToInt32(dt.Rows[i]["State"])).ToString()];
                    dt.Rows[i]["FormattedTime"] = ((DateTime)dt.Rows[i]["Time"]).ToString(Culture);
                }
                int colStateIndex = dt.Columns["State"].Ordinal;
                dt.Columns["State_Text"].SetOrdinal(colStateIndex);
                dt.Columns.Remove("State");
                dt.Columns["State_Text"].ColumnName = "State";
                int colTimeIndex = dt.Columns["Time"].Ordinal;
                dt.Columns["FormattedTime"].SetOrdinal(colTimeIndex);
                dt.Columns.Remove("Time");
                dt.Columns["FormattedTime"].ColumnName = "Time";
                dt.Columns.Remove("HistoryID");
                dt.Columns.Remove("MachineID");

                // 轉換標題語言
                foreach (DataColumn col in dt.Columns)
                {
                    col.ColumnName = listTitles[col.ColumnName.ToLower().Replace(" ", "")];
                }
                utilList = dt;
            });
            Task chartTask = Task.Run(() =>
            {
                for (int i = 0; i < itemIndices.Count; i++)
                {
                    DataTable dt = new DataTable();
                    SqlDataAdapter sqlDataAdapter = new SqlDataAdapter();
                    using (SqlConnection Conn = new SqlConnection(Settings.Default.KafoConnectionString))
                    {
                        SqlCommand cmd = new SqlCommand
                        {
                            CommandText = "dbo.usp_getUtilization_chart",
                            Connection = Conn,
                            CommandType = CommandType.StoredProcedure
                        };
                        sqlDataAdapter.SelectCommand = cmd;
                        cmd.Parameters.Add("@MachineID", SqlDbType.NVarChar).Value = itemIndices[i];
                        cmd.Parameters.Add("@startDate", SqlDbType.DateTime).Value = sqlStartDate;
                        cmd.Parameters.Add("@endDate", SqlDbType.DateTime).Value = sqlEndDate;
                        cmd.Parameters.Add("@startTime", SqlDbType.DateTime).Value = sqlStartTime;
                        cmd.Parameters.Add("@endTime", SqlDbType.DateTime).Value = sqlEndTime;
                        if (checkBox_restTime.Checked)
                        { cmd.Parameters.Add("@restTime", SqlDbType.Time).Value = restTime_timeSpan; }
                        Conn.Open();
                        cmd.ExecuteNonQuery();
                        sqlDataAdapter.Fill(utilSQLResults[i]);
                        Conn.Close();
                    }
                    utilSQLResults[i].Tables[1].PrimaryKey = new DataColumn[] { utilSQLResults[i].Tables[1].Columns["state"] };
                }
            });
            // 列表
            if (radioButton_util_typeList.IsChecked)
            {
                panel_utilChart.Controls.Clear();
                panel_utilChart.BackColor = Color.Black;
                await listTask;
                DataGridView list = new DataGridView
                {
                    DataSource = utilList,
                    ForeColor = Color.White,
                    BackgroundColor = Color.Black,
                    GridColor = SystemColors.ControlDarkDark,
                    DefaultCellStyle = new DataGridViewCellStyle
                    {
                        BackColor = Color.Black,
                        ForeColor = Color.White,
                        WrapMode = DataGridViewTriState.False,
                        Alignment = DataGridViewContentAlignment.MiddleCenter,
                    },
                    CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                    AlternatingRowsDefaultCellStyle = new DataGridViewCellStyle
                    {
                        BackColor = Color.FromArgb(43, 43, 43),
                        ForeColor = Color.White
                    },
                    EnableHeadersVisualStyles = false,
                    ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
                    {
                        BackColor = Color.Black,
                        ForeColor = Color.White,
                        Alignment = DataGridViewContentAlignment.MiddleCenter
                    },
                    ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single,
                    RowHeadersDefaultCellStyle = new DataGridViewCellStyle
                    {
                        BackColor = Color.Black,
                        ForeColor = Color.White,
                        Alignment = DataGridViewContentAlignment.MiddleCenter
                    },
                    RowHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single,
                    AllowUserToAddRows = false,
                    AllowUserToDeleteRows = false,
                    AllowUserToResizeColumns = true,
                    ReadOnly = true,
                    AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                    Dock = DockStyle.Fill,
                };
                list.CellFormatting += UtilizationList_CellFormatting;
                list.Tag = Culture;
                panel_utilChart.Controls.Add(list);
            }
            else
            {
                panel_utilChart.Controls.Clear();
                panel_utilChart.BackColor = Color.LightGray;
                int selectedMachineCount = itemIndices.Count();
                // 長條圖
                if (radioButton_util_typeBar.IsChecked)
                {
                    #region 畫面設定
                    int chartHeight = 130;
                    TableLayoutPanel panel = new TableLayoutPanel
                    {
                        Height = chartHeight * itemIndices.Count(),
                        Dock = DockStyle.Top,
                        ColumnCount = 4,
                        RowCount = itemIndices.Count(),
                    };
                    panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 5));
                    panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 5));
                    panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 95));
                    panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 5));
                    for (int i = 0; i < itemIndices.Count; i++)
                    { panel.RowStyles.Add(new RowStyle(SizeType.Absolute, chartHeight)); }
                    panel_utilChart.Controls.Add(panel);
                    #endregion

                    // 確保繪製legends時各狀態的百分比已計算完成
                    await chartTask;

                    for (int i = 0; i < selectedMachineCount; i++)
                    {
                        #region 圖表設定
                        Label label = new Label
                        {
                            Text = machines[itemIndices[i] - 1].Name,
                            Dock = DockStyle.Fill,
                            TextAlign = ContentAlignment.MiddleRight,
                            Font = new Font("微軟正黑體", 12, System.Drawing.FontStyle.Bold),
                            ForeColor = Color.Black
                        };
                        panel.Controls.Add(label, 1, i);
                        Chart c = new Chart
                        {
                            Dock = DockStyle.Fill,
                            BackColor = Color.Transparent
                        };
                        Axis axisX = new Axis
                        {
                            TitleFont = new Font("微軟正黑體", 12, System.Drawing.FontStyle.Bold),
                            TextOrientation = TextOrientation.Horizontal,
                            Maximum = 1.2,
                            Minimum = 0.8,
                            LabelStyle = new LabelStyle { Enabled = false },
                            MajorTickMark = new TickMark { Enabled = false }
                        };
                        Axis axisY = new Axis
                        {
                            MajorGrid = new Grid
                            {
                                LineDashStyle = ChartDashStyle.Dot
                            },
                            LabelStyle = new LabelStyle
                            {
                                Format = "yyyy-MM-dd\nHH:mm",
                            },
                            Minimum = startDateTime.ToOADate(),
                            Maximum = endDateTime.ToOADate()
                        };
                        ChartArea ca = new ChartArea
                        {
                            AxisX = axisX,
                            AxisY = axisY,
                            BackColor = Color.Transparent,
                            Position = new ElementPosition(1, 20, 72, 60)
                        };
                        Series s = new Series
                        {
                            ChartType = SeriesChartType.RangeBar,
                            YValueType = ChartValueType.DateTime,
                            CustomProperties = "PointWidth=0.4",
                            IsVisibleInLegend = false
                        };
                        Legend legend = new Legend
                        {
                            Alignment = StringAlignment.Center,
                            BackColor = Color.Transparent,
                            Font = new Font("微軟正黑體", 11),
                            LegendStyle = LegendStyle.Table,
                            TitleAlignment = StringAlignment.Center,
                        };
                        legend.CellColumns.Add(new LegendCellColumn() { ColumnType = LegendCellColumnType.SeriesSymbol });
                        legend.CellColumns.Add(new LegendCellColumn());
                        legend.CellColumns.Add(new LegendCellColumn());
                        c.Legends.Add(legend);
                        c.ChartAreas.Add(ca);
                        c.Series.Add(s);
                        #endregion
                        DataTable dt = utilSQLResults[i].Tables[0];
                        int timeTablerowCount = dt.Rows.Count;

                        for (int j = 0; j < timeTablerowCount; j++)
                        {
                            double[] startAndEndTime = new double[]{
                                ((DateTime)dt.Rows[j]["fromTime"]).ToOADate(),
                                ((DateTime)dt.Rows[j]["toTime"]).ToOADate()
                            };
                            DataPoint dataPoint = new DataPoint(1, startAndEndTime)
                            {
                                Color = State2Color(Convert.ToInt32(dt.Rows[j]["state"]))
                            };
                            c.Series[0].Points.Add(dataPoint);
                        }
                        #region legends
                        for (int j = 0; j < utilSQLResults[i].Tables[1].Rows.Count; j++)
                        {
                            sbyte state = Convert.ToSByte(utilSQLResults[i].Tables[1].Rows[j][0]);
                            legend.CustomItems.Add(new LegendItem
                            {
                                BorderColor = Color.Transparent,
                                Color = State2Color(state)
                            });
                            legend.CustomItems[j].Cells.Add(new LegendCell
                            {
                                CellType = LegendCellType.SeriesSymbol
                            });
                            legend.CustomItems[j].Cells.Add(new LegendCell
                            {
                                Text = states[((State2Number)state).ToString()].Replace(' ', '\n')
                            });
                            legend.CustomItems[j].Cells.Add(new LegendCell
                            {
                                Text = $"{utilSQLResults[i].Tables[1].Rows.Find(state)["percentage"]}%"
                            });
                        }
                        #endregion
                        panel.Controls.Add(c, 2, i);
                    }
                }
                // 圓餅圖
                else
                {
                    const int panelColCount = 4;
                    int panelRowCount = itemIndices.Count() / panelColCount;
                    if (itemIndices.Count() % panelColCount != 0)
                    { panelRowCount++; }
                    TableLayoutPanel tPanel = new TableLayoutPanel
                    {
                        Dock = DockStyle.Fill,
                        ColumnCount = panelColCount,
                        RowCount = panelRowCount,
                        AutoScroll = true
                    };
                    for (int i = 0; i < panelColCount; i++)
                    {
                        tPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100 / panelColCount));
                    }
                    panel_utilChart.Controls.Add(tPanel);
                    int col = 0, row = 0;
                    await chartTask;
                    for (int i = 0; i < selectedMachineCount; i++)
                    {
                        #region 圖表設定
                        Chart c = new Chart()
                        {
                            BackColor = Color.Transparent,
                            BorderlineColor = Color.Gray,
                            BorderlineDashStyle = ChartDashStyle.Dot,
                            Palette = ChartColorPalette.None,
                            Dock = DockStyle.Fill
                        };
                        ChartArea ca = new ChartArea() { BackColor = Color.Transparent };
                        Legend legend = new Legend
                        {
                            Alignment = StringAlignment.Center,
                            BackColor = Color.Transparent,
                            Font = new Font("微軟正黑體", 9.8f),
                            Title = machines[itemIndices[i] - 1].Name,
                            TitleFont = new Font("微軟正黑體", 12),
                            TitleAlignment = StringAlignment.Center,
                            TitleSeparator = LegendSeparatorStyle.ThickLine,
                            MaximumAutoSize = 100
                        };
                        legend.CellColumns.Add(new LegendCellColumn() { ColumnType = LegendCellColumnType.SeriesSymbol });
                        legend.CellColumns.Add(new LegendCellColumn() { Text = "#LABEL" });
                        legend.CellColumns.Add(new LegendCellColumn() { Text = "#LEGENDTEXT" });
                        legend.CellColumns.Add(new LegendCellColumn() { Text = "#VAL{P}" });
                        c.ChartAreas.Add(ca);
                        c.Legends.Add(legend);
                        Series s = new Series
                        {
                            ChartType = SeriesChartType.Pie,
                            ChartArea = "ChartArea1",
                            CustomProperties = "PieLabelStyle=Disabled"
                        };
                        #endregion
                        int percentTableRowCount = utilSQLResults[i].Tables[1].Rows.Count;
                        DataRowCollection percentTableRows = utilSQLResults[i].Tables[1].Rows;
                        DataRow percentTableRow;
                        List<DataPoint> points = new List<DataPoint>();
                        for (int j = 0; j < percentTableRowCount; j++)
                        {
                            percentTableRow = utilSQLResults[i].Tables[1].Rows[j];
                            points.Add(new DataPoint(0, Convert.ToDouble(percentTableRow["percentage"]) / 100)
                            {
                                Label = states[((State2Number)Convert.ToSByte(percentTableRow["state"])).ToString()].Replace(' ', '\n'),
                                LegendText = $"{percentTableRow["h"]}h {percentTableRow["m"]}m {percentTableRow["s"]}s",
                                Color = State2Color(Convert.ToSByte(percentTableRow["state"]))
                            });
                        }

                        //DataPoint[] points = new DataPoint[]
                        //{
                        //    new DataPoint(0, Utilizations[i].Percent[2]){Label = states["run"], LegendText = GetTimeSpanString(Utilizations[i].Time[2]) },
                        //    new DataPoint(0, Utilizations[i].Percent[3]){Label = states["prepare"], LegendText = GetTimeSpanString(Utilizations[i].Time[3]) },
                        //    new DataPoint(0, Utilizations[i].Percent[4]){Label = states["alarm"], LegendText = GetTimeSpanString(Utilizations[i].Time[4]) },
                        //    new DataPoint(0, Utilizations[i].Percent[1]){Label = states["idle"], LegendText = GetTimeSpanString(Utilizations[i].Time[1]) },
                        //    new DataPoint(0, Utilizations[i].Percent[0]){Label = states["offline"], LegendText = GetTimeSpanString(Utilizations[i].Time[0]) },
                        //    new DataPoint(0, Utilizations[i].NoDataPercent){
                        //        Color = Color.Transparent,
                        //        BorderColor = Color.Black,
                        //        Label = states["softwareClosed"].Replace(' ', '\n'),
                        //        LegendText = GetTimeSpanString(Utilizations[i].NoDataTime) }
                        //};
                        // 因為軟體關閉的區塊有邊框，其他的區塊也要設定邊框(預設為Color.Empty)圓餅圖才不會有向內凹的感覺
                        //for (int j = 0; j < points.Count - 1; j++)
                        //{
                        //    points[j].BorderColor = c.PaletteCustomColors[j];
                        //}
                        // 稼動率legend
                        legend.CustomItems.Add(new LegendItem());
                        legend.CustomItems[0].Cells.Add(new LegendCell());
                        legend.CustomItems[0].Cells.Add(new LegendCell(states["utilization"]) { CellType = LegendCellType.Text });
                        legend.CustomItems[0].Cells.Add(new LegendCell());
                        legend.CustomItems[0].Cells.Add(new LegendCell($"{utilSQLResults[i].Tables[2].Rows[0][0]}%"));
                        foreach (DataPoint dp in points)
                        {
                            s.Points.Add(dp);
                        }
                        c.Series.Add(s);
                        tPanel.Controls.Add(c, col++, row);
                        if (col == panelColCount)
                        {
                            col = 0;
                            row++;
                        }
                    }
                }
            }

            Cursor.Current = Cursors.Default;
        }

        /// <summary>
        /// 設定稼動率列表中狀態一行的背景顏色+字型顏色
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void UtilizationList_CellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.ColumnIndex != 4) return;
            string state = "-1";
            try
            {
                DataGridView dataGridView = (DataGridView)sender;
                // Tag裡存放稼動率列表生成時的語言
                Dictionary<string, string> formerStates = GetStates(dataGridView.Tag.ToString());
                state = formerStates.First(x => x.Value == e.Value.ToString()).Key.ToString();
                int stateNum = Convert.ToInt32(Enum.Parse(typeof(State2Number), state));
                Color backColor = State2Color(stateNum);
                e.CellStyle.BackColor = backColor;
                // idle or prepare
                if (e.CellStyle.BackColor == Color.White || e.CellStyle.BackColor == Color.FromArgb(255, 242, 0))
                { e.CellStyle.ForeColor = Color.Black; }
            }
            catch
            {
                return;
            }
        }

        private void button_utilExport_Click(object sender, EventArgs e)
        {
            if (Global.IPs.Where(ip => string.IsNullOrEmpty(ip)).Count() == Global.MachineCount || utilSQLResults == null)
            {
                ShowDialog("noConnectedMachine");
                return;
            }

            // 顯示進度條
            using (WaitForm waitForm = new WaitForm(ExportUtilizationExcel))
            {
                waitForm.ShowDialog();
            }
            void ExportUtilizationExcel()
            {
                #region 語言
                Dictionary<string, string> states = GetStates();
                Dictionary<string, string> wordsForExcel = new Dictionary<string, string>();
                string[] resxFiles = { $"{projectName}.Resx.Utilization.Export", $"{projectName}.Resx.Utilization.List" };
                foreach (string file in resxFiles)
                {
                    ResourceManager rm = new ResourceManager(file, Assembly.GetExecutingAssembly());
                    ResourceSet rs = rm.GetResourceSet(CultureInfo.CurrentUICulture, true, true);
                    foreach (DictionaryEntry entry in rs)
                    { wordsForExcel.Add(entry.Key.ToString(), entry.Value.ToString()); }
                }
                #endregion
                string pathFile = textBox_outputDirctory.Text + "\\" + DateTime.Now.ToString("yyyyMMdd-HHmmss");

                Excel.Application excelApp = new Excel.Application
                {
                    Visible = false,
                    DisplayAlerts = false
                };
                Excel._Workbook workbook;
                Excel._Worksheet worksheet;
                Excel.Range range;

                object misValue = Missing.Value;

                excelApp.Workbooks.Add(Type.Missing);

                workbook = excelApp.Workbooks[1];
                workbook.Activate();
                try
                {
                    #region 列表
                    // 引用第一個工作表
                    worksheet = (Excel._Worksheet)workbook.Worksheets[1];
                    // 命名工作表的名稱
                    worksheet.Name = wordsForExcel["list"];

                    string stringValue;
                    #region 列表頁項目標題
                    // 選擇機台
                    worksheet.Range["B2:C2"].Merge();
                    worksheet.Cells[2, 2] = wordsForExcel["selectedMachines"];
                    // 選擇日期起點
                    worksheet.Range["B3:C3"].Merge();
                    worksheet.Cells[3, 2] = wordsForExcel["startDate"];
                    // 選擇日期終點
                    worksheet.Range["B4:C4"].Merge();
                    worksheet.Cells[4, 2] = wordsForExcel["endDate"];
                    // 選擇時間起點
                    worksheet.Range["B5:C5"].Merge();
                    worksheet.Cells[5, 2] = wordsForExcel["startTime"];
                    // 選擇時間終點
                    worksheet.Range["B6:C6"].Merge();
                    worksheet.Cells[6, 2] = wordsForExcel["endTime"];
                    // 設定休息長度
                    worksheet.Range["B7:C7"].Merge();
                    worksheet.Cells[7, 2] = wordsForExcel["restTime"];
                    #endregion
                    #region 跨欄置中
                    worksheet.Range["D2:E2"].Merge();
                    worksheet.Range["D3:E3"].Merge();
                    worksheet.Range["D4:E4"].Merge();
                    worksheet.Range["D5:E5"].Merge();
                    worksheet.Range["D6:E6"].Merge();
                    worksheet.Range["D7:E7"].Merge();
                    #endregion

                    worksheet.Cells[2, 4] = string.Join(", ", itemIndices.Select(x => machines[x - 1].Name));
                    worksheet.Cells[3, 4] = radioButton_selfDefined.IsChecked ? dateTimePicker_utilStartDate.Value.Date : DateTime.Today;
                    worksheet.Cells[4, 4] = radioButton_selfDefined.IsChecked ? dateTimePicker_utilEndDate.Value.Date : DateTime.Today;
                    TimeSpan startTime = ((DateTime)timePicker_utilStartTime.Value).TimeOfDay;
                    TimeSpan endTime = ((DateTime)timePicker_utilEndTime.Value).TimeOfDay;
                    worksheet.Cells[5, 4] = $"{startTime.Hours}:{startTime.Minutes}";
                    worksheet.Cells[6, 4] = $"{endTime.Hours}:{endTime.Minutes}";
                    TimeSpan restTime = (TimeSpan)timeSpanPicker_utilRestTime.Value;
                    worksheet.Cells[7, 4] = checkBox_restTime.Checked ? $"{restTime.Hours}:{restTime.Minutes}" : "00:00";

                    const int startCol = 2;
                    int endCol = startCol + utilList.Columns.Count - 1;
                    int colCount = utilList.Columns.Count;

                    // 列表頁，表格標題
                    range = worksheet.Range[worksheet.Cells[10, startCol], worksheet.Cells[10, endCol]];
                    object[] headers = new object[colCount];
                    for (int i = 0; i < colCount; i++)
                    {
                        headers[i] = utilList.Columns[i].ColumnName;
                    }
                    range.Value = headers;
                    range.Font.Color = ColorTranslator.ToOle(Color.White);
                    range.Interior.Color = ColorTranslator.ToOle(Color.DimGray);
                    range.Borders.LineStyle = 1;
                    range.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                    for (int i = 0; i < utilList.Rows.Count; i++)
                    {
                        Excel.Range row = worksheet.Range[worksheet.Cells[11 + i, startCol], worksheet.Cells[11 + i, endCol]];
                        object[] cells = utilList.Rows[i].ItemArray;
                        row.Value = cells;
                    }

                    worksheet.Columns.AutoFit();
                    range = worksheet.Range[worksheet.Cells[11, 2], worksheet.Cells[11, 7]];
                    range.Select();
                    excelApp.ActiveWindow.FreezePanes = true;
                    worksheet.Range["A1"].Select();
                    #endregion
                    #region 圖表
                    worksheet = (Excel.Worksheet)workbook.Worksheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                    worksheet.Name = wordsForExcel["chart"];

                    Excel.ChartObjects[] xlCharts = new Excel.ChartObjects[itemIndices.Count()];
                    Excel.ChartObject[] myChart = new Excel.ChartObject[itemIndices.Count()];
                    Excel.Chart[] chartPage = new Excel.Chart[itemIndices.Count()];
                    DataRow percentTableRow;
                    for (int i = 0; i < itemIndices.Count(); i++)
                    {
                        worksheet.Cells[3 + i * 10, 7] = wordsForExcel["machineName"];
                        // 各種狀態
                        worksheet.Cells[4 + i * 10, 7] = states["run"];
                        worksheet.Cells[5 + i * 10, 7] = states["prepare"];
                        worksheet.Cells[6 + i * 10, 7] = states["alarm"];
                        worksheet.Cells[7 + i * 10, 7] = states["idle"];
                        worksheet.Cells[8 + i * 10, 7] = states["offline"];
                        worksheet.Cells[9 + i * 10, 7] = states["softwareClosed"];
                        worksheet.Cells[10 + i * 10, 7] = wordsForExcel["utilization"];

                        worksheet.Cells[3 + i * 10, 8] = machines[itemIndices[i] - 1].Name;

                        for (int j = 0, k = 4; j < utilSQLResults[i].Tables[1].Rows.Count; j++, k++)
                        {
                            percentTableRow = utilSQLResults[i].Tables[1].Rows[j];
                            worksheet.Cells[k + i * 10, 8] = $"{percentTableRow["h"]}h {percentTableRow["m"]}m {percentTableRow["s"]}s"; // 時間
                            worksheet.Cells[k + i * 10, 9] = $"{percentTableRow["percentage"]}%"; // 百分比
                        }
                        worksheet.Cells[10 + i * 10, 9] = $"{utilSQLResults[i].Tables[2].Rows[0][0]}%";


                        xlCharts[i] = (Excel.ChartObjects)worksheet.ChartObjects(Type.Missing);
                        myChart[i] = xlCharts[i].Add(20, 17 + i * 165, 250, 148);
                        chartPage[i] = myChart[i].Chart;
                        myChart[i].Chart.Legend.Position = Excel.XlLegendPosition.xlLegendPositionRight;
                        int startRowIndex = 4 + 10 * i;
                        int endRowIndex = 9 + 10 * i;
                        chartPage[i].SetSourceData(worksheet.Range[$"G{startRowIndex}:G{endRowIndex}, I{startRowIndex}:I{endRowIndex}"], Excel.XlRowCol.xlColumns);

                        chartPage[i].ChartType = Excel.XlChartType.xlPie;

                        chartPage[i].HasTitle = true;
                        chartPage[i].ChartTitle.Font.Size = 15;
                        chartPage[i].ChartTitle.Text = machines[itemIndices[i] - 1].Name;

                        chartPage[i].ChartArea.Format.Fill.ForeColor.RGB = ColorTranslator.ToOle(Color.LightBlue);
                        var series = (Excel.SeriesCollection)chartPage[i].SeriesCollection();
                        ((Excel.Point)series.Item(1).Points(1)).Interior.ColorIndex = 43;
                        ((Excel.Point)series.Item(1).Points(2)).Interior.ColorIndex = 27;
                        ((Excel.Point)series.Item(1).Points(3)).Interior.ColorIndex = 3;
                        ((Excel.Point)series.Item(1).Points(4)).Interior.ColorIndex = 19;
                        ((Excel.Point)series.Item(1).Points(5)).Interior.ColorIndex = 1;
                        ((Excel.Point)series.Item(1).Points(6)).Interior.ColorIndex = 15;
                    }
                    worksheet.Columns.AutoFit();
                    #endregion
                    try
                    {
                        workbook.SaveAs(pathFile, Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
                        workbook.Close();
                        excelApp.Quit();
                    }
                    catch (Exception ex)
                    {
                        Task.Run(() =>
                        {
                            MessageBox.Show("儲存 Excel 異常" + " Error.\r\n" + "Message : " + ex.Message);
                        });
                    }
                }
                catch (Exception ex)
                {
                    Task.Run(() =>
                    {
                        MessageBox.Show("產生 Excel 異常" + " Error.\r\n" + "Message : " + ex.Message);
                    });
                }
            }
        }
        #endregion

        #region 人員績效
        /// <summary>
        /// 預期數量視窗
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void button_perfExpectedQuantity_Click(object sender, EventArgs e)
        {
            if (radioButton_perfMachine.IsChecked
                && Global.IPs.Where(ip => string.IsNullOrEmpty(ip)).Count() == Global.MachineCount)
            {
                ShowDialog("noConnectedMachine");
                return;
            }
            List<string> names = new List<string>();
            if (radioButton_perfSingle.IsChecked)
            { names.Add(dropDownList_perf.Text); }
            else
            {
                names.AddRange(checkedDropDownList_perf.Text.Split(';'));
                names.RemoveAt(names.Count - 1);
            }
            PerformanceExpectedQuantityForm form = new PerformanceExpectedQuantityForm(names);
            form.ShowDialog();
        }

        private void button_perfShowChart_Click(object sender, EventArgs e)
        {
            bool isMachine = radioButton_perfMachine.IsChecked;
            if (isMachine && Global.IPs.Where(ip => string.IsNullOrEmpty(ip)).Count() == Global.MachineCount)
            {
                ShowDialog("noConnectedMachine");
                return;
            }
            bool isMulti = radioButton_perfMulti.IsChecked;
            #region 時間
            if (radioButton_perfSelfDefined.IsChecked)
            {
                Performance.StartDate = radDateTimePicker4.Value.Date;
                Performance.EndDate = radDateTimePicker3.Value.Date;
            }
            else
            {
                Performance.StartDate = DateTime.Now.Date;
                Performance.EndDate = DateTime.Now.Date;
            }
            #endregion
            #region 選擇的機台或人員
            List<int> itemNums = new List<int>();
            if (isMulti)
            {
                itemNums.AddRange(checkedDropDownList_perf.CheckedItems.Select(i => Convert.ToInt32(i.Value)));
            }
            else
            {
                itemNums.Add(Convert.ToInt32(dropDownList_perf.SelectedValue));
            }
            #endregion
            #region 圖表設定
            ResourceManager rm = new ResourceManager($"{projectName}.Resx.Performance.List", Assembly.GetExecutingAssembly());
            chart_perf.Series.Clear();
            chart_perf.Series.Add(new Series("Expected")
            {
                LegendText = rm.GetString("expectedPartCount")
            });
            chart_perf.Series.Add(new Series("Actual")
            {
                LegendText = rm.GetString("actualPartCount")
            });
            #endregion

            using (WaitForm waitForm = new WaitForm(GetStatistics, ShowListAndChart))
            {
                waitForm.ShowDialog();
            }
            /// 取得資料庫數據
            DataTable GetStatistics()
            {
                DataTable dt = new DataTable();
                using (SqlConnection Conn = new SqlConnection(Settings.Default.KafoConnectionString))
                {
                    // 機台
                    if (isMachine)
                    {
                        int[] machineIDs = new int[itemNums.Count];
                        int[] actualQuantities = new int[itemNums.Count];

                        string selectedstr = string.Join(",", itemNums);

                        SqlCommand cmd = new SqlCommand
                        {
                            CommandText = "dbo.sp_get_StaffPerformance_by_MachineID",
                            Connection = Conn,
                            CommandType = CommandType.StoredProcedure
                        };
                        cmd.Parameters.Add("@MachineID", SqlDbType.NVarChar).Value = selectedstr; //1,2,3,4,5...
                        cmd.Parameters.Add("@startTime", SqlDbType.DateTime).Value = Performance.SqlStartDate;
                        cmd.Parameters.Add("@endTime", SqlDbType.DateTime).Value = Performance.SqlEndDate;
                        try
                        {
                            Conn.Open();
                            SqlDataReader dataReader = cmd.ExecuteReader();
                            dt.Load(dataReader);
                            dataReader.Close();
                            dt.Columns.Add(new DataColumn("MachineName"));
                            foreach (DataRow row in dt.Rows)
                            {
                                row["MachineName"] = machines[Convert.ToInt32(row["MachineID"]) - 1].Name;
                            }
                            dt.Columns.Remove("MachineID");
                            int o = dt.Columns["PCount"].Ordinal;
                            dt.Columns["MachineName"].SetOrdinal(o);
                            dt.Columns["MachineName"].ColumnName = rm.GetString("machineName");
                            dt.Columns["PCount"].ColumnName = rm.GetString("partCount");
                            Conn.Close();
                        }
                        catch (Exception ex)
                        {
                            string Msg = ex.Message;
                        }
                    }
                    // 人員
                    else
                    {
                        // 設定連線
                        SqlCommand cmd = new SqlCommand();
                        cmd.CommandText = "dbo.sp_get_StaffPerformance_by_StaffID";
                        cmd.Connection = Conn;
                        cmd.CommandType = CommandType.StoredProcedure;

                        foreach (int staffID in itemNums)
                        {
                            // 設定變數
                            cmd.Parameters.Clear();
                            cmd.Parameters.Add("@StaffID", SqlDbType.Int).Value = staffID;
                            cmd.Parameters.Add("@startTime", SqlDbType.DateTime).Value = Performance.SqlStartDate;
                            cmd.Parameters.Add("@endTime", SqlDbType.DateTime).Value = Performance.SqlEndDate;
                            cmd.Parameters.Add("@machineCount", SqlDbType.SmallInt).Value = Global.MachineCount;
                            Conn.Open();
                            SqlDataAdapter dataAdapter = new SqlDataAdapter(cmd);
                            // SqlDataAdapter預設Fill模式(FillLoadOption)會保留前面的資料，加新的資料在後面，所以直接用Fill就好
                            dataAdapter.Fill(dt);
                            Conn.Close();
                        }
                        dt.Columns[0].ColumnName = rm.GetString("name");
                        dt.Columns.Cast<DataColumn>().Last().ColumnName = rm.GetString("partCount");
                    }
                }
                return dt;
            }
            /// 調整&秀畫面
            void ShowListAndChart(DataTable dt)
            {
                string[] names = dt.Select().Select(x => x.ItemArray.First().ToString()).ToArray();
                Performance.Names = names;
                int[] actualQuantities = dt.Select().Select(x => x.ItemArray.Last().GetType() == typeof(DBNull) ? 0 : Convert.ToInt32(x.ItemArray.Last())).ToArray();
                gridView_perf.Columns.Clear();
                gridView_perf.DataSource = dt;

                foreach (GridViewDataColumn dc in gridView_perf.Columns)
                {
                    dc.TextAlignment = ContentAlignment.MiddleCenter;
                }
                #region 圖表
                for (int i = 0, j = 1; i < names.Length; i++, j++)
                {
                    string name = names[i];
                    chart_perf.Series["Expected"].Points.AddXY(name, Performance.ExpectedQuantitiesByName[name]);
                    chart_perf.Series["Expected"].Points.Last().Label = "#VAL";
                    chart_perf.Series["Actual"].Points.AddXY(name, actualQuantities[i]);
                    chart_perf.Series["Actual"].Points.Last().Label = "#VAL";
                    if (j % 8 == 0 && i + 1 < names.Length)
                    {
                        chart_perf.Series["Expected"].Points.AddXY("", "");
                        chart_perf.Series["Actual"].Points.AddXY("", "");
                    }
                }
                // 設定整個chartArea的最大值，每一次顯示8台
                // IsMarginVisible==True會使第一點前和最後一點後各加一個空格
                // 所以一個畫面的Max-Min要等於9(=7(點之間的間隔數)+2)，每多一個畫面就+9
                if (names.Length > 8)
                {
                    chart_perf.ChartAreas[0].AxisX.Maximum = 9;
                    int iMax = names.Length % 8 == 0 ? names.Length / 8 - 1 : names.Length / 8;
                    for (int i = 0; i < iMax; i++)
                    {
                        chart_perf.ChartAreas[0].AxisX.Maximum += 9;
                    }
                    chart_perf.ChartAreas[0].AxisX.ScaleView.Zoom(1, 8);
                }
                // 如果機台數不足8台，以機台數量配置畫面即可
                else
                {
                    chart_perf.ChartAreas[0].AxisX.Maximum = names.Length + 1;
                    chart_perf.ChartAreas[0].AxisX.ScaleView.ZoomReset();
                }
                chart_perf.ChartAreas[0].RecalculateAxesScale();
                #endregion
            }
        }
        /// <summary>
        /// 調整ScrollBar點擊左/右區塊時移動的距離
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void chart_perf_AxisScrollBarClicked(object sender, ScrollBarEventArgs e)
        {
            // 圖表每個畫面檢視的點數量為7(1~8)，所以在點擊ScrollBar的左邊或右邊區塊時移動的距離為7
            // 但是一次移動距離應該為9，才能將bars 8個一組完整呈現
            if (e.ButtonType == ScrollBarButtonType.LargeIncrement)
            {
                chart_perf.ChartAreas[0].AxisX.ScaleView.Position += 2;
            }
            else if (e.ButtonType == ScrollBarButtonType.LargeDecrement)
            {
                chart_perf.ChartAreas[0].AxisX.ScaleView.Position -= 2;
            }
        }

        private void button_perfExport_Click(object sender, EventArgs e)
        {
            if (radioButton_perfMachine.IsChecked
                && Global.IPs.Where(ip => string.IsNullOrEmpty(ip)).Count() == Global.MachineCount)
            {
                ShowDialog("noConnectedMachine");
                return;
            }
            using (WaitForm waitForm = new WaitForm(ExportPerformance))
            {
                waitForm.ShowDialog();
            }
            void ExportPerformance()
            {
                ResourceManager rm = new ResourceManager($"{projectName}.Resx.Performance.Export", Assembly.GetExecutingAssembly());
                bool isMachine = radioButton_perfMachine.IsChecked;
                string pathFile = textBox_outputDirctory.Text + "\\" + DateTime.Now.ToString("yyyyMMdd-HHmmss");

                Excel.Application excelApp;
                Excel._Workbook excel_Workbook;
                Excel._Worksheet excel_Worksheet;
                Excel.Range excelRange;

                object misValue = Missing.Value;

                excelApp = new Excel.Application();
                excelApp.Visible = false;
                excelApp.DisplayAlerts = false;
                excelApp.Workbooks.Add(Type.Missing);

                excel_Workbook = excelApp.Workbooks[1];
                excel_Workbook.Activate();
                try
                {
                    // 引用第一個工作表
                    excel_Worksheet = (Excel._Worksheet)excel_Workbook.Worksheets[1];
                    // 命名工作表的名稱
                    excel_Worksheet.Name = rm.GetString("sheetName");
                    // 設定工作表焦點
                    //excel_Worksheet.Activate();

                    excel_Worksheet.Range["B2:C2"].Merge();
                    excel_Worksheet.Cells[2, 2] = isMachine ? rm.GetString("selectedMachines") : rm.GetString("selectedOperators");
                    excel_Worksheet.Range["B3:C3"].Merge();
                    excel_Worksheet.Cells[3, 2] = rm.GetString("startDate");
                    excel_Worksheet.Range["B4:C4"].Merge();
                    excel_Worksheet.Cells[4, 2] = rm.GetString("endDate");

                    string names = string.Join(", ", Performance.Names);

                    excel_Worksheet.Range["D2:E2"].Merge();
                    excel_Worksheet.Cells[2, 4] = names;
                    excel_Worksheet.Range["D3:E3"].Merge();
                    excel_Worksheet.Cells[3, 4] = Performance.StartDate.ToString("yyyy-MM-dd");
                    excel_Worksheet.Range["D4:E4"].Merge();
                    excel_Worksheet.Cells[4, 4] = Performance.EndDate.ToString("yyyy-MM-dd");
                    Excel.Range range = excel_Worksheet.Range["A1"];
                    if (isMachine)
                    {
                        excel_Worksheet.Cells[7, 9] = gridView_perf.Columns[0].HeaderText; // 機台名稱
                        excel_Worksheet.Cells[7, 10] = rm.GetString("expectedPartCount"); // 預期數量
                        excel_Worksheet.Cells[7, 11] = rm.GetString("actualPartCount"); // 加工數量
                        range = excel_Worksheet.Range["I7:K7"];
                        range.Font.Color = ColorTranslator.ToOle(Color.White);
                        range.Interior.Color = ColorTranslator.ToOle(Color.DimGray);

                        string name;
                        for (int i = 8, j = 0; j < Performance.Names.Length; i++, j++)
                        {
                            name = Performance.Names[j];
                            excel_Worksheet.Cells[i, 9] = name;
                            excel_Worksheet.Cells[i, 10] = Performance.ExpectedQuantitiesByName[name];
                            excel_Worksheet.Cells[i, 11] = gridView_perf.Rows[j].Cells[1].Value;
                        }
                        range = excel_Worksheet.Range[$"I7:K{7 + Performance.Names.Length}"];
                    }
                    else
                    {
                        int columnCount = gridView_perf.ColumnCount;
                        int rowCount = gridView_perf.RowCount;
                        for (int i = 0; i < columnCount; i++)
                        {
                            excel_Worksheet.Cells[7, 9 + i] = gridView_perf.Columns[i].HeaderText;
                        }
                        excel_Worksheet.Cells[7, 9 + columnCount] = rm.GetString("expectedPartCount");
                        for (int i = 0; i < rowCount; i++)
                        {
                            for (int j = 0; j < columnCount; j++)
                            {
                                excel_Worksheet.Cells[8 + i, 9 + j] = gridView_perf.Rows[i].Cells[j].Value == null ? "0" : gridView_perf.Rows[i].Cells[j].Value;
                            }
                            excel_Worksheet.Cells[8 + i, 9 + columnCount] = Performance.ExpectedQuantitiesByName[gridView_perf.Rows[i].Cells[0].Value.ToString()];
                        }
                        // 設定標題列樣式
                        range = excel_Worksheet.Range[excel_Worksheet.Cells[7, 9], excel_Worksheet.Cells[7, 9 + columnCount]];
                        range.Font.Color = ColorTranslator.ToOle(Color.White);
                        range.Interior.Color = ColorTranslator.ToOle(Color.DimGray);

                        range = excel_Worksheet.Range[excel_Worksheet.Cells[7, 9 + columnCount - 1], excel_Worksheet.Cells[7 + rowCount, 9 + columnCount]];
                        range = excelApp.Application.Union(range, excel_Worksheet.Range[$"I7:I{7 + rowCount}"]);
                    }
                    Excel.ChartObjects xlCharts = (Excel.ChartObjects)excel_Worksheet.ChartObjects(Type.Missing);
                    Excel.ChartObject chartObj = xlCharts.Add(20, 91.67, 400, 200);
                    Excel.Chart chart = chartObj.Chart;
                    chart.SetSourceData(range, Excel.XlRowCol.xlColumns);
                    chart.ChartType = Excel.XlChartType.xlColumnClustered;
                    // 選擇"人員"時，因為表格的位置關係，series會變成加工數量在前
                    // 與軟體中顯示的順序相反，所以需調整
                    if (!isMachine)
                    {
                        Excel.SeriesCollection seriesCollection = (Excel.SeriesCollection)chartObj.Chart.SeriesCollection();
                        Excel.Series series = (Excel.Series)chartObj.Chart.SeriesCollection(1);
                        series.Format.Fill.ForeColor.ObjectThemeColor = Microsoft.Office.Core.MsoThemeColorIndex.msoThemeColorAccent2;
                        series = (Excel.Series)chartObj.Chart.SeriesCollection(2);
                        series.Format.Fill.ForeColor.ObjectThemeColor = Microsoft.Office.Core.MsoThemeColorIndex.msoThemeColorAccent1;
                        series.PlotOrder = 1;
                    }
                    excel_Worksheet.Columns.AutoFit();
                    try
                    {
                        excel_Workbook.SaveAs(pathFile, Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
                        excel_Workbook.Close();
                        excelApp.Quit();
                    }
                    catch (Exception ex)
                    {
                        Task.Factory.StartNew(() =>
                        {
                            MessageBox.Show("儲存 Excel 異常" + " Error.\r\n" + "Message : " + ex.Message);
                        });
                    }
                }
                catch (Exception ex)
                {
                    Task.Factory.StartNew(() =>
                    {
                        MessageBox.Show("產生 Excel 異常" + " Error.\r\n" + "Message : " + ex.Message);
                    });
                }
            }
        }
        #endregion

        private void dashboardModeselect(int A, int B, int C, int D, int E, int F, int G) // 0 : off , 1 : on
        {
            Dictionary<PictureBox, int> Controls = new Dictionary<PictureBox, int>
            {
                { pictureBox7, A },
                { pictureBox8, B },
                { pictureBox14, C },
                { pictureBox25, D },
                { pictureBox30, E },
                { pictureBox36, F },
                { pictureBox42, G }
            };

            Dictionary<PictureBox, Image> ControlsOFF = new Dictionary<PictureBox, Image>
            {
                { pictureBox7,imgDashboardLight_off[01-1] },
                { pictureBox8,imgDashboardLight_off[02-1] },
                { pictureBox14,imgDashboardLight_off[03-1] },
                { pictureBox25,imgDashboardLight_off[04-1] },
                { pictureBox30,imgDashboardLight_off[05-1] },
                { pictureBox36,imgDashboardLight_off[06-1] },
                { pictureBox42,imgDashboardLight_off[07-1] }
            };

            Dictionary<PictureBox, Image> ControlsON = new Dictionary<PictureBox, Image>
            {
                { pictureBox7,imgDashboardLight_on[01-1] },
                { pictureBox8,imgDashboardLight_on[02-1] },
                { pictureBox14,imgDashboardLight_on[03-1] },
                { pictureBox25,imgDashboardLight_on[04-1] },
                { pictureBox30,imgDashboardLight_on[05-1] },
                { pictureBox36,imgDashboardLight_on[06-1] },
                { pictureBox42,imgDashboardLight_on[07-1] }
            };

            foreach (KeyValuePair<PictureBox, int> control in Controls)
            {
                if (control.Value == 0) control.Key.Image = ControlsOFF[control.Key];
                else if (control.Value == 1) control.Key.Image = ControlsON[control.Key];
            }

        }

        private void dashboardArea1(bool A, bool B, bool C, bool D, bool E, bool F, bool G, bool H) // false : off , true : on 
        {
            Dictionary<PictureBox, bool> Controls = new Dictionary<PictureBox, bool>
            {
                { pictureBox48, A },
                { pictureBox59, B },
                { pictureBox65, C },
                { pictureBox60, D },
                { pictureBox61, E },
                { pictureBox64, F },
                { pictureBox63, G },
                { pictureBox62, H }
            };

            Dictionary<PictureBox, Image> ControlsOFF = new Dictionary<PictureBox, Image>
            {
                { pictureBox48,imgDashboardLight_off[08-1] },
                { pictureBox59,imgDashboardLight_off[09-1] },
                { pictureBox65,imgDashboardLight_off[015-1] },
                { pictureBox60,imgDashboardLight_off[010-1] },
                { pictureBox61,imgDashboardLight_off[011-1] },
                { pictureBox64,imgDashboardLight_off[014-1] },
                { pictureBox63,imgDashboardLight_off[013-1] },
                { pictureBox62,imgDashboardLight_off[012-1] }
            };

            Dictionary<PictureBox, Image> ControlsON = new Dictionary<PictureBox, Image>
            {
                { pictureBox48,imgDashboardLight_on[08-1] },
                { pictureBox59,imgDashboardLight_on[09-1] },
                { pictureBox65,imgDashboardLight_on[015-1] },
                { pictureBox60,imgDashboardLight_on[010-1] },
                { pictureBox61,imgDashboardLight_on[011-1] },
                { pictureBox64,imgDashboardLight_on[014-1] },
                { pictureBox63,imgDashboardLight_on[013-1] },
                { pictureBox62,imgDashboardLight_on[012-1] }
            };

            foreach (KeyValuePair<PictureBox, bool> control in Controls)
            {
                if (control.Value == false) control.Key.Image = ControlsOFF[control.Key];
                else if (control.Value == true) control.Key.Image = ControlsON[control.Key];
            }

        }

        private void dashboardArea2(bool A, bool B, bool C, bool D) // 0 : off , 1 : on , others : don't change
        {
            Dictionary<PictureBox, bool> Controls = new Dictionary<PictureBox, bool>
            {
                { pictureBox66, A },
                { pictureBox68, B },
                { pictureBox67, C },
                { pictureBox69, D }
            };
            Dictionary<PictureBox, Image> ControlsOFF = new Dictionary<PictureBox, Image>
            {
                { pictureBox66,imgDashboardLight_off[016-1] },
                { pictureBox68,imgDashboardLight_off[018-1] },
                { pictureBox67,imgDashboardLight_off[017-1] },
                { pictureBox69,imgDashboardLight_off[019-1] }
            };

            Dictionary<PictureBox, Image> ControlsON = new Dictionary<PictureBox, Image>
            {
                { pictureBox66,imgDashboardLight_on[016-1] },
                { pictureBox68,imgDashboardLight_on[018-1] },
                { pictureBox67,imgDashboardLight_on[017-1] },
                { pictureBox69,imgDashboardLight_on[019-1] }
            };

            foreach (KeyValuePair<PictureBox, bool> control in Controls)
            {
                if (control.Value == false) control.Key.Image = ControlsOFF[control.Key];
                else if (control.Value == true) control.Key.Image = ControlsON[control.Key];
            }

        }

        private void dashboardArea3(bool A, bool B, bool C, bool D, bool E, bool F, bool G, bool H, bool I) // 0 : off , 1 : on , others : don't change
        {
            Dictionary<PictureBox, bool> Controls = new Dictionary<PictureBox, bool>
            {
                { pictureBox72, A },
                { pictureBox71, B },
                { pictureBox70, C },
                { pictureBox73, D },
                { pictureBox75, E },
                { pictureBox74, F },
                { pictureBox76, G },
                { pictureBox77, H },
                { pictureBox78, I }
            };

            Dictionary<PictureBox, Image> ControlsOFF = new Dictionary<PictureBox, Image>
            {
                { pictureBox72,imgDashboardLight_off[022-1] },
                { pictureBox71,imgDashboardLight_off[021-1] },
                { pictureBox70,imgDashboardLight_off[020-1] },
                { pictureBox73,imgDashboardLight_off[023-1] },
                { pictureBox75,imgDashboardLight_off[025-1] },
                { pictureBox74,imgDashboardLight_off[024-1] },
                { pictureBox76,imgDashboardLight_off[026-1] },
                { pictureBox77,imgDashboardLight_off[027-1] },
                { pictureBox78,imgDashboardLight_off[028-1] }
            };

            Dictionary<PictureBox, Image> ControlsON = new Dictionary<PictureBox, Image>
            {
                { pictureBox72,imgDashboardLight_on[022-1] },
                { pictureBox71,imgDashboardLight_on[021-1] },
                { pictureBox70,imgDashboardLight_on[020-1] },
                { pictureBox73,imgDashboardLight_on[023-1] },
                { pictureBox75,imgDashboardLight_on[025-1] },
                { pictureBox74,imgDashboardLight_on[024-1] },
                { pictureBox76,imgDashboardLight_on[026-1] },
                { pictureBox77,imgDashboardLight_on[027-1] },
                { pictureBox78,imgDashboardLight_on[028-1] }
            };

            foreach (KeyValuePair<PictureBox, bool> control in Controls)
            {
                if (control.Value == false) control.Key.Image = ControlsOFF[control.Key];
                else if (control.Value == true) control.Key.Image = ControlsON[control.Key];
            }

        }

        private void dashboardArea4(bool A, bool B, bool C, bool D, bool E, bool F, bool G, bool H, bool I, bool J, bool K, bool L) // 0 : off , 1 : on , others : don't change
        {
            Dictionary<PictureBox, bool> Controls = new Dictionary<PictureBox, bool>
            {
                { pictureBox79, A },
                { pictureBox80, B },
                { pictureBox81, C },
                { pictureBox82, D },
                { pictureBox83, E },
                { pictureBox84, F },
                { pictureBox85, G },
                { pictureBox86, H },
                { pictureBox87, I },
                { pictureBox88, J },
                { pictureBox89, K },
                { pictureBox90, L }
            };

            Dictionary<PictureBox, Image> ControlsOFF = new Dictionary<PictureBox, Image>
            {
                { pictureBox79,imgDashboardLight_off[029-1] },
                { pictureBox80,imgDashboardLight_off[030-1] },
                { pictureBox81,imgDashboardLight_off[031-1] },
                { pictureBox82,imgDashboardLight_off[032-1] },
                { pictureBox83,imgDashboardLight_off[033-1] },
                { pictureBox84,imgDashboardLight_off[034-1] },
                { pictureBox85,imgDashboardLight_off[035-1] },
                { pictureBox86,imgDashboardLight_off[036-1] },
                { pictureBox87,imgDashboardLight_off[037-1] },
                { pictureBox88,imgDashboardLight_off[038-1] },
                { pictureBox89,imgDashboardLight_off[039-1] },
                { pictureBox90,imgDashboardLight_off[040-1] }
            };

            Dictionary<PictureBox, Image> ControlsON = new Dictionary<PictureBox, Image>
            {
                { pictureBox79,imgDashboardLight_on[029-1] },
                { pictureBox80,imgDashboardLight_on[030-1] },
                { pictureBox81,imgDashboardLight_on[031-1] },
                { pictureBox82,imgDashboardLight_on[032-1] },
                { pictureBox83,imgDashboardLight_on[033-1] },
                { pictureBox84,imgDashboardLight_on[034-1] },
                { pictureBox85,imgDashboardLight_on[035-1] },
                { pictureBox86,imgDashboardLight_on[036-1] },
                { pictureBox87,imgDashboardLight_on[037-1] },
                { pictureBox88,imgDashboardLight_on[038-1] },
                { pictureBox89,imgDashboardLight_on[039-1] },
                { pictureBox90,imgDashboardLight_on[040-1] }
            };

            foreach (KeyValuePair<PictureBox, bool> control in Controls)
            {
                if (control.Value == false) control.Key.Image = ControlsOFF[control.Key];
                else if (control.Value == true) control.Key.Image = ControlsON[control.Key];
            }

        }

        //private void machineNoColor(int machineNo, int color)   // machineNo : 1~8 , color : -1(black) 0(gray) 1(green) 2(yellow) 3(red)
        //{
        //    if (color == -1) machines[machineNo].machineImg = imageMachineNo5Black;
        //    else if (color == 0) machines[machineNo].machineImg = imageMachineNo5Gray;
        //    else if (color == 1) machines[machineNo].machineImg = imageMachineNo5Green;
        //    else if (color == 2) machines[machineNo].machineImg = imageMachineNo5Yellow;
        //    else if (color == 3) machines[machineNo].machineImg = imageMachineNo5Red;
        //}

        //private void SetMachineFrameColor(int machineNo, int color)   // machineNo : 1~8 , color : -1(black) 0(gray) 1(green) 2(yellow) 3(red) 
        //{
        //    if (color == -1) machines[machineNo].Border = Color.Black;
        //    else if (color == 0) machines[machineNo].Border = Color.Gray;
        //    else if (color == 1) machines[machineNo].Border = Color.Green;
        //    else if (color == 2) machines[machineNo].Border = Color.Yellow;
        //    else if (color == 3 || color == 4) machines[machineNo].Border = Color.Red;
        //}

        //private void machineNoHeight(int machineNo, int level)   // machineNo : 1~8 , level : 0 ~ 100 
        //{
        //    System.Drawing.Size size = new System.Drawing.Size();
        //    level = 100 - level;

        //    switch (machineNo)
        //    {
        //        //case 1://fore:25 bg:24        
        //        //    size = pictureBox24.Size;
        //        //    size.Height = size.Height * level / 100;
        //        //    //pictureBox25.Size = size;
        //        //    break;
        //        //case 2://fore:14 bg:17 
        //        //    size = pictureBox17.Size;
        //        //    size.Height = size.Height * level / 100;
        //        //    //pictureBox14.Size = size;
        //        //    break;
        //        //case 3://fore:30 bg:33 
        //        //    size = pictureBox33.Size;
        //        //    size.Height = size.Height * level / 100;
        //        //    //pictureBox30.Size = size;
        //        //    break;
        //        //case 4://fore:36 bg:39 
        //        //    size = pictureBox39.Size;
        //        //    size.Height = size.Height * level / 100;
        //        //    //pictureBox36.Size = size;
        //        //    break;
        //        //case 5://fore:8  bg:11 
        //        //    size = pictureBox11.Size;
        //        //    size.Height = size.Height * level / 100;
        //        //    //pictureBox8.Size = size;
        //        //    break;
        //        //case 6://fore:42 bg:45 
        //        //    size = pictureBox45.Size;
        //        //    size.Height = size.Height * level / 100;
        //        //    //pictureBox42.Size = size;
        //        //    break;
        //        //case 7://fore:48 bg:51 
        //        //    size = pictureBox51.Size;
        //        //    size.Height = size.Height * level / 100;
        //        //    //pictureBox48.Size = size;
        //        //    break;

        //        //case 8://fore:7 bg:56 
        //        //    size = pictureBox56.Size;
        //        //    size.Height = size.Height * level / 100;
        //        //    //pictureBox7.Size = size;
        //        //    break;
        //        //default:
        //        //    break;
        //    }
        //}

        private void radPageViewPage1_Paint(object sender, PaintEventArgs e)
        {

        }

        private void radButton8_Click(object sender, EventArgs e)
        {
            //RadPageViewPage radPageViewPage = this.radPageView1.SelectedPage;
            //if (sqlHistoryLast[0].intState != -1)
            if (Global.IsConnected[0] == true)
            {
                Global.selectedmachineno = 0;
                dashboard_servopageno = 0;
                dashboard_spdlpageno = 0;
                this.radPageView1.SelectedPage = pageAlmState;
            }
        }

        private void Machine_infoButton_Click(object sender, EventArgs e)
        {
            int num = ((Machine)sender).Number;
            if (Global.IsConnected[num - 1] == true)
            {
                Global.selectedmachineno = num - 1;
                dashboard_servopageno = 0;
                dashboard_spdlpageno = 0;
                this.radPageView1.SelectedPage = pageMonitoring;
            }
        }

        private void IpSet_connectButton_Click(object sender, EventArgs e)
        {
            IpPortSetting ipSet = (IpPortSetting)sender;
            short num = Convert.ToInt16(ipSet.Number - 1);
            lock (lockList[num])
            {
                macList[num].boolConnectKeyPress = true;
                macList[num].ShowUniqueKey(num);
            }
        }

        private void UpdateIPAndPort(object sender, EventArgs e)
        {
            IpPortSetting ipSet = (IpPortSetting)sender;
            Global.IPs[ipSet.Number - 1] = ipSet.IP;
            Global.Ports[ipSet.Number - 1] = Convert.ToInt32(ipSet.Port);
            UpdateHistory_RealtimeMachineIP(ipSet.Number);
            SetMachineNamesRelatedItems();
        }

        private void Machine_almButton_Click(object sender, EventArgs e)
        {
            int num = ((Machine)sender).Number;
            if (Global.IsConnected[num - 1] == true)
            {
                Global.selectedmachineno = num - 1;
                dashboard_servopageno = num - 1;
                dashboard_spdlpageno = 0;
                this.radPageView1.SelectedPage = pageAlmState;
            }
        }
        private void radPageViewPage3_Paint(object sender, PaintEventArgs e)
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
            if (checkedDropDownList_util.CheckedItems.Count == 0 && e.Item.Checked == false)
            {
                e.Item.Checked = true;
            }
            List<int> Items = new List<int> { };
            foreach (RadCheckedListDataItem item in this.checkedDropDownList_util.CheckedItems)
            {
                Items.Add(this.checkedDropDownList_util.Items.IndexOf(item));
            }

            //if (radCheckedDropDownList1.CheckedItems.Count == 6)
            //{
            //    e.Item.Checked = false;
            //}


        }

        private void radCheckedDropDownList4_ItemCheckedChanged(object sender, RadCheckedListDataItemEventArgs e)
        {
            //List<int> Items = new List<int> { };
            //foreach (RadCheckedListDataItem item in this.checkedDropDownList_almHistory.CheckedItems)
            //{
            //    Items.Add(this.checkedDropDownList_almHistory.Items.IndexOf(item));
            //}
        }

        private void button_almHistoryShow_Click(object sender, EventArgs e)
        {
            if (Global.IPs.Where(ip => string.IsNullOrEmpty(ip)).Count() == Global.MachineCount)
            {
                ShowDialog("noConnectedMachine");
                return;
            }
            #region 選擇機台
            string selectedMachineIds;
            if (radioButton_almHistoryMulti.IsChecked)
            {
                string[] Ids = checkedDropDownList_almHistory.CheckedItems.Select(i => i.Value.ToString()).ToArray();
                selectedMachineIds = string.Join(",", Ids);
            }
            else
            {
                selectedMachineIds = dropDownList_almHistory.SelectedValue.ToString();
            }
            #endregion
            #region 時間
            DateTime dateTimeStart = new DateTime();
            DateTime dateTimeEnd = new DateTime();

            if (radRadioButton6.IsChecked)
            {
                dateTimeStart = DateTime.Now.Date;
                dateTimeEnd = DateTime.Now.Date;
            }
            else if (radRadioButton5.IsChecked)
            {
                dateTimeStart = DateTime.Now.Date.AddDays(-6);
                dateTimeEnd = DateTime.Now.Date;
            }
            else
            {
                dateTimeStart = radDateTimePicker6.Value.Date;
                dateTimeEnd = radDateTimePicker5.Value.Date;
            }
            string sqlFormattedDateTimeStart = dateTimeStart.ToString("yyyy-MM-dd HH:mm:ss.fff");
            string sqlFormattedDateTimeEnd = dateTimeEnd.ToString("yyyy-MM-dd HH:mm:ss.fff");
            #endregion
            using (SqlConnection Conn = new SqlConnection(Settings.Default.KafoConnectionString))
            {
                SqlCommand cmd = new SqlCommand
                {
                    CommandText = "dbo.sp_get_alarmhistory",
                    Connection = Conn,
                    CommandType = CommandType.StoredProcedure
                };

                cmd.Parameters.Add("@MachineID", SqlDbType.NVarChar).Value = selectedMachineIds; //1,2,3,4,5...
                cmd.Parameters.Add("@startTime", SqlDbType.DateTime).Value = sqlFormattedDateTimeStart;
                cmd.Parameters.Add("@endTime", SqlDbType.DateTime).Value = sqlFormattedDateTimeEnd;

                Conn.Open();
                SqlDataReader dataReader = cmd.ExecuteReader();
                gridView_almHistoryRecord.MasterTemplate.LoadFrom(dataReader);
                dataReader.Close();
                Conn.Close();
            }
            ResourceManager rm = new ResourceManager($"{projectName}.Resx.AlarmState.HeaderTexts", Assembly.GetExecutingAssembly());
            gridView_almHistoryRecord.Columns.ToList<GridViewColumn>()
                                             .ForEach(col => col.TextAlignment = ContentAlignment.MiddleCenter);
            gridView_almHistoryRecord.Columns[0].HeaderText = rm.GetString("column_almMsgMachineName"); //機台名稱
            gridView_almHistoryRecord.Columns[1].HeaderText = rm.GetString("time"); //時間
            gridView_almHistoryRecord.Columns[2].HeaderText = rm.GetString("column_almMsgNum"); //異警號碼
            gridView_almHistoryRecord.Columns[3].HeaderText = rm.GetString("column_almMsgMessage"); //異警訊息
            //gridView_almHistoryRecord.Columns[4].HeaderText = rm.GetString("column_almMsg2Num"); //異警次號碼
            gridView_almHistoryRecord.Columns[4].HeaderText = rm.GetString("programName"); //程式名稱
            gridView_almHistoryRecord.Columns[5].HeaderText = rm.GetString("blockNo"); //單節
            gridView_almHistoryRecord.Columns[6].HeaderText = rm.GetString("toolNo"); //刀具號碼


            using (SqlConnection Conn = new SqlConnection(Settings.Default.KafoConnectionString))
            {
                SqlCommand cmd = new SqlCommand
                {
                    CommandText = "dbo.sp_get_TOP5_AlarmID",
                    Connection = Conn,
                    CommandType = CommandType.StoredProcedure
                };

                cmd.Parameters.Add("@MachineID", SqlDbType.NVarChar).Value = selectedMachineIds; //1,2,3,4,5...
                cmd.Parameters.Add("@startTime", SqlDbType.DateTime).Value = sqlFormattedDateTimeStart;
                cmd.Parameters.Add("@endTime", SqlDbType.DateTime).Value = sqlFormattedDateTimeEnd;

                Conn.Open();
                SqlDataReader dataReader = cmd.ExecuteReader();
                gridView_almHistoryStatistics.MasterTemplate.LoadFrom(dataReader);
                dataReader.Close();
                Conn.Close();
            }
            gridView_almHistoryStatistics.Columns.ToList<GridViewColumn>()
                                                 .ForEach(col => col.TextAlignment = ContentAlignment.MiddleCenter);
            gridView_almHistoryStatistics.Columns[0].HeaderText = rm.GetString("column_almMsgNum");
            gridView_almHistoryStatistics.Columns[1].HeaderText = rm.GetString("alarmCount");

            using (SqlConnection Conn = new SqlConnection(Settings.Default.KafoConnectionString))
            {
                SqlCommand cmd = new SqlCommand
                {
                    CommandText = "dbo.sp_get_TOP5_AlarmID",
                    Connection = Conn,
                    CommandType = CommandType.StoredProcedure
                };

                cmd.Parameters.Add("@MachineID", SqlDbType.NVarChar).Value = selectedMachineIds; //1,2,3,4,5...
                cmd.Parameters.Add("@startTime", SqlDbType.DateTime).Value = sqlFormattedDateTimeStart;
                cmd.Parameters.Add("@endTime", SqlDbType.DateTime).Value = sqlFormattedDateTimeEnd;

                int[] alarmamount = new int[5] { 0, 0, 0, 0, 0 };
                string[] alarmstring = new string[5] { " ", " ", " ", " ", " " };

                Conn.Open();
                SqlDataReader dataReader = cmd.ExecuteReader();
                for (int i = 0; i < 5; i++)
                {
                    if (dataReader.Read())
                    {
                        alarmstring[i] = dataReader["AlarmID"].ToString();
                        alarmamount[i] = Convert.ToInt32(dataReader["TOTAL"]);
                    }
                }
                dataReader.Close();
                Conn.Close();


                chart_almHistory.Series.Clear();
                chart_almHistory.Series.Add("Count");

                if (alarmamount.Max() == 0) chart_almHistory.ChartAreas[0].AxisY.Maximum = 10;
                else chart_almHistory.ChartAreas[0].AxisY.Maximum = Math.Ceiling(alarmamount.Max() * 1.1);

                for (int i = 0; i < 5; i++)
                {
                    chart_almHistory.Series["Count"].Points.AddXY(alarmstring[i], alarmamount[i]);

                }
            }
        }
        private void button_almHistoryExport_Click(object sender, EventArgs e)
        {
            if (Global.IPs.Where(ip => string.IsNullOrEmpty(ip)).Count() == Global.MachineCount)
            {
                ShowDialog("noConnectedMachine");
                return;
            }

            Cursor.Current = Cursors.WaitCursor;

            List<int> itemNums = new List<int> { };
            if (radioButton_almHistoryMulti.IsChecked)
            {
                itemNums.AddRange(checkedDropDownList_almHistory.CheckedItems.Select(i => Convert.ToInt32(i.Value)));
            }
            else
            {
                itemNums.Add(Convert.ToInt32(dropDownList_almHistory.SelectedValue));
            }

            DateTime dateTimeStart = new DateTime();
            DateTime dateTimeEnd = new DateTime();

            if (radRadioButton6.IsChecked == true) // today
            {
                dateTimeStart = DateTime.Now.Date;
                dateTimeEnd = DateTime.Now.Date;
            }
            if (radRadioButton5.IsChecked == true) //this week
            {
                dateTimeStart = DateTime.Now.AddDays(-6).Date;
                dateTimeEnd = DateTime.Now.Date;
            }
            if (radRadioButton19.IsChecked == true) //from someday to someday
            {
                dateTimeStart = radDateTimePicker6.Value.Date;
                dateTimeEnd = radDateTimePicker5.Value.Date;
            }


            //string pathFile = @"D:\" + DateTime.Now.ToString("yyyyMMdd-HHmmss");
            string pathFile = textBox_outputDirctory.Text + "\\" + DateTime.Now.ToString("yyyyMMdd-HHmmss");

            Excel.Application excelApp;
            Excel._Workbook excel_Workbook;
            Excel._Worksheet excel_Worksheet;
            //Excel._Worksheet excel_Worksheet2;
            Excel.Range excelRange;

            object misValue = Missing.Value;

            excelApp = new Excel.Application();
            excelApp.Visible = false;
            excelApp.DisplayAlerts = false;
            excelApp.Workbooks.Add(Type.Missing);

            excel_Workbook = excelApp.Workbooks[1];
            excel_Workbook.Activate();
            try
            {
                // 引用第一個工作表
                excel_Worksheet = (Excel._Worksheet)excel_Workbook.Worksheets[1];

                // 命名工作表的名稱
                excel_Worksheet.Name = tabControl1.TabPages[1].Text;

                ResourceManager rm = new ResourceManager($"{projectName}.Resx.Utilization.Export", Assembly.GetExecutingAssembly());
                string stringValue;
                excel_Worksheet.Range["B2:C2"].Merge();
                excel_Worksheet.Cells[2, 2] = rm.GetString("selectedMachines");
                excel_Worksheet.Range["B3:C3"].Merge();
                excel_Worksheet.Cells[3, 2] = rm.GetString("startDate");
                excel_Worksheet.Range["B4:C4"].Merge();
                excel_Worksheet.Cells[4, 2] = rm.GetString("endDate");

                //Control[] controls = new Control[Global.machineCount];
                string strMachines = "";
                int count = 0;
                foreach (int machineno in itemNums)
                {
                    strMachines += machines[machineno - 1].Name.Replace("\r\n", "");
                    count++;
                    if (count != itemNums.Count()) strMachines += "\r\n";
                }

                excel_Worksheet.Range["D2:E2"].Merge();
                excel_Worksheet.Cells[2, 4] = strMachines;
                excel_Worksheet.Range["D3:E3"].Merge();
                excel_Worksheet.Cells[3, 4] = dateTimeStart.ToString("yyyy-MM-dd");
                excel_Worksheet.Range["D4:E4"].Merge();
                excel_Worksheet.Cells[4, 4] = dateTimeEnd.ToString("yyyy-MM-dd");

                excel_Worksheet.Cells[7, 2] = "Data";
                excel_Worksheet.Range[excel_Worksheet.Cells[7, 2], excel_Worksheet.Cells[7, 2 + gridView_almHistoryStatistics.Columns.Count - 1]].Merge();
                excel_Worksheet.Range[excel_Worksheet.Cells[7, 2], excel_Worksheet.Cells[7, 2 + gridView_almHistoryStatistics.Columns.Count - 1]].Borders.LineStyle = 1;
                excel_Worksheet.Range[excel_Worksheet.Cells[7, 2], excel_Worksheet.Cells[7, 2 + gridView_almHistoryStatistics.Columns.Count - 1]].HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                for (int i = 0; i < gridView_almHistoryStatistics.Columns.Count; i++)
                {
                    excel_Worksheet.Cells[8, 2 + i] = gridView_almHistoryStatistics.Columns[i].HeaderText.ToString();
                }

                // 設定第1列顏色
                excelRange = excel_Worksheet.Range[excel_Worksheet.Cells[7, 2], excel_Worksheet.Cells[7, 2 + gridView_almHistoryStatistics.Columns.Count - 1]];
                excelRange.Select();
                excelRange.Font.Color = ColorTranslator.ToOle(Color.White);
                excelRange.Interior.Color = ColorTranslator.ToOle(Color.DimGray);

                for (int k = 0; k < gridView_almHistoryStatistics.Rows.Count; k++)
                {
                    for (int i = 0; i < gridView_almHistoryStatistics.Columns.Count; i++)
                    {
                        excel_Worksheet.Cells[9 + k, 2 + i] = (gridView_almHistoryStatistics.Rows[k].Cells[i].Value == null) ? "n" : gridView_almHistoryStatistics.Rows[k].Cells[i].Value.ToString();// "'" + radGridView3.Rows[k].Cells[j].Value.ToString();
                    }
                }

                excel_Worksheet.Cells[17, 2] = gridView_almHistoryStatistics.Columns[0].HeaderText.ToString();
                excel_Worksheet.Cells[17, 3] = gridView_almHistoryStatistics.Columns[1].HeaderText.ToString();


                for (int k = 0; k < gridView_almHistoryStatistics.Rows.Count; k++)
                {
                    for (int i = 0; i < gridView_almHistoryStatistics.Columns.Count; i++)
                    {
                        excel_Worksheet.Cells[18 + k, 2 + i] = (gridView_almHistoryStatistics.Rows[k].Cells[i].Value == null) ? "n" : gridView_almHistoryStatistics.Rows[k].Cells[i].Value.ToString();// "'" + radGridView3.Rows[k].Cells[j].Value.ToString();
                    }
                }

                if (this.gridView_almHistoryStatistics.Rows.Count < 5) // 211215
                {
                    for (int k = this.gridView_almHistoryStatistics.Rows.Count; k < 5; k++)
                    {
                        excel_Worksheet.Cells[18 + k, 2] = " ";
                        excel_Worksheet.Cells[18 + k, 3] = "0";
                    }
                }

                Excel.ChartObjects xlCharts = (Excel.ChartObjects)excel_Worksheet.ChartObjects(Type.Missing);
                Excel.ChartObject myChart = (Excel.ChartObject)xlCharts.Add(20, 249, 400, 200);
                Excel.Chart chartPage = myChart.Chart;
                chartPage.SetSourceData(excel_Worksheet.get_Range("B17", "C22"));
                chartPage.ChartType = Excel.XlChartType.xlColumnClustered;






                Excel.Worksheet newWorksheet = (Excel.Worksheet)excel_Workbook.Worksheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                newWorksheet.Name = tabControl1.TabPages[0].Text;

                newWorksheet.Range["B2:C2"].Merge();
                newWorksheet.Cells[2, 2] = rm.GetString("selectedMachines");
                newWorksheet.Range["B3:C3"].Merge();
                newWorksheet.Cells[3, 2] = rm.GetString("startDate");
                newWorksheet.Range["B4:C4"].Merge();
                newWorksheet.Cells[4, 2] = rm.GetString("endDate");



                newWorksheet.Range["D2:E2"].Merge();
                newWorksheet.Cells[2, 4] = strMachines;
                newWorksheet.Range["D3:E3"].Merge();
                newWorksheet.Cells[3, 4] = dateTimeStart.ToString("yyyy-MM-dd");
                newWorksheet.Range["D4:E4"].Merge();
                newWorksheet.Cells[4, 4] = dateTimeEnd.ToString("yyyy-MM-dd");


                newWorksheet.Cells[7, 2] = "Data";
                newWorksheet.Range["B7:I7"].Merge();
                newWorksheet.Range["B7:I7"].Borders.LineStyle = 1;
                newWorksheet.Range["B7:I7"].HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                for (int i = 0; i < gridView_almHistoryRecord.Columns.Count; i++)
                {
                    newWorksheet.Cells[8, 2 + i] = gridView_almHistoryRecord.Columns[i].HeaderText.ToString();

                }


                newWorksheet.Range["B8:I8"].Borders.LineStyle = 1;
                newWorksheet.Range["B8:I8"].HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;//-4108;


                // 設定第1列顏色
                excelRange = newWorksheet.Range[newWorksheet.Cells[7, 2], newWorksheet.Cells[7, 9]];
                excelRange.Select();
                excelRange.Font.Color = ColorTranslator.ToOle(Color.White);
                excelRange.Interior.Color = ColorTranslator.ToOle(Color.DimGray);

                for (int i = 0; i < this.gridView_almHistoryRecord.Rows.Count; i++)
                {
                    newWorksheet.Cells[9 + i, 2] = (gridView_almHistoryRecord.Rows[i].Cells[0].Value == null) ? "n" : "'" + gridView_almHistoryRecord.Rows[i].Cells[0].Value.ToString();
                    newWorksheet.Cells[9 + i, 3] = (gridView_almHistoryRecord.Rows[i].Cells[1].Value == null) ? "n" : gridView_almHistoryRecord.Rows[i].Cells[1].Value.ToString();
                    newWorksheet.Cells[9 + i, 4] = (gridView_almHistoryRecord.Rows[i].Cells[2].Value == null) ? "n" : gridView_almHistoryRecord.Rows[i].Cells[2].Value.ToString();
                    newWorksheet.Cells[9 + i, 5] = (gridView_almHistoryRecord.Rows[i].Cells[3].Value == null) ? "n" : gridView_almHistoryRecord.Rows[i].Cells[3].Value.ToString();
                    newWorksheet.Cells[9 + i, 6] = (gridView_almHistoryRecord.Rows[i].Cells[4].Value == null) ? "n" : "'" + gridView_almHistoryRecord.Rows[i].Cells[4].Value.ToString();
                    newWorksheet.Cells[9 + i, 7] = (gridView_almHistoryRecord.Rows[i].Cells[5].Value == null) ? "n" : "'" + gridView_almHistoryRecord.Rows[i].Cells[5].Value.ToString();
                    newWorksheet.Cells[9 + i, 8] = (gridView_almHistoryRecord.Rows[i].Cells[6].Value == null) ? "n" : "'" + gridView_almHistoryRecord.Rows[i].Cells[6].Value.ToString();
                    //newWorksheet.Cells[9 + i, 9] = (gridView_almHistoryRecord.Rows[i].Cells[7].Value == null) ? "n" : "'" + gridView_almHistoryRecord.Rows[i].Cells[7].Value.ToString();
                }

                newWorksheet.Columns.AutoFit();

                // set the freeze pane
                excelRange = newWorksheet.Range[newWorksheet.Cells[9, 2], newWorksheet.Cells[9, 9]];
                excelRange.Select();
                excelApp.ActiveWindow.FreezePanes = true;


                try
                {
                    excel_Workbook.SaveAs(pathFile, Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
                    excel_Workbook.Close();
                    excelApp.Quit();
                    //excel_Workbook.SaveAs(pathFile, Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
                    //excelApp.Quit();
                    //oWB.Close();
                    //oWB = null;

                    //oXL.Quit();
                    //oXL = null;
                }
                catch (Exception ex)
                {
                    //Error_Str += "儲存 Excel 異常" + " - " + ex.Message;
                    //Error_Get(Error_Str);
                    //MessageBox_Show messagebox_show = new MessageBox_Show("儲存 Excel 異常, 請稍後在試..." + Environment.NewLine + ex.Message, "錯誤視窗", "None", this);
                    //messagebox_show.Show();
                    Task.Factory.StartNew(() =>
                    {
                        MessageBox.Show("儲存 Excel 異常" + " Error.\r\n" + "Message : " + ex.Message);
                    });
                }
            }
            catch (Exception ex)
            {
                //Error_Str += "產生 Excel 異常" + " - " + ex.Message;
                //Error_Get(Error_Str);
                //MessageBox_Show messagebox_show = new MessageBox_Show("產生 Excel 異常..." + Environment.NewLine + ex.Message, "錯誤視窗", "None", this);
                //messagebox_show.Show();
                Task.Factory.StartNew(() =>
                {
                    MessageBox.Show("產生 Excel 異常" + " Error.\r\n" + "Message : " + ex.Message);
                });
            }
            Cursor.Current = Cursors.Default;
        }

        void AuthorityUpdate()
        {
            RadPageViewPage page;
            for (int i = 0; i < User.AccessPermitted.Length; i++)
            {
                page = radPageView1.Pages[i + 1];
                page.Enabled = User.AccessPermitted[i];
                page.Image = page.Enabled ? _icons[i] : _icons_off[i];
            }
        }

        void DeleteAndInsertOneIntoSqlHistoryRealTime()
        {
            //History_RealTime : delete History_RealTime
            using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
            {
                using (SqlCommand cmd = conn.CreateCommand())
                {
                    cmd.CommandText = "DELETE FROM History_RealTime";
                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            //Global.sqlCommand.CommandText = "DELETE FROM [History_RealTime]";
            //try
            //{
            //    Global.connection1.Open();
            //    Global.sqlCommand.ExecuteNonQuery();
            //    Global.connection1.Close();
            //}
            //catch (Exception ex)
            //{
            //    string Msg = ex.Message;
            //    Task.Factory.StartNew(() =>
            //    {
            //        MessageBox.Show("DeleteAndInsertOneIntoSqlHistoryRealTime 1" + " Error.\r\n" + "Message : " + ex.Message);
            //    });

            //}
            DataTable dt = new DataTable();
            dt.Columns.Add("HistoryID", typeof(int));
            dt.Columns.Add("MachineID", typeof(int));
            dt.Columns.Add("StaffID", typeof(int));
            dt.Columns.Add("Time", typeof(DateTime));
            dt.Columns.Add("State", typeof(int));
            dt.Columns.Add("SpindleLoading", typeof(float));
            dt.Columns.Add("SpindleSpeed", typeof(float));
            dt.Columns.Add("Feed", typeof(float));
            dt.Columns.Add("T_Numver", typeof(int));
            dt.Columns.Add("[Program Name]", typeof(string));
            dt.Columns.Add("[Blk label]", typeof(int));
            dt.Columns.Add("[Parts count]", typeof(int));
            dt.Columns.Add("[Parts total]", typeof(int));
            dt.Columns.Add("[Parts required]", typeof(int));
            dt.Columns.Add("IP", typeof(string));
            dt.Columns.Add("Dashboard", typeof(string));
            dt.Columns.Add("AlarmMsg", typeof(string));
            dt.Columns.Add("OperatorMsg", typeof(string));

            DateTime myDateTime = DateTime.Now;
            string sqlFormattedDate = myDateTime.ToString("yyyy-MM-dd HH:mm:ss.fff");
            for (int no = 0; no < Global.MachineCount; no++)
            {
                var row = dt.NewRow();
                row["MachineID"] = no + 1;
                row["Time"] = sqlFormattedDate;
                row["IP"] = Global.IPs[no];
                dt.Rows.Add(row);
            }
            using (var tx = new TransactionScope())
            {
                using (var sql = new SqlConnection(ConfigurationManager.ConnectionStrings["TelerikWinFormsApp5.Properties.Settings.KafoConnectionString"].ConnectionString))
                {
                    sql.Open();
                    using (var sqlBulkCopy = new SqlBulkCopy(sql))
                    {
                        sqlBulkCopy.DestinationTableName = "dbo.History_RealTime";
                        sqlBulkCopy.WriteToServer(dt);
                    }
                    sql.Close();
                }
                tx.Complete();
            }
        }


        void CheckLastAndInsertRowsForTurnOnPCintoSqlTest()
        {
            for (int i = 1; i <= Global.MachineCount; i++)
            {
                using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                {
                    using (SqlCommand cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "WITH CTE " +
                            "AS( " +
                            "SELECT * " +
                            "FROM [History_Changed] " +
                            "WHERE MachineID = @MachineID " +
                            ") " +
                            "SELECT * FROM(SELECT TOP (1) * FROM CTE ORDER BY HistoryID DESC) AS U";
                        cmd.Parameters.AddWithValue("@MachineID", i);

                        DateTime dateTime1 = new DateTime(); // 211103
                        int read = 0;                        // 211103
                        try
                        {
                            conn.Open();
                            SqlDataReader dataReader = cmd.ExecuteReader();

                            int no, MachineID, State;
                            if (dataReader.Read())
                            {
                                no = Convert.ToInt32(dataReader["HistoryID"]);
                                MachineID = Convert.ToInt32(dataReader["MachineID"]);
                                dateTime1 = Convert.ToDateTime(dataReader["Time"]);
                                State = Convert.ToInt32(dataReader["State"]);
                                read = 1;
                            }
                            dataReader.Close();
                        }
                        catch (Exception ex)
                        {
                            string Msg = ex.Message;
                            Task.Factory.StartNew(() =>
                            {
                                MessageBox.Show("CheckLastAndInsertRowsForTurnOnPCintoSqlTest 1" + " Error.\r\n" + "Message : " + ex.Message);
                            });
                        }
                        if (read == 1)
                        {
                            string sqlFormattedDateTime1 = dateTime1.ToString("yyyy-MM-dd HH:mm:ss.fff");
                            cmd.Parameters.Clear();
                            cmd.CommandText = "INSERT INTO [History_Changed] (MachineID,Time,State) " +
                                "VALUES(@MachineID,@Time,@State)";
                            cmd.Parameters.AddWithValue("@MachineID", i);
                            cmd.Parameters.AddWithValue("@Time", sqlFormattedDateTime1);
                            cmd.Parameters.AddWithValue("@State", 100); // 100 : means shut down PC , 101 : means turn on PC                                  
                            cmd.ExecuteNonQuery();
                            //try
                            //{
                            //    Global.sqlCommand.ExecuteNonQuery();
                            //}
                            //catch (Exception ex)
                            //{
                            //    string Msg = ex.Message;
                            //    Task.Factory.StartNew(() =>
                            //    {
                            //        MessageBox.Show("CheckLastAndInsertRowsForTurnOnPCintoSqlTest 2" + " Error.\r\n" + "Message : " + ex.Message);
                            //    });
                            //}
                        }
                    }
                }

                #region
                //Global.sqlCommand.Parameters.Clear();
                //Global.sqlCommand.CommandText = "WITH CTE " +
                //                                "AS( " +
                //                                   "SELECT * " +
                //                                   "FROM [History_Changed] " +
                //                                   "WHERE MachineID = @MachineID " +
                //                                  ") " +
                //                                "SELECT * FROM(SELECT TOP (1) * FROM CTE ORDER BY HistoryID DESC) AS U";
                //Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);

                //DateTime dateTime1 = new DateTime(); // 211103
                //int read = 0;                        // 211103
                //try
                //{
                //    Global.connection1.Open();
                //    SqlDataReader dataReader = Global.sqlCommand.ExecuteReader();

                //    int no = 0, MachineID = 0;
                //    int State = 0;

                //    if (dataReader.Read())
                //    {
                //        no = Convert.ToInt32(dataReader["HistoryID"]);
                //        MachineID = Convert.ToInt32(dataReader["MachineID"]);
                //        dateTime1 = Convert.ToDateTime(dataReader["Time"]);
                //        State = Convert.ToInt32(dataReader["State"]);
                //        read = 1;
                //    }
                //    else
                //    {

                //    }
                //    dataReader.Close();
                //    Global.connection1.Close();
                //}
                //catch (Exception ex)
                //{
                //    string Msg = ex.Message;
                //    Task.Factory.StartNew(() =>
                //    {
                //        MessageBox.Show("CheckLastAndInsertRowsForTurnOnPCintoSqlTest 1" + " Error.\r\n" + "Message : " + ex.Message);
                //    });
                //}

                //if (read == 1)
                //{
                //    string sqlFormattedDateTime1 = dateTime1.ToString("yyyy-MM-dd HH:mm:ss.fff");
                //    Global.sqlCommand.Parameters.Clear();
                //    Global.sqlCommand.CommandText = "INSERT INTO [History_Changed] (MachineID,Time,State) VALUES(@MachineID,@Time,@State)";
                //    Global.sqlCommand.Parameters.AddWithValue("@MachineID", i);
                //    Global.sqlCommand.Parameters.AddWithValue("@Time", sqlFormattedDateTime1);
                //    Global.sqlCommand.Parameters.AddWithValue("@State", 100); // 100 : means shut down PC , 101 : means turn on PC                                  

                //    try
                //    {
                //        Global.connection1.Open();
                //        Global.sqlCommand.ExecuteNonQuery();
                //        Global.connection1.Close();
                //    }
                //    catch (Exception ex)
                //    {
                //        string Msg = ex.Message;
                //        Task.Factory.StartNew(() =>
                //        {
                //            MessageBox.Show("CheckLastAndInsertRowsForTurnOnPCintoSqlTest 2" + " Error.\r\n" + "Message : " + ex.Message);
                //        });
                //    }
                //}
                #endregion
            }

            DateTime now = DateTime.Now;
            string sqlFormattedDate2 = now.ToString("yyyy-MM-dd HH:mm:ss.fff");
            for (int j = 1; j <= Global.MachineCount; j++)
            {
                using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                {
                    using (SqlCommand cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "INSERT INTO [History_Changed] (MachineID,Time,State)" +
                            " VALUES(@MachineID,@Time,@State)";
                        cmd.Parameters.AddWithValue("@MachineID", j);
                        cmd.Parameters.AddWithValue("@Time", sqlFormattedDate2);
                        cmd.Parameters.AddWithValue("@State", 101);
                        conn.Open();
                        cmd.ExecuteNonQuery();
                    }
                }
                //Global.sqlCommand.Parameters.Clear();
                //Global.sqlCommand.CommandText = "INSERT INTO [History_Changed] (MachineID,Time,State) " +
                //    "VALUES(@MachineID,@Time,@State)";
                //Global.sqlCommand.Parameters.AddWithValue("@MachineID", j);
                //Global.sqlCommand.Parameters.AddWithValue("@Time", sqlFormattedDate2);
                //Global.sqlCommand.Parameters.AddWithValue("@State", 101); // 100 : means shut down PC , 101 : means turn on PC                                  

                //try
                //{
                //    Global.connection1.Open();
                //    Global.sqlCommand.ExecuteNonQuery();
                //    Global.connection1.Close();
                //}
                //catch (Exception ex)
                //{
                //    string Msg = ex.Message;
                //    Task.Factory.StartNew(() =>
                //    {
                //        MessageBox.Show("CheckLastAndInsertRowsForTurnOnPCintoSqlTest 3" + " Error.\r\n" + "Message : " + ex.Message);
                //    });
                //}

                var sqlHistoryLastStruct = sqlHistoryLast[j - 1];
                sqlHistoryLastStruct.intState = 101;
                sqlHistoryLast[j - 1] = sqlHistoryLastStruct;
                using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                {
                    using (SqlCommand cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "INSERT INTO [History_Changed] (MachineID,Time,State,ChangedReason) " +
                            "VALUES(@MachineID,@Time,@State,@ChangedReason)";
                        cmd.Parameters.AddWithValue("@MachineID", j);
                        cmd.Parameters.AddWithValue("@Time", sqlFormattedDate2);
                        cmd.Parameters.AddWithValue("@State", 101); // 100 : means shut down PC , 101 : means turn on PC                                  
                        cmd.Parameters.AddWithValue("@ChangedReason", 2);
                        conn.Open();
                        cmd.ExecuteNonQuery();
                    }
                }
                //Global.sqlCommand.Parameters.Clear();
                //Global.sqlCommand.CommandText = "INSERT INTO [History_Changed] (MachineID,Time,State,ChangedReason)" +
                //" VALUES(@MachineID,@Time,@State,@ChangedReason)";
                //Global.sqlCommand.Parameters.AddWithValue("@MachineID", j);
                //Global.sqlCommand.Parameters.AddWithValue("@Time", sqlFormattedDate2);
                //Global.sqlCommand.Parameters.AddWithValue("@State", 101); // 100 : means shut down PC , 101 : means turn on PC                                  
                //Global.sqlCommand.Parameters.AddWithValue("@ChangedReason", 2);

                //try
                //{
                //    Global.connection1.Open();
                //    Global.sqlCommand.ExecuteNonQuery();
                //    Global.connection1.Close();
                //}
                //catch (Exception ex)
                //{
                //    string Msg = ex.Message;
                //    Task.Factory.StartNew(() =>
                //    {
                //        MessageBox.Show("CheckLastAndInsertRowsForTurnOnPCintoSqlTest 4" + " Error.\r\n" + "Message : " + ex.Message);
                //    });
                //}

            }
        }


        Color State2Color(int State) // 0 : gray light  1 : green light  2 : yellow light  3 : red light
        {
            switch (State)
            {
                // Offline
                case -1:
                    return Color.Black;
                // Idle
                case 0:
                    return Color.White;
                // Run
                case 1:
                    return Color.FromArgb(34, 177, 76); // Green
                // Prepare
                case 2:
                    return Color.FromArgb(255, 242, 0); // Yellow
                // Alarm
                case 3:
                    return Color.FromArgb(237, 28, 36); // Red
                // Software Open
                case 101:
                    return Color.SlateGray;
                // Software Closed
                case 100:
                    return Color.DarkGray;
                default:
                    return Color.White;
            }
        }

        private void checkedDropDownList_perf_ItemCheckedChanged(object sender, RadCheckedListDataItemEventArgs e)
        {
            if (e.Item.Index != -1)
            {
                // 選擇項目增減時，dict也會增減
                if (e.Item.Checked)
                {
                    try
                    {
                        Performance.ExpectedQuantitiesByName.Add(e.Item.Text, 0);
                    }
                    catch { }
                }
                else
                {
                    string key = Performance.ExpectedQuantitiesByName.Keys.Where(x => x == e.Item.Text).First();
                    Performance.ExpectedQuantitiesByName.Remove(key);
                }
            }
            if (checkedDropDownList_perf.CheckedItems.Count == 0)
            {
                try
                {
                    checkedDropDownList_perf.Items[0].Checked = true;
                }
                catch { }
            }
        }

        //private void radTextBox7_KeyDown(object sender, KeyEventArgs e)
        //{
        //    //if (e.KeyCode == Keys.Enter)
        //    //{
        //    //    XmlDocument xmlDoc = new XmlDocument();
        //    //    xmlDoc.Load("xml/XMLParameters.xml");
        //    //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Machine");
        //    //    foreach (XmlNode node in xmlNodeList)
        //    //    {
        //    //        if(Convert.ToInt32(node.SelectSingleNode("no").InnerText)==1)
        //    //        {
        //    //            node.SelectSingleNode("IP").InnerText = radTextBox7.Text;
        //    //            xmlDoc.Save("xml/XMLParameters.xml");
        //    //            this.ActiveControl = null;
        //    //            //SendKeys.Send("{TAB}");
        //    //            //this.ActiveControl = label31;
        //    //        }
        //    //    }

        //    //}
        //    if (e.KeyCode == Keys.Enter)
        //    {
        //        //UpdateXMLParametersMachineIP(radTextBox7, 1);
        //        //UpdateHistory_RealtimeMachineIP(1);
        //        //UpdatecncIP(radTextBox7, 1);
        //        //radTextBox7.Text = Global.cncIP[0];
        //        bool result = false;

        //        if (radTextBox7.Text.TrimEnd(' ') == "")
        //        {
        //            result = true;
        //            radTextBox7.Text = "";
        //        }
        //        else
        //        {
        //            try
        //            {
        //                result = true;
        //                radTextBox7.Text = IPAddress.Parse(radTextBox7.Text).ToString();
        //            }

        //            catch (Exception ex)
        //            {
        //                result = false;
        //                string stringValue;
        //                stringDisplayDic.TryGetValue("_page11_msgboxstring1", out stringValue);
        //                //MessageBox.Show("IP輸入異常\r\n" + "Source : " + ex.Source + "\r\n" + "Message : " + ex.Message);
        //                MessageBox.Show(stringValue + "\r\n" + "Source : " + ex.Source + "\r\n" + "Message : " + ex.Message);
        //            }
        //        }
        //        if (result == true)
        //        {
        //            UpdateXMLParametersMachineIP(radTextBox7, 1);
        //            UpdateHistory_RealtimeMachineIP(1);
        //            UpdatecncIP(radTextBox7, 1);
        //        }
        //        radTextBox7.Text = Global.cncIP[0];

        //        if (radTextBox7.Text.TrimEnd(' ') != "") //211117
        //        {
        //            int c = 0;
        //            for (int i = 0; i < 8; i++)
        //            {
        //                if (radTextBox7.Text == Global.cncIP[i]) c++;
        //            }
        //            if (c > 1)
        //            {
        //                string stringValue;
        //                stringDisplayDic.TryGetValue("_page11_msgboxstring2", out stringValue);
        //                //MessageBox.Show("此IP已存在");
        //                MessageBox.Show(stringValue);
        //            }

        //        }

        //        //this.ActiveControl = null;
        //        radButton1_Click_1_without_updateDB(); // 211117
        //    }
        //}

        //private void radTextBox8_KeyDown(object sender, KeyEventArgs e)
        //{
        //    //if (e.KeyCode == Keys.Enter)
        //    //{
        //    //    XmlDocument xmlDoc = new XmlDocument();
        //    //    xmlDoc.Load("xml/XMLParameters.xml");
        //    //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Machine");
        //    //    foreach (XmlNode node in xmlNodeList)
        //    //    {
        //    //        if (Convert.ToInt32(node.SelectSingleNode("no").InnerText) == 1)
        //    //        {
        //    //            node.SelectSingleNode("port").InnerText = radTextBox8.Text;
        //    //            xmlDoc.Save("xml/XMLParameters.xml");
        //    //            this.ActiveControl = null;
        //    //            //SendKeys.Send("{TAB}");
        //    //        }
        //    //    }

        //    //}
        //    if (e.KeyCode == Keys.Enter)
        //    {
        //        UpdateXMLParametersMachinePort(radTextBox8, 1);
        //        Updatecncport(radTextBox8, 1);
        //        radTextBox8.Text = Global.cncport[0].ToString();
        //        this.ActiveControl = null;
        //    }
        //}

        //private void UpdateXMLParametersMachineIP2(IpPortSetting control, int machineno) //更新後使用
        //{
        //    XmlDocument xmlDoc = new XmlDocument();
        //    xmlDoc.Load("xml/IpParameters.xml");
        //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Foo/Parameters/Machine");
        //    foreach (XmlNode node in xmlNodeList)
        //    {
        //        if (Convert.ToInt32(node.SelectSingleNode("no").InnerText) == machineno)
        //        {
        //            node.SelectSingleNode("IP").InnerText = control.ipAddress;
        //            xmlDoc.Save("xml/IpParameters.xml");
        //            control.ipAddress = node.SelectSingleNode("IP").InnerText;
        //        }
        //    }

        //}
        //private void UpdateXMLParametersMachineIP(Control control, int machineno)
        //{
        //    XmlDocument xmlDoc = new XmlDocument();
        //    xmlDoc.Load("xml/XMLParameters.xml");
        //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Number");
        //    foreach (XmlNode node in xmlNodeList)
        //    {
        //        if (Convert.ToInt32(node.SelectSingleNode("no").InnerText) == machineno)
        //        {
        //            node.SelectSingleNode("IP").InnerText = control.Text;
        //            xmlDoc.Save("xml/XMLParameters.xml");
        //            control.Text = node.SelectSingleNode("IP").InnerText;
        //        }
        //    }

        //}

        private void UpdateXMLParametersEmail(string itemname, string valuestring)
        {
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Email");
            foreach (XmlNode node in xmlNodeList)
            {
                if (Convert.ToString(node.SelectSingleNode("Item").InnerText) == itemname)
                {
                    node.SelectSingleNode("ValueString").InnerText = valuestring;
                    xmlDoc.Save("xml/XMLParameters.xml");
                }
            }

        }

        private void UpdateXMLParametersSetting(string itemname, string valuestring)
        {
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Setting");
            foreach (XmlNode node in xmlNodeList)
            {
                if (Convert.ToString(node.SelectSingleNode("Item").InnerText) == itemname)
                {
                    node.SelectSingleNode("ValueString").InnerText = valuestring;
                    xmlDoc.Save("xml/XMLParameters.xml");
                }
            }

        }

        //private void UpdateXMLParametersLanguage(string itemname, string valuestring)
        //{
        //    XmlDocument xmlDoc = new XmlDocument();
        //    xmlDoc.Load("xml/XMLParameters.xml");
        //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Language");
        //    foreach (XmlNode node in xmlNodeList)
        //    {
        //        if (Convert.ToString(node.SelectSingleNode("Item").InnerText) == itemname)
        //        {
        //            node.SelectSingleNode("ValueString").InnerText = valuestring;
        //            xmlDoc.Save("xml/XMLParameters.xml");
        //        }
        //    }

        //}

        //private void UpdatecncIP(Control control, int machineno)
        //{
        //    Global.cncIP[machineno - 1] = control.Text;
        //}
        //private void UpdatecncIP2(IpPortSetting control, int machineno)
        //{
        //    Global.cncIP[machineno - 1] = control.IP;
        //}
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
        //private void UpdateXMLParametersMachinePort2(IpPortSetting control, int machineno)
        //{
        //    XmlDocument xmlDoc = new XmlDocument();
        //    xmlDoc.Load("xml/XMLParameters.xml");
        //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Machine");
        //    foreach (XmlNode node in xmlNodeList)
        //    {
        //        if (Convert.ToInt32(node.SelectSingleNode("no").InnerText) == machineno)
        //        {
        //            node.SelectSingleNode("port").InnerText = control.port;
        //            xmlDoc.Save("xml/XMLParameters.xml");
        //            control.port = node.SelectSingleNode("port").InnerText;
        //        }
        //    }

        //}
        //private void Updatecncport(Control control, int machineno)
        //{
        //    Global.cncport[machineno - 1] = Convert.ToInt32(control.Text);
        //}
        //private void Updatecncport2(IpPortSetting control, int machineno)
        //{
        //    Global.cncport[machineno - 1] = Convert.ToInt32(control.port);
        //}

        /// <summary>
        /// 更新History_RealTime資料表
        /// </summary>
        /// <param name="machineID">機台索引，從1開始</param>
        private void UpdateHistory_RealtimeMachineIP(int machineID)
        {
            string DateTimeNowstring = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
            using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
            {
                using (SqlCommand cmd = conn.CreateCommand())
                {
                    cmd.CommandText = "UPDATE History_RealTime " +
                        "SET Time = @Time," +
                        "IP = @IP " +
                        "WHERE MachineID = @MachineID";
                    cmd.Parameters.AddWithValue("@Time", DateTimeNowstring);
                    cmd.Parameters.AddWithValue("@IP", Global.IPs[machineID - 1]);
                    cmd.Parameters.AddWithValue("@MachineID", machineID);
                    conn.Open();
                    cmd.ExecuteNonQuery();
                }
            }
        }

        private void radioButton_perfMachine_CheckStateChanged(object sender, EventArgs e)
        {
            if (radioButton_perfMachine.IsChecked)
            {
                BindingSource bs = new BindingSource(_machineNamesByNum, null);
                dropDownList_perf.DataSource = bs;
                dropDownList_perf.DisplayMember = "Value";
                dropDownList_perf.ValueMember = "Key";
                bs = new BindingSource(_machineNamesByNum, null);
                checkedDropDownList_perf.DataSource = bs;
                checkedDropDownList_perf.DisplayMember = "Value";
                checkedDropDownList_perf.ValueMember = "Key";
            }
            else
            {
                dropDownList_perf.DataSource = _staffsById;
                dropDownList_perf.DisplayMember = "Value";
                dropDownList_perf.ValueMember = "Key";
                checkedDropDownList_perf.DataSource = _staffsById;
                checkedDropDownList_perf.DisplayMember = "Value";
                checkedDropDownList_perf.ValueMember = "Key";
            }
            try
            {
                checkedDropDownList_perf.Items[0].Checked = true;
            }
            catch { }
        }

        private void radTimePicker1_Leave(object sender, EventArgs e)
        {
            //fr UpdateXMLParametersMachinePort(Control control, int machineno)
            //string valuestring = ((DateTime)radTimePicker1.Value).ToString("yyyy-MM-dd HH:mm:ss.fff");
            DateTime dateTime = (DateTime)timePicker_utilStartTime.Value;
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
            DateTime dateTime = (DateTime)timePicker_utilEndTime.Value;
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
            TimeSpan timeSpan = (TimeSpan)timeSpanPicker_utilRestTime.Value;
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

        //static void ScanMachine(object o)
        CancellationTokenSource cts = new CancellationTokenSource();
        CancellationToken cancelToken;

        void ScanMachine(object o)
        {
            try
            {
                string strDisplay;
                string myretstring;
                string strConnectionError;
                bool boolConnectionKeyLatch = false; // false : enable connection  true : disable connection

                int scanmachineno = (int)o;
                SingletonInOut singletonInOut = new SingletonInOut();

                SingletonMach1 singletonMach1 = SingletonMach1.GetInstance(scanmachineno); //220222
                singletonMach1.ShowUniqueKey(scanmachineno);
                cancelToken = cts.Token;

                for (; ; )
                {
                    Stopwatch sw = new Stopwatch();
                    Stopwatch sw_total = new Stopwatch();


                    strDisplay = "";
                    myretstring = "[myret]\r\n";
                    strConnectionError = "";


                    //------------------ scan --------------------------
                    sw_total.Start();
                    lock (lockList[scanmachineno])
                    {
                        //Thread.Sleep(10000);
                        singletonInOut = macList[scanmachineno].singletonInOut;
                        if (macList[scanmachineno].boolConnectKeyPress == true)
                        {
                            macList[scanmachineno].boolConnectKeyPress = false;
                            boolConnectionKeyLatch = !boolConnectionKeyLatch;
                        }
                    }

                    if (cancelToken.IsCancellationRequested)
                    {
                        cancelToken.ThrowIfCancellationRequested();
                    }


                    if (Global.IsConnected[scanmachineno] == false && boolConnectionKeyLatch == false) // connect to cnc
                    {
                        if (Global.IPs[scanmachineno] != "")
                        {
                            ushort h = new ushort();
                            Focas1.focas_ret ret1 = (Focas1.focas_ret)Focas1.cnc_allclibhndl3(Global.IPs[scanmachineno], (ushort)Global.Ports[scanmachineno], 1, out h);
                            Global.LibHndls[scanmachineno] = h;
                            Global.IsConnected[scanmachineno] = (ret1 == Focas1.EW_OK) ? true : false;
                            if (Global.IsConnected[scanmachineno] == false)
                            {
                                for (int i = 0; i < 120; i++) // sleep 60 times and 1000ms per time
                                {
                                    Thread.Sleep(500);
                                    lock (lockList[scanmachineno])
                                    {
                                        if (singletonMach1.boolConnectKeyPress == true)
                                        {
                                            singletonMach1.boolConnectKeyPress = false;
                                            boolConnectionKeyLatch = !boolConnectionKeyLatch;
                                            break;
                                        }
                                    }

                                    //if (scanmachineno == 0)
                                    //{
                                    //    lock (lock1)
                                    //    {
                                    //        if (singletonMach1.boolConnectKeyPress == true)
                                    //        {
                                    //            singletonMach1.boolConnectKeyPress = false;
                                    //            boolConnectionKeyLatch = !boolConnectionKeyLatch;
                                    //            break;
                                    //        }
                                    //    }
                                    //}
                                }
                            }
                            //Porter211013 start
                            else
                            {
                                //Focas1.ODBSYS oDBSYS = new Focas1.ODBSYS();
                                Focas1.focas_ret focas_ret = (Focas1.focas_ret)Focas1.cnc_sysinfo(Global.LibHndls[scanmachineno], Global.SystemInfo[scanmachineno]);
                                if (focas_ret == Focas1.EW_OK)
                                {
                                    short addinfo = Global.SystemInfo[scanmachineno].addinfo;
                                    byte[] byteaddinfo = BitConverter.GetBytes(addinfo);
                                    BitArray bitArray = new BitArray(byteaddinfo); //bitArray[8]
                                    string is_i = (bitArray[1] == true) ? "i" : "";
                                    int model_no = (int)(byteaddinfo[1] & 0xff);
                                    string[] modelnames = new string[7] { "", "A", "B", "C", "D", "", "F" };
                                    string modelname = "";
                                    if (model_no >= 0 && model_no < 7) modelname = modelnames[model_no];
                                    short max_axis = Global.SystemInfo[scanmachineno].max_axis;
                                    string cnc_type = new String(Global.SystemInfo[scanmachineno].cnc_type);
                                    string mt_type = new String(Global.SystemInfo[scanmachineno].mt_type);
                                    string series = new String(Global.SystemInfo[scanmachineno].series);
                                    string version = new String(Global.SystemInfo[scanmachineno].version);
                                    string axes = new String(Global.SystemInfo[scanmachineno].axes);

                                    Global.MachineNames[scanmachineno] = cnc_type + is_i + modelname + " (" + mt_type + version + " " + series + ")";
                                }

                                //Focas1.ODBSYSEX oDBSYSEX = new Focas1.ODBSYSEX();
                                focas_ret = (Focas1.focas_ret)Focas1.cnc_sysinfo_ex(Global.LibHndls[scanmachineno], Global.SystemInfo2[scanmachineno]);
                                if (focas_ret == Focas1.EW_OK)
                                {
                                    short max_axis = Global.SystemInfo2[scanmachineno].max_axis;
                                    short max_spdl = Global.SystemInfo2[scanmachineno].max_spdl;
                                    short max_path = Global.SystemInfo2[scanmachineno].max_path;
                                    short max_mchn = Global.SystemInfo2[scanmachineno].max_mchn;
                                    short ctrl_axis = Global.SystemInfo2[scanmachineno].ctrl_axis;
                                    short ctrl_srvo = Global.SystemInfo2[scanmachineno].ctrl_srvo;
                                    short ctrl_spdl = Global.SystemInfo2[scanmachineno].ctrl_spdl;
                                    short ctrl_path = Global.SystemInfo2[scanmachineno].ctrl_path;
                                    short ctrl_mchn = Global.SystemInfo2[scanmachineno].ctrl_mchn;
                                    //short[] reserved = new short[3];
                                    short[] reserved = Global.SystemInfo2[scanmachineno].reserved;
                                    //public ODBSYSEX_data path = new ODBSYSEX_data();
                                    Focas1.ODBSYSEX_data path = Global.SystemInfo2[scanmachineno].path;
                                    Focas1.ODBSYSEX_path[] pathdata = new Focas1.ODBSYSEX_path[10]
                                    {
                                       Global.SystemInfo2[scanmachineno].path.data1, Global.SystemInfo2[scanmachineno].path.data2, Global.SystemInfo2[scanmachineno].path.data3, Global.SystemInfo2[scanmachineno].path.data4,
                                       Global.SystemInfo2[scanmachineno].path.data5, Global.SystemInfo2[scanmachineno].path.data6, Global.SystemInfo2[scanmachineno].path.data7, Global.SystemInfo2[scanmachineno].path.data8,
                                       Global.SystemInfo2[scanmachineno].path.data9, Global.SystemInfo2[scanmachineno].path.data10
                                    };

                                    short[] path_system = new short[10];
                                    short[] path_group = new short[10];
                                    short[] path_attrib = new short[10];
                                    short[] path_ctrl_axis = new short[10];
                                    short[] path_ctrl_srvo = new short[10];
                                    short[] path_ctrl_spdl = new short[10];
                                    short[] path_mchn_no = new short[10];
                                    short[] path_reserved = new short[10];

                                    for (int i = 0; i < 10; i++)
                                    {
                                        path_system[i] = pathdata[i].system;
                                        path_group[i] = pathdata[i].group;
                                        path_attrib[i] = pathdata[i].attrib;
                                        path_ctrl_axis[i] = pathdata[i].ctrl_axis;
                                        path_ctrl_srvo[i] = pathdata[i].ctrl_srvo;
                                        path_ctrl_spdl[i] = pathdata[i].ctrl_spdl;
                                        path_mchn_no[i] = pathdata[i].mchn_no;
                                        path_reserved[i] = pathdata[i].reserved;
                                    }

                                }

                                //focas_ret = (Focas1.focas_ret)Focas1.cnc_exaxisname2(unsigned short FlibHndl, short type, short absolute, short * num, char(*axname)[4]); //cnc_exaxisname2 doesn't exist
                                short type1 = 0; // 0 : Controlled axis name , 1 : Spindle name
                                short num1 = Global.SystemInfo2[scanmachineno].ctrl_axis; // will output actual read num
                                                                                          //Focas1.ODBEXAXISNAME oDBEXAXISNAME_ctrl = new Focas1.ODBEXAXISNAME();
                                focas_ret = (Focas1.focas_ret)Focas1.cnc_exaxisname(Global.LibHndls[scanmachineno], type1, ref num1, Global.AxisNames[scanmachineno]);

                                if (focas_ret == Focas1.EW_OK)
                                {
                                    //string[] axname = new string[32] {  oDBEXAXISNAME_ctrl.axname1, oDBEXAXISNAME_ctrl.axname2, oDBEXAXISNAME_ctrl.axname3, oDBEXAXISNAME_ctrl.axname4,
                                    //                                    oDBEXAXISNAME_ctrl.axname5, oDBEXAXISNAME_ctrl.axname6, oDBEXAXISNAME_ctrl.axname7, oDBEXAXISNAME_ctrl.axname8,
                                    //                                    oDBEXAXISNAME_ctrl.axname9, oDBEXAXISNAME_ctrl.axname10, oDBEXAXISNAME_ctrl.axname11, oDBEXAXISNAME_ctrl.axname12,
                                    //                                    oDBEXAXISNAME_ctrl.axname13, oDBEXAXISNAME_ctrl.axname14, oDBEXAXISNAME_ctrl.axname15, oDBEXAXISNAME_ctrl.axname16,
                                    //                                    oDBEXAXISNAME_ctrl.axname17, oDBEXAXISNAME_ctrl.axname18, oDBEXAXISNAME_ctrl.axname19, oDBEXAXISNAME_ctrl.axname20,
                                    //                                    oDBEXAXISNAME_ctrl.axname21, oDBEXAXISNAME_ctrl.axname22, oDBEXAXISNAME_ctrl.axname23, oDBEXAXISNAME_ctrl.axname24,
                                    //                                    oDBEXAXISNAME_ctrl.axname25, oDBEXAXISNAME_ctrl.axname26, oDBEXAXISNAME_ctrl.axname27, oDBEXAXISNAME_ctrl.axname28,
                                    //                                    oDBEXAXISNAME_ctrl.axname29, oDBEXAXISNAME_ctrl.axname30, oDBEXAXISNAME_ctrl.axname31, oDBEXAXISNAME_ctrl.axname32 };

                                    Global.ctrl_axname[scanmachineno] = new string[32] {
                                            Global.AxisNames[scanmachineno].axname1, Global.AxisNames[scanmachineno].axname2, Global.AxisNames[scanmachineno].axname3, Global.AxisNames[scanmachineno].axname4,
                                            Global.AxisNames[scanmachineno].axname5, Global.AxisNames[scanmachineno].axname6, Global.AxisNames[scanmachineno].axname7, Global.AxisNames[scanmachineno].axname8,
                                            Global.AxisNames[scanmachineno].axname9, Global.AxisNames[scanmachineno].axname10, Global.AxisNames[scanmachineno].axname11, Global.AxisNames[scanmachineno].axname12,
                                            Global.AxisNames[scanmachineno].axname13, Global.AxisNames[scanmachineno].axname14, Global.AxisNames[scanmachineno].axname15, Global.AxisNames[scanmachineno].axname16,
                                            Global.AxisNames[scanmachineno].axname17, Global.AxisNames[scanmachineno].axname18, Global.AxisNames[scanmachineno].axname19, Global.AxisNames[scanmachineno].axname20,
                                            Global.AxisNames[scanmachineno].axname21, Global.AxisNames[scanmachineno].axname22, Global.AxisNames[scanmachineno].axname23, Global.AxisNames[scanmachineno].axname24,
                                            Global.AxisNames[scanmachineno].axname25, Global.AxisNames[scanmachineno].axname26, Global.AxisNames[scanmachineno].axname27, Global.AxisNames[scanmachineno].axname28,
                                            Global.AxisNames[scanmachineno].axname29, Global.AxisNames[scanmachineno].axname30, Global.AxisNames[scanmachineno].axname31, Global.AxisNames[scanmachineno].axname32
                                    };
                                }

                                short type2 = 1; // 0 : Controlled axis name , 1 : Spindle name
                                short num2 = Global.SystemInfo2[scanmachineno].ctrl_spdl; // will output actual read num
                                                                                          //Focas1.ODBEXAXISNAME oDBEXAXISNAME_spdl = new Focas1.ODBEXAXISNAME();
                                focas_ret = (Focas1.focas_ret)Focas1.cnc_exaxisname(Global.LibHndls[scanmachineno], type2, ref num2, Global.SpindleNames[scanmachineno]);

                                if (focas_ret == Focas1.EW_OK)
                                {
                                    Global.spdl_axname[scanmachineno] = new string[32] {
                                            Global.SpindleNames[scanmachineno].axname1, Global.SpindleNames[scanmachineno].axname2, Global.SpindleNames[scanmachineno].axname3, Global.SpindleNames[scanmachineno].axname4,
                                            Global.SpindleNames[scanmachineno].axname5, Global.SpindleNames[scanmachineno].axname6, Global.SpindleNames[scanmachineno].axname7, Global.SpindleNames[scanmachineno].axname8,
                                            Global.SpindleNames[scanmachineno].axname9, Global.SpindleNames[scanmachineno].axname10, Global.SpindleNames[scanmachineno].axname11, Global.SpindleNames[scanmachineno].axname12,
                                            Global.SpindleNames[scanmachineno].axname13, Global.SpindleNames[scanmachineno].axname14, Global.SpindleNames[scanmachineno].axname15, Global.SpindleNames[scanmachineno].axname16,
                                            Global.SpindleNames[scanmachineno].axname17, Global.SpindleNames[scanmachineno].axname18, Global.SpindleNames[scanmachineno].axname19, Global.SpindleNames[scanmachineno].axname20,
                                            Global.SpindleNames[scanmachineno].axname21, Global.SpindleNames[scanmachineno].axname22, Global.SpindleNames[scanmachineno].axname23, Global.SpindleNames[scanmachineno].axname24,
                                            Global.SpindleNames[scanmachineno].axname25, Global.SpindleNames[scanmachineno].axname26, Global.SpindleNames[scanmachineno].axname27, Global.SpindleNames[scanmachineno].axname28,
                                            Global.SpindleNames[scanmachineno].axname29, Global.SpindleNames[scanmachineno].axname30, Global.SpindleNames[scanmachineno].axname31, Global.SpindleNames[scanmachineno].axname32
                                    };

                                }

                                //focas_ret = (Focas1.focas_ret)Focas1.cnc_getlanguage(mycncHandle, short * language); //there is no such fn 
                                short language = 0;
                                Focas1.IODBPSD iODBPSD = new Focas1.IODBPSD();
                                focas_ret = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.LibHndls[scanmachineno], 3281, 0, 8, iODBPSD);
                                language = iODBPSD.u.idata;
                                //0:英,1:日,2:德,3:法,4:中,5:義,6:韓,7:西,8:荷,9:丹,10:葡,11:波,12:匈,13:瑞典,14:捷,15:簡中,16:俄

                                //string EncodingStr = "Shift-JIS";
                                switch (language)
                                {
                                    case 1://Japanease Shift-JIS
                                    case 4://Chinese Shift-JIS 
                                        Global.EncodingStr[scanmachineno] = "Shift-JIS";
                                        break;
                                    case 6://Korean  Code Page 949
                                        Global.EncodingStr[scanmachineno] = "ks_c_5601-1987";
                                        break;
                                    case 15://Simplified Chinese GB2312
                                        Global.EncodingStr[scanmachineno] = "GB2312";
                                        break;
                                    default:
                                        Global.EncodingStr[scanmachineno] = "us-ascii";
                                        break;
                                }
                                //string message = System.Text.Encoding.GetEncoding(EncodingStr).GetString(oDBALMMSG2.msg1.alm_msg).Split("\0")[0].ToString();
                            }
                            //Porter211013 end
                        }
                    }



                    Focas1.ODBST oDBST = new Focas1.ODBST();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_statinfo
                    {

                        sw.Restart();
                        Focas1.focas_ret ret2 = (Focas1.focas_ret)Focas1.cnc_statinfo(Global.LibHndls[scanmachineno], oDBST);
                        sw.Stop();

                        if (ret2 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret2:" + ret2.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret2 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret2:" + ret2.ToString() + "\r\n";
                        }

                        if (ret2 == Focas1.EW_OK) { myretstring += "2:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "2:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                    }


                    Focas1.ODBALMMSG2 oDBALMMSG2 = new Focas1.ODBALMMSG2();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdalmmsg2
                    {
                        short x2 = 10;

                        sw.Restart();
                        Focas1.focas_ret ret3 = (Focas1.focas_ret)Focas1.cnc_rdalmmsg2(Global.LibHndls[scanmachineno], -1, ref x2, oDBALMMSG2);
                        sw.Stop();

                        if (ret3 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret3:" + ret3.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret3 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret3:" + ret3.ToString() + "\r\n";
                        }

                        string alm_msg_str1 = (oDBALMMSG2.msg1.alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[scanmachineno]).GetString(oDBALMMSG2.msg1.alm_msg).Split('\0')[0].ToString();//Porter 211014
                        string alm_msg_str2 = (oDBALMMSG2.msg2.alm_msg == null) ? "" : System.Text.Encoding.GetEncoding(Global.EncodingStr[scanmachineno]).GetString(oDBALMMSG2.msg2.alm_msg).Split('\0')[0].ToString();//Porter 211014
                        strDisplay += "<<almmsg2.msg1>>" + "\r\n"          // Porter 211014
                             + "almno:" + oDBALMMSG2.msg1.alm_no.ToString() + ";\r\n"
                             + "type:" + oDBALMMSG2.msg1.type.ToString() + ";\r\n"
                             + "axis:" + oDBALMMSG2.msg1.axis.ToString() + ";\r\n"
                             + "msg_len:" + oDBALMMSG2.msg1.msg_len.ToString() + ";\r\n"
                             + "alm_msg:" + alm_msg_str1 + ";\r\n";
                        strDisplay += "<<almmsg2.msg2>>" + "\r\n"
                                     + "almno:" + oDBALMMSG2.msg2.alm_no.ToString() + ";\r\n"
                                     + "type:" + oDBALMMSG2.msg2.type.ToString() + ";\r\n"
                                     + "axis:" + oDBALMMSG2.msg2.axis.ToString() + ";\r\n"
                                     + "msg_len:" + oDBALMMSG2.msg2.msg_len.ToString() + ";\r\n"
                                     + "alm_msg:" + alm_msg_str2 + ";\r\n";

                        if (ret3 == Focas1.EW_OK) { myretstring += "3:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "3:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                        //}
                    }


                    ushort myhisno = 0;



                    Focas1.ODBAHIS5 oDBAHIS5 = new Focas1.ODBAHIS5();



                    Focas1.IODBPSD_1 iODBPSD_1_1 = new Focas1.IODBPSD_1();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdparam : 6711
                    {

                        sw.Restart();
                        Focas1.focas_ret ret8 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.LibHndls[scanmachineno], 6711, 0, 8, iODBPSD_1_1);  // param 6711 : PARTS COUNT
                        sw.Stop();

                        if (ret8 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret8:" + ret8.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret8 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret8:" + ret8.ToString() + "\r\n";
                        }

                        if (ret8 == Focas1.EW_OK) { myretstring += "8:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "8:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                    }


                    Focas1.IODBPSD_1 iODBPSD_1_2 = new Focas1.IODBPSD_1();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdparam : 6712
                    {

                        sw.Restart();
                        Focas1.focas_ret ret9 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.LibHndls[scanmachineno], 6712, 0, 8, iODBPSD_1_2);  // param 6712 : PARTS TOTAL
                        sw.Stop();

                        if (ret9 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret9:" + ret9.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret9 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret9:" + ret9.ToString() + "\r\n";
                        }

                        if (ret9 == Focas1.EW_OK) { myretstring += "9:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "9:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }


                    Focas1.IODBPSD_1 iODBPSD_1_3 = new Focas1.IODBPSD_1();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdparam : 6713
                    {

                        sw.Restart();
                        Focas1.focas_ret ret10 = (Focas1.focas_ret)Focas1.cnc_rdparam(Global.LibHndls[scanmachineno], 6713, 0, 8, iODBPSD_1_3);  // param 6713 : PARTS REQUIRED
                        sw.Stop();

                        if (ret10 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret10:" + ret10.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret10 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret10:" + ret10.ToString() + "\r\n";
                        }

                        strDisplay += "<<param>>" + "\r\n"
                                                   + "parts count:" + iODBPSD_1_1.ldata.ToString() + ";\r\n"
                                                   + "parts total:" + iODBPSD_1_2.ldata.ToString() + ";\r\n"
                                                   + "parts required:" + iODBPSD_1_3.ldata.ToString() + ";\r\n";
                        if (ret10 == Focas1.EW_OK) { myretstring += "10:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "10:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }


                    Focas1.ODBM oDBM = new Focas1.ODBM();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdmacro : 4120
                    {

                        string strVal;
                        int intmytoolno = 0;

                        sw.Restart();
                        Focas1.focas_ret ret11 = (Focas1.focas_ret)Focas1.cnc_rdmacro(Global.LibHndls[scanmachineno], 4120, 10, oDBM);   // macro 4120 : tool number
                        sw.Stop();

                        if (ret11 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret11:" + ret11.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret11 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret11:" + ret11.ToString() + "\r\n";
                        }

                        if (ret11 == Focas1.EW_OK)
                        {
                            strVal = string.Format("{0:d9}", Math.Abs(oDBM.mcr_val));
                            if (0 < oDBM.dec_val) strVal = strVal.Insert(9 - oDBM.dec_val, ".");
                            if (oDBM.mcr_val < 0) strVal = "-" + strVal;
                            intmytoolno = (int)Convert.ToDouble(strVal);
                        }
                        else // if ret = EW_NUMBER -> EW_RANGE   // 210428
                        {
                            oDBM.mcr_val = 0;
                            oDBM.dec_val = 9;
                        }

                        strDisplay += "<<tool no>>" //+ "\r\n"
                                      + "tool no:" + intmytoolno.ToString() + ";\r\n";
                        if (ret11 == Focas1.EW_OK) { myretstring += "11:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "11:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }

                    int prog_no = 0;
                    int blk_no = 0;
                    if (Global.IsConnected[scanmachineno] == true)// && oDBST.run == 3)  //cnc_rdactpt : prog no,blk no
                    {

                        sw.Restart();
                        Focas1.focas_ret ret12 = (Focas1.focas_ret)Focas1.cnc_rdactpt(Global.LibHndls[scanmachineno], out int my_prog_no, out int my_blk_no);
                        sw.Stop();
                        prog_no = my_prog_no;
                        blk_no = my_blk_no;

                        if (ret12 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError = "M." + (scanmachineno + 1).ToString() + " ret12:" + ret12.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret12 > 0)
                        {
                        }

                        strDisplay += "<<blk label>>" + "\r\n"
                                                     + "blk label:" + blk_no.ToString() + ";\r\n"
                                                     + "prog no:" + prog_no.ToString() + ";\r\n";

                        if (ret12 == Focas1.EW_OK) { myretstring += "12:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "12:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }


                    Focas1.OPMSG3 oPMSG3 = new Focas1.OPMSG3();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdopmsg3
                    {
                        short temp = 1;

                        sw.Restart();
                        Focas1.focas_ret ret13 = (Focas1.focas_ret)Focas1.cnc_rdopmsg3(Global.LibHndls[scanmachineno], -1, ref temp, oPMSG3);
                        sw.Stop();

                        if (ret13 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret13:" + ret13.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret13 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret13:" + ret13.ToString() + "\r\n";
                        }

                        strDisplay += "<<opmsg>>" + "\r\n"
                                                     + "data:" + oPMSG3.msg1.data.ToString() + ";\r\n"
                                                     + "datano:" + oPMSG3.msg1.datano.ToString() + ";\r\n"
                                                     + "type:" + oPMSG3.msg1.type.ToString() + ";\r\n";
                        if (ret13 == Focas1.EW_OK) { myretstring += "13:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "13:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }

                    /*---------------------210407 CNC user login----------------------------*/
                    Focas1.ODBM oDBM_2 = new Focas1.ODBM();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdmacro : 888
                    {

                        string strVal;
                        int intmyuserloginno = 0;

                        sw.Restart();
                        Focas1.focas_ret ret14 = (Focas1.focas_ret)Focas1.cnc_rdmacro(Global.LibHndls[scanmachineno], 888, 10, oDBM_2);   // macro 4120 : tool number
                        sw.Stop();

                        if (ret14 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret14:" + ret14.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret14 > 0)
                        {
                            if (ret14 != Focas1.focas_ret.EW_NUMBER)  // 210428
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret14:" + ret14.ToString() + "\r\n";
                        }

                        if (ret14 == Focas1.EW_OK)
                        {
                            strVal = string.Format("{0:d9}", Math.Abs(oDBM_2.mcr_val));
                            if (0 < oDBM_2.dec_val) strVal = strVal.Insert(9 - oDBM_2.dec_val, ".");
                            if (oDBM_2.mcr_val < 0) strVal = "-" + strVal;
                            intmyuserloginno = (int)Convert.ToDouble(strVal);
                        }
                        else // if ret = EW_NUMBER -> EW_RANGE   // 210428
                        {
                            oDBM_2.mcr_val = 0;
                            oDBM_2.dec_val = 9;
                        }

                        strDisplay += "<<user no>>" //+ "\r\n"
                                      + "user no:" + intmyuserloginno.ToString() + ";\r\n";
                        if (ret14 == Focas1.EW_OK) { myretstring += "14:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "14:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    /*---------------------210407 CNC user login----------------------------*/

                    /*---------------------210407 PMC read for dashboard--------------------*/
                    byte[] PMCbytes = new byte[24]; // 8 + 1926 - 1911 + 1 = 24 

                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdmacro : 888
                    {
                        sw.Restart();
                        Focas1.focas_ret ret15 = (Focas1.focas_ret)Focas1.pmc_rdpmcrng(Global.LibHndls[scanmachineno], 5, 0, 1911, 1926, 24, PMCbytes);
                        sw.Stop();
                        if (ret15 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret15:" + ret15.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret15 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret15:" + ret15.ToString() + "\r\n";
                        }

                        byte[] mybytes1 = new byte[8];
                        byte[] mybytes2 = new byte[8];
                        byte[] mybytes3 = new byte[8];
                        Array.Copy(PMCbytes, 0, mybytes1, 0, 8);
                        Array.Copy(PMCbytes, 8, mybytes2, 0, 8);
                        Array.Copy(PMCbytes, 16, mybytes3, 0, 8);

                        strDisplay += "<<pmc data>>" + "\r\n"
                                      + BitConverter.ToString(mybytes1) + "\r\n"
                                      + BitConverter.ToString(mybytes2) + "\r\n"
                                      + BitConverter.ToString(mybytes3) + ";\r\n";

                        if (ret15 == Focas1.EW_OK) { myretstring += "15:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "15:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    /*---------------------210407 PMC read for dashboard--------------------*/

                    /*---------------------210408 read a few running blocks-----------------*/
                    char[] execprog_data = new char[200];

                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdmacro : 888
                    {
                        ushort execprog_length = 200;
                        short execprog_blknum;
                        sw.Restart();
                        Focas1.focas_ret ret16 = (Focas1.focas_ret)Focas1.cnc_rdexecprog(Global.LibHndls[scanmachineno], ref execprog_length, out execprog_blknum, execprog_data);
                        sw.Stop();
                        if (ret16 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret16:" + ret16.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret16 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret16:" + ret16.ToString() + "\r\n";
                        }
                        string strbuf = new string(execprog_data);
                        strDisplay += "<<execprog>>" + "\r\n"
                                      + strbuf.Replace("\n", ";").TrimEnd('\0') + ";\r\n";

                        if (ret16 == Focas1.EW_OK) { myretstring += "16:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "16:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }


                    }

                    /*---------------------210408 read a few running blocks-----------------*/

                    /*---------------------210408 read dynamics positions-------------------*/
                    Focas1.ODBDY2_1 oDBDY2_1 = new Focas1.ODBDY2_1();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdopmsg3
                    {
                        sw.Restart();
                        Focas1.focas_ret ret17 = (Focas1.focas_ret)Focas1.cnc_rddynamic2(Global.LibHndls[scanmachineno], -1, (short)Marshal.SizeOf(oDBDY2_1), oDBDY2_1);
                        sw.Stop();

                        if (ret17 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret17:" + ret17.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret17 > 0)
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret17:" + ret17.ToString() + "\r\n";
                        }

                        strDisplay += "<<dynamic2>>" + "\r\n"
                                                     + "abs:" + oDBDY2_1.pos.absolute[0].ToString() + "/" + oDBDY2_1.pos.absolute[1].ToString() + "/" + oDBDY2_1.pos.absolute[2].ToString() + ";\r\n"
                                                     + "mac:" + oDBDY2_1.pos.machine[0].ToString() + "/" + oDBDY2_1.pos.machine[1].ToString() + "/" + oDBDY2_1.pos.machine[2].ToString() + ";\r\n"
                                                     + "dis:" + oDBDY2_1.pos.distance[0].ToString() + "/" + oDBDY2_1.pos.distance[1].ToString() + "/" + oDBDY2_1.pos.distance[2].ToString() + ";\r\n";

                        if (ret17 == Focas1.EW_OK) { myretstring += "17:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "17:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    /*---------------------210408 read dynamics positions-------------------*/


                    /*---------------------210408 dashboard M value-------------------------*/
                    Focas1.ODBM oDBM_3 = new Focas1.ODBM();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdmacro : 4113 for dashboard M value
                    {
                        string strVal;
                        int intM = 0;

                        sw.Restart();
                        Focas1.focas_ret ret18 = (Focas1.focas_ret)Focas1.cnc_rdmacro(Global.LibHndls[scanmachineno], 4113, 10, oDBM_3); // dashboard M
                        sw.Stop();

                        if (ret18 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret11:" + ret11.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret18:" + ret18.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret18 > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret11:" + ret11.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret18:" + ret18.ToString() + "\r\n";
                        }
                        if (ret18 == Focas1.EW_OK)
                        {
                            strVal = string.Format("{0:d9}", Math.Abs(oDBM_3.mcr_val));
                            if (0 < oDBM_3.dec_val) strVal = strVal.Insert(9 - oDBM_3.dec_val, ".");
                            if (oDBM_3.mcr_val < 0) strVal = "-" + strVal;
                            intM = (int)Convert.ToDouble(strVal);
                        }

                        strDisplay += "<<M>>" //+ "\r\n"
                                      + "M:" + intM.ToString() + ";\r\n";
                        if (ret18 == Focas1.EW_OK) { myretstring += "14:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "18:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    /*---------------------210408 dashboard M value-------------------------*/

                    /*---------------------210408 dashboard S value-------------------------*/
                    Focas1.ODBM oDBM_4 = new Focas1.ODBM();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdmacro : 4119
                    {
                        string strVal;
                        int intS = 0;

                        sw.Restart();
                        Focas1.focas_ret ret19 = (Focas1.focas_ret)Focas1.cnc_rdmacro(Global.LibHndls[scanmachineno], 4119, 10, oDBM_4); // dashboard S
                        sw.Stop();

                        if (ret19 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret11:" + ret11.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret19:" + ret19.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret19 > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret11:" + ret11.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret19:" + ret19.ToString() + "\r\n";
                        }
                        if (ret19 == Focas1.EW_OK)
                        {
                            strVal = string.Format("{0:d9}", Math.Abs(oDBM_4.mcr_val));
                            if (0 < oDBM_4.dec_val) strVal = strVal.Insert(9 - oDBM_4.dec_val, ".");
                            if (oDBM_4.mcr_val < 0) strVal = "-" + strVal;
                            intS = (int)Convert.ToDouble(strVal);
                        }

                        strDisplay += "<<S>>" //+ "\r\n"
                                      + "S:" + intS.ToString() + ";\r\n";
                        if (ret19 == Focas1.EW_OK) { myretstring += "19:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "19:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    /*---------------------210408 dashboard S value-------------------------*/

                    /*---------------------210408 dashboard F value-------------------------*/
                    Focas1.ODBM oDBM_5 = new Focas1.ODBM();
                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdmacro : 4109
                    {
                        string strVal;
                        int intF = 0;

                        sw.Restart();
                        Focas1.focas_ret ret20 = (Focas1.focas_ret)Focas1.cnc_rdmacro(Global.LibHndls[scanmachineno], 4109, 10, oDBM_5); // dashboard F
                        sw.Stop();

                        if (ret20 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret11:" + ret11.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret20:" + ret20.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret20 > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret11:" + ret11.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret20:" + ret20.ToString() + "\r\n";
                        }
                        if (ret20 == Focas1.EW_OK)
                        {
                            strVal = string.Format("{0:d9}", Math.Abs(oDBM_5.mcr_val));
                            if (0 < oDBM_5.dec_val) strVal = strVal.Insert(9 - oDBM_5.dec_val, ".");
                            if (oDBM_5.mcr_val < 0) strVal = "-" + strVal;
                            intF = (int)Convert.ToDouble(strVal);
                        }

                        strDisplay += "<<F>>" //+ "\r\n"
                                      + "F:" + intF.ToString() + ";\r\n";
                        if (ret20 == Focas1.EW_OK) { myretstring += "20:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "20:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    /*---------------------210408 dashboard F value-------------------------*/

                    /*---------------------250709 韓國 D2500 油冷溫度讀取-------------------------*/
                    Focas1.ODBM oilTempMacro = new Focas1.ODBM();

                    if (Global.IsConnected[scanmachineno] == true)
                    {
                        //先讀取 #29999 決定 R 位址
                        Focas1.ODBPM macro29999 = new Focas1.ODBPM();
                        short ret_macro = Focas1.cnc_rdpmacro(Global.LibHndls[scanmachineno], 29999, macro29999);

                        if (ret_macro == Focas1.EW_OK)
                        {
                            double realaddress = macro29999.mcr_val / Math.Pow(10, macro29999.dec_val);
                            ushort dStart = (ushort)realaddress;
                            if  (dStart != 0)
                            {
                                ushort dEnd = (ushort)(dStart + 1);

                                sw.Restart();
                                ushort len = (ushort)((8 * 2) + 2);        // buffer size
                                byte[] buf = new byte[len];

                                Focas1.focas_ret ret887 = (Focas1.focas_ret)Focas1.pmc_rdpmcrng(Global.LibHndls[scanmachineno], 5, 0, (ushort)dStart, dEnd, len, buf);
                                sw.Stop();

                                if (ret887 < 0)
                                {
                                    Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                                    Global.IsConnected[scanmachineno] = false;
                                    strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret887:" + ret887.ToString() + "\r\n";
                                    if (ret0 != 0)
                                    {
                                        strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                                    }
                                }
                                else if (ret887 > 0)
                                {
                                    strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret887:" + ret887.ToString() + "\r\n";
                                }

                                if (ret887 == Focas1.EW_OK)
                                {
                                    ushort dValue = BitConverter.ToUInt16(buf, 8);  // 讀取 Dxxxx 的值（buf[8]）
                                    oilTempMacro.mcr_val = dValue;
                                    oilTempMacro.dec_val = 1;  // 每單位為 0.1°C
                                    Global.OilTempDict[scanmachineno] = oilTempMacro;
                                }

                            }
                            else
                            {
                                oilTempMacro.mcr_val = -1;
                                oilTempMacro.dec_val = 1;
                                Global.OilTempDict[scanmachineno] = oilTempMacro;
                            }
                            
                        }
                        else
                        {
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " failed to read #29999, ret: " + ret_macro.ToString() + "\r\n";
                        }

                        //singletonInOut.OilTempMacro = oilTempMacro;
                    }
                    /*---------------------自定義 D2500 油冷溫度讀取-------------------------*/


                    /*---------------------210408 dashboard spindle load/speed--------------*/
                    Focas1.ODBSPLOAD oDBSPLOAD = new Focas1.ODBSPLOAD();
                    if (Global.IsConnected[scanmachineno] == true)
                    {
                        short data_num = 4;
                        sw.Restart();
                        Focas1.focas_ret ret21 = (Focas1.focas_ret)Focas1.cnc_rdspmeter(Global.LibHndls[scanmachineno], -1, ref data_num, oDBSPLOAD);//S
                        sw.Stop();

                        if (ret21 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret21:" + ret21.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret21 > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret21:" + ret21.ToString() + "\r\n";
                        }

                        strDisplay += "<<rdspmeter>" + "\r\n"
                                                     + "load:" + oDBSPLOAD.spload1.spload.data.ToString() + ";\r\n";

                        if (ret21 == Focas1.EW_OK) { myretstring += "21:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "21:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    /*---------------------210408 dashboard spindle load/speed--------------*/

                    /*---------------------210408 dashboard operation time------------------*/
                    Focas1.IODBTIME iODBTIME_1 = new Focas1.IODBTIME();
                    if (Global.IsConnected[scanmachineno] == true)
                    {
                        sw.Restart();
                        Focas1.focas_ret ret22 = (Focas1.focas_ret)Focas1.cnc_rdtimer(Global.LibHndls[scanmachineno], 1, iODBTIME_1);  //operation time
                        sw.Stop();

                        if (ret22 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret22:" + ret22.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret22 > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret22:" + ret22.ToString() + "\r\n";
                        }

                        strDisplay += "<<rdtimer1>>" + "\r\n"
                                                     + "min:" + iODBTIME_1.minute.ToString() + ";\r\n"
                                                     + "msec:" + iODBTIME_1.msec.ToString() + ";\r\n";


                        if (ret22 == Focas1.EW_OK) { myretstring += "22:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "22:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }

                    /*---------------------210408 dashboard operation time------------------*/

                    /*---------------------210408 dashboard cycle time----------------------*/
                    Focas1.IODBTIME iODBTIME_2 = new Focas1.IODBTIME();
                    if (Global.IsConnected[scanmachineno] == true)
                    {
                        sw.Restart();
                        Focas1.focas_ret ret23 = (Focas1.focas_ret)Focas1.cnc_rdtimer(Global.LibHndls[scanmachineno], 3, iODBTIME_2);  //cycle time
                        sw.Stop();

                        if (ret23 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret23:" + ret23.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret23 > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret23:" + ret23.ToString() + "\r\n";
                        }

                        strDisplay += "<<rdtimer2>>" + "\r\n"
                                                     + "min:" + iODBTIME_2.minute.ToString() + ";\r\n"
                                                     + "msec:" + iODBTIME_2.msec.ToString() + ";\r\n";

                        if (ret23 == Focas1.EW_OK) { myretstring += "23:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "23:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    /*---------------------210408 dashboard cycle time----------------------*/

                    /*---------------------211208 dashboard operation/cycle time revised----*/
                    int[] par6750 = new int[9];
                    if (Global.IsConnected[scanmachineno] == true)
                    {
                        short s_number = 6750;
                        short e_number = 6758;
                        short length = 72;
                        byte[] bytes = new byte[length];

                        sw.Restart();
                        Focas1.focas_ret ret26 = (Focas1.focas_ret)Focas1.cnc_rdparar(Global.LibHndls[scanmachineno], ref s_number, 0, ref e_number, ref length, bytes);
                        sw.Stop();

                        if (ret26 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret26:" + ret26.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret26 > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret26:" + ret26.ToString() + "\r\n";
                        }
                        if (ret26 == Focas1.EW_OK)
                        {
                            for (int i = 0; i < 9; i++)
                            {
                                byte[] newbytes = new byte[] { bytes[4 + i * 8], bytes[5 + i * 8], bytes[6 + i * 8], bytes[7 + i * 8] };
                                par6750[i] = (int)BitConverter.ToUInt32(newbytes, 0);
                            }

                        }
                        strDisplay += "<<rdparar>>" + "\r\n"
                                                     + "par6750:" + par6750[0].ToString() + "/" + par6750[1].ToString() + "/" + par6750[2].ToString() + "/" + par6750[3].ToString() + "/" + ";\r\n"
                                                     + par6750[4].ToString() + "/" + par6750[5].ToString() + "/" + par6750[6].ToString() + "/" + par6750[7].ToString() + "/" + par6750[8].ToString() + ";\r\n";

                        if (ret26 == Focas1.EW_OK) { myretstring += "26:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "26:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }


                    }
                    /*---------------------211208 dashboard operation/cycle time revised----*/

                    /*---------------------210408 dashboard servo load----------------------*/
                    Focas1.ODBSVLOAD oDBSVLOAD = new Focas1.ODBSVLOAD();
                    if (Global.IsConnected[scanmachineno] == true)
                    {
                        short data_num = 8;
                        sw.Restart();
                        Focas1.focas_ret ret24 = (Focas1.focas_ret)Focas1.cnc_rdsvmeter(Global.LibHndls[scanmachineno], ref data_num, oDBSVLOAD);//ser load
                        sw.Stop();

                        if (ret24 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret24:" + ret24.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret24 > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret24:" + ret24.ToString() + "\r\n";
                        }

                        string strVal = string.Format("{0}:{1}", (char)oDBSVLOAD.svload1.name, oDBSVLOAD.svload1.data);
                        strDisplay += "<<svmeter>>" + "\r\n";
                        if (oDBSVLOAD.svload1.name == 0) strDisplay += string.Format("{0}:{1}", "?", oDBSVLOAD.svload1.data) + "/";
                        else strDisplay += string.Format("{0}:{1}", (char)oDBSVLOAD.svload1.name, oDBSVLOAD.svload1.data) + "/";
                        if (oDBSVLOAD.svload2.name == 0) strDisplay += string.Format("{0}:{1}", "?", oDBSVLOAD.svload2.data) + "/";
                        else strDisplay += string.Format("{0}:{1}", (char)oDBSVLOAD.svload2.name, oDBSVLOAD.svload2.data) + "/";
                        if (oDBSVLOAD.svload3.name == 0) strDisplay += string.Format("{0}:{1}", "?", oDBSVLOAD.svload3.data) + "/";
                        else strDisplay += string.Format("{0}:{1}", (char)oDBSVLOAD.svload3.name, oDBSVLOAD.svload3.data) + "/";
                        if (oDBSVLOAD.svload4.name == 0) strDisplay += string.Format("{0}:{1}", "?", oDBSVLOAD.svload4.data) + "/";
                        else strDisplay += string.Format("{0}:{1}", (char)oDBSVLOAD.svload4.name, oDBSVLOAD.svload4.data) + "/";
                        if (oDBSVLOAD.svload5.name == 0) strDisplay += string.Format("{0}:{1}", "?", oDBSVLOAD.svload5.data) + ";\r\n";
                        else strDisplay += string.Format("{0}:{1}", (char)oDBSVLOAD.svload5.name, oDBSVLOAD.svload5.data) + ";\r\n";


                        if (ret24 == Focas1.EW_OK) { myretstring += "24:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "24:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    //                MEM = 之前讀主程式名稱那個
                    //N 留著
                    //其他刪掉
                    /*---------------------210408 dashboard servo load----------------------*/

                    /*---------------------210819 PMC Y read for dashboard------------------*/
                    //Focas1.IODBPMC iODBPMC_1 = new Focas1.IODBPMC();  //IODBPMC0 byte , 1 short, 2 int, 4 float, 5 double

                    byte[] PMCbytesY = new byte[9]; // 8 + 21 - 21 + 1 = 9 

                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdpmcrng : 21 --> Y21.5 is what we need
                    {
                        sw.Restart();
                        //Focas1.IODBPMC0 iODBPMC0 = new Focas1.IODBPMC0();
                        //Focas1.focas_ret ret15 = (Focas1.focas_ret)Focas1.pmc_rdpmcrng(Global.cncHandle[scanmachineno], 5, 0, 1911, 1926, 24, iODBPMC0);
                        Focas1.focas_ret ret25 = (Focas1.focas_ret)Focas1.pmc_rdpmcrng(Global.LibHndls[scanmachineno], 2, 0, 21, 21, 9, PMCbytesY);
                        sw.Stop();
                        if (ret25 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret9:" + ret9.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret25:" + ret25.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (ret25 > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret9:" + ret9.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret25:" + ret25.ToString() + "\r\n";
                        }

                        //byte[] mybytes1 = new byte[8];
                        //byte[] mybytes2 = new byte[8];
                        //byte[] mybytes3 = new byte[8];
                        //Array.Copy(PMCbytes, 0, mybytes1, 0, 8);
                        //Array.Copy(PMCbytes, 8, mybytes2, 0, 8);
                        //Array.Copy(PMCbytes, 16, mybytes3, 0, 8);

                        //strDisplay += "<<pmc data>>" + "\r\n"
                        //              + BitConverter.ToString(mybytes1) + "\r\n"
                        //              + BitConverter.ToString(mybytes2) + "\r\n"
                        //              + BitConverter.ToString(mybytes3) + ";\r\n";
                        strDisplay += "<<pmc dataY>>" + "\r\n"
                                      + BitConverter.ToString(PMCbytesY) + "\r\n";

                        if (ret25 == Focas1.EW_OK) { myretstring += "25:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "25:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                        //var bits = new BitArray(PMCbytes);
                        //if (bits[0]==true)
                        //{
                        //    int xx = 0;
                        //}
                    }
                    /*---------------------210407 PMC Y read for dashboard------------------*/

                    if (Global.IsConnected[scanmachineno] == true)
                    {
                        if (boolConnectionKeyLatch == true)

                        //sw.Restart();
                        //Focas1.focas_ret ret13 = (Focas1.focas_ret)Focas1.cnc_rdopmsg3(Global.cncHandle[scanmachineno], -1, ref temp, oPMSG3);
                        //sw.Stop();

                        //if (ret13 < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            //strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret13:" + ret13.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        //else if (ret13 > 0)
                        //{
                        //    //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret13:" + ret13.ToString(), "Title here", MessageBoxButtons.OKCancel);
                        //    strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret13:" + ret13.ToString() + "\r\n";
                        //}

                        //strDisplay += "<<opmsg>>" + "\r\n"
                        //                             + "data:" + oPMSG3.msg1.data.ToString() + ";\r\n"
                        //                             + "datano:" + oPMSG3.msg1.datano.ToString() + ";\r\n"
                        //                             + "type:" + oPMSG3.msg1.type.ToString() + ";\r\n";
                        //if (ret13 == Focas1.EW_OK) { myretstring += "13:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        //else { myretstring += "13:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                    }
                    //CycleStart 
                    byte[] startBytes = new byte[9]; // 8 + 1926 - 1911 + 1 = 24 

                    if (Global.IsConnected[scanmachineno] == true)  //cnc_rdmacro : 888
                    {
                        sw.Restart();
                        //Focas1.IODBPMC0 iODBPMC0 = new Focas1.IODBPMC0();
                        //Focas1.focas_ret ret15 = (Focas1.focas_ret)Focas1.pmc_rdpmcrng(Global.cncHandle[scanmachineno], 5, 0, 1911, 1926, 24, iODBPMC0);
                        Focas1.focas_ret startRet = (Focas1.focas_ret)Focas1.pmc_rdpmcrng(Global.LibHndls[scanmachineno], 1, 0, 0, 0, 9, startBytes);
                        sw.Stop();
                        if (startRet < 0)
                        {
                            Focas1.focas_ret ret0 = (Focas1.focas_ret)Focas1.cnc_freelibhndl(Global.LibHndls[scanmachineno]);
                            Global.IsConnected[scanmachineno] = false;
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret9:" + ret9.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret15:" + startRet.ToString() + "\r\n";
                            if (ret0 != 0)
                            {
                                //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret0:" + ret0.ToString(), "Title here", MessageBoxButtons.OKCancel);
                                strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret0:" + ret0.ToString() + "\r\n";
                            }
                        }
                        else if (startRet > 0)
                        {
                            //MessageBox.Show("M."+(scanmachineno+1).ToString()+" ret9:" + ret9.ToString(), "Title here", MessageBoxButtons.OKCancel);
                            strConnectionError += "M." + (scanmachineno + 1).ToString() + " ret15:" + startRet.ToString() + "\r\n";
                        }

                        if (startRet == Focas1.EW_OK) { myretstring += "15:1:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }
                        else { myretstring += "15:0:" + sw.ElapsedMilliseconds.ToString() + "\r\n"; }

                    }
                    if (Global.IsConnected[scanmachineno] == false)
                    {
                        if (boolConnectionKeyLatch == true)
                            Thread.Sleep(500);
                    }

                    sw_total.Stop();
                    myretstring += "(totaltime)\r\n" + sw_total.ElapsedMilliseconds.ToString() + "\r\n";


                    string test = strDisplay + myretstring;
                    int x = 0;
                    lock (lock1)//220222
                    {
                        singletonInOut.IsConnected = Global.IsConnected[scanmachineno];
                        singletonInOut.StatusInfo = oDBST;
                        singletonInOut.AlarmMsgs = oDBALMMSG2;
                        singletonInOut.hisno = myhisno;
                        singletonInOut.AlarmData = oDBAHIS5;
                        singletonInOut.Parameter = iODBPSD_1_1;
                        singletonInOut.Parameter2 = iODBPSD_1_2;
                        singletonInOut.Parameter3 = iODBPSD_1_3;
                        singletonInOut.CustomMacroVar = oDBM;
                        singletonInOut.CustomMacroVar2 = oDBM_2;
                        singletonInOut.CustomMacroVar3 = oDBM_3;
                        singletonInOut.CustomMacroVar4 = oDBM_4;
                        singletonInOut.CustomMacroVar5 = oDBM_5;
                        singletonInOut.prog_no = prog_no;
                        singletonInOut.blk_no = blk_no;
                        singletonInOut.OperatorMsg = oPMSG3;
                        singletonInOut.PMCbytes = PMCbytes;
                        singletonInOut.execprog_data = execprog_data;
                        singletonInOut.VariousData = oDBDY2_1;
                        singletonInOut.SpindleData = oDBSPLOAD;
                        singletonInOut.TimerData = iODBTIME_1;
                        singletonInOut.TimerData2 = iODBTIME_2;
                        singletonInOut.par6750 = par6750;
                        singletonInOut.ServoLoad = oDBSVLOAD;
                        singletonInOut.PMCbytesY = PMCbytesY;
                        singletonInOut.cycleStart = startBytes;
                        singletonInOut.teststring = "M." + (scanmachineno + 1).ToString() + "\r\n" + test;
                        singletonInOut.strConnectionError = strConnectionError;
                        singletonMach1.singletonInOutQ.Enqueue(singletonInOut);
                        singletonMach1.singletonInOut.teststring = test;
                    }
                    Thread.Sleep(200); //Porter 211007
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                Task.Factory.StartNew(() =>
                {
                    MessageBox.Show("ScanMachine" + " Error.\r\n" + "Message : " + ex.Message);
                });
            }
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
            string strm1, str0, str1, str2, str3, str100, str101;

            stringDisplayDic.TryGetValue("_page2_string7", out strm1);
            stringDisplayDic.TryGetValue("_page2_string8", out str0);
            stringDisplayDic.TryGetValue("_page2_string9", out str1);
            stringDisplayDic.TryGetValue("_page2_string10", out str2);
            stringDisplayDic.TryGetValue("_page2_string11", out str3);
            stringDisplayDic.TryGetValue("_page2_string12", out str100);
            stringDisplayDic.TryGetValue("_page2_string13", out str101);

            if (e.CellElement.ColumnInfo.Name == "State text")
            {
                string mystring = Convert.ToString(e.CellElement.Value);

                //switch (mystring)
                //{

                //    //case "Offline": //-1
                //    //    e.CellElement.BackColor = Color.Gray;
                //    //    break;
                //    //case "Idle":  //0
                //    //    e.CellElement.BackColor = Color.LightYellow;
                //    //    break;
                //    //case "Running": //1
                //    //    e.CellElement.BackColor = Color.Green;
                //    //    break;
                //    //case "Standby": //2
                //    //    e.CellElement.BackColor = Color.Yellow;
                //    //    break;
                //    //case "Warning": //3
                //    //    e.CellElement.BackColor = Color.Red;
                //    //    break;
                //    //case "Active": //101
                //    //    e.CellElement.BackColor = Color.SlateGray;
                //    //    break;
                //    //case "Deactive": //100
                //    //    e.CellElement.BackColor = Color.DarkGray;
                //    //    break;
                //    case "離線中": //-1
                //        e.CellElement.BackColor = Color.Gray;
                //        break;
                //    case "閒置中":  //0
                //        e.CellElement.BackColor = Color.LightYellow;
                //        break;
                //    case "運轉中": //1
                //        e.CellElement.BackColor = Color.Green;
                //        break;
                //    case "準備中": //2
                //        e.CellElement.BackColor = Color.Yellow;
                //        break;
                //    case "異警中": //3
                //        e.CellElement.BackColor = Color.Red;
                //        break;
                //    case "軟體開啟": //101
                //        e.CellElement.BackColor = Color.SlateGray;
                //        break;
                //    case "軟體結束": //100
                //        e.CellElement.BackColor = Color.DarkGray;
                //        break;
                //    default:
                //        break;
                //}
                if (mystring == strm1) e.CellElement.BackColor = Color.Gray;
                else if (mystring == str0) e.CellElement.BackColor = Color.LightYellow;
                else if (mystring == str1) e.CellElement.BackColor = Color.Green;
                else if (mystring == str2) e.CellElement.BackColor = Color.Yellow;
                else if (mystring == str3) e.CellElement.BackColor = Color.Red;
                else if (mystring == str100) e.CellElement.BackColor = Color.DarkGray;
                else if (mystring == str101) e.CellElement.BackColor = Color.SlateGray;

            }
            else
            {
                e.CellElement.ResetValue(LightVisualElement.DrawFillProperty, ValueResetFlags.Local);
                e.CellElement.ResetValue(LightVisualElement.GradientStyleProperty, ValueResetFlags.Local);
                e.CellElement.ResetValue(VisualElement.BackColorProperty, ValueResetFlags.Local);
                e.CellElement.ResetValue(LightVisualElement.BorderBoxStyleProperty, ValueResetFlags.Local);
            }
        }

        private void radGroupBox19_Click(object sender, EventArgs e)
        {

        }

        private void radGridView6_CellFormatting(object sender, CellFormattingEventArgs e)
        {
            e.CellElement.ForeColor = Color.Red;
        }

        private void radGridView7_CellFormatting(object sender, CellFormattingEventArgs e)
        {
            e.CellElement.ForeColor = Color.Yellow;
        }

        private void radRadioButton18_ToggleStateChanged(object sender, StateChangedEventArgs args)
        {

        }

        private void numericUpDown1_ValueChanged(object sender, EventArgs e)
        {

        }

        /// <summary>
        /// 更新狀態監視的機台名稱及其他功能的下拉式選單選項
        /// </summary>
        void SetMachineNamesRelatedItems()
        {
            // 狀態監視的機台名稱
            machines.Select((item, index) => new { machine = item, id = index })
                    .ToList()
                    .ForEach(pair => pair.machine.Name = dataGridView_settingMachine.Rows[pair.id].Cells[1].Value.ToString());

            // 表單初始化時已經設定了dataBinding所以只要更新dataSource就好了
            // 異警履歷、統計下拉式選單
            // 有ip的machine no
            _machineNamesByNum.Clear();
            Global.IPs.Select((item, index) => new { ip = item, index })
                        .Where(pair => !string.IsNullOrEmpty(pair.ip))
                        .Select(pair => pair.index)
                        .ToList()
                        .ForEach(i => _machineNamesByNum.Add(new KeyValuePair<int, string>(i + 1, machines[i].Name)));

            if (_machineNamesByNum.Count() == 0)
            {
                _machineNamesByNum.Add(new KeyValuePair<int, string>(0, "N/A"));
            }
            dropDownList_almHistory.SelectedIndex = 0;
            checkedDropDownList_almHistory.Items[0].Checked = true;
            dropDownList_util.SelectedIndex = 0;
            checkedDropDownList_util.Items[0].Checked = true;
            dropDownList_perf.SelectedIndex = 0;
            checkedDropDownList_perf.Items[0].Checked = true;
        }

        private void button_settingMachine_Click(object sender, EventArgs e)
        {
            int updatedItemCount = machineTableAdapter.Update(kafoDataSet.Machine);
            if (updatedItemCount > 0)
            {
                SetMachineNamesRelatedItems();
            }
        }

        private void bindingSource1_CurrentChanged(object sender, EventArgs e)
        {

        }
        private void button_setting_Staff_Click(object sender, EventArgs e)
        {
            try
            {
                // 更新 DataGridView 的資料到資料庫
                staffTableAdapter1.Update(kafoDataSet.Staff);

                // 清空並重新建立 _staffsById 字典
                UpdateStaffDictionary();

                // 如果選中 radioButton_perfOperator，更新介面元素
                if (radioButton_perfOperator.IsChecked)
                {
                    UpdatePerformanceDropdowns();
                }
            }
            catch (DBConcurrencyException)
            {
                ShowDialog("dataBaseBusy"); // 資料庫忙碌時顯示錯誤
            }
            catch (Exception ex)
            {
                // 捕捉其他潛在例外，便於偵錯
                MessageBox.Show($"發生錯誤：{ex.Message}");
            }
        }

        // 更新 _staffsById 字典的方法
        private void UpdateStaffDictionary()
        {
            try
            {
                _staffsById.Clear(); // 清空字典

                foreach (DataGridViewRow row in dataGridView_settingStaff.Rows)
                {
                    if (row.Cells[0]?.Value != null && row.Cells[1]?.Value != null) // 安全檢查
                    {
                        int staffId = Convert.ToInt32(row.Cells[0].Value);
                        string staffName = row.Cells[1].Value.ToString();
                        _staffsById.Add(staffId, staffName); // 添加到字典
                    }
                }
            }
            catch (ArgumentException ex)
            {
                // 當字典中有重複的鍵值時拋出
                MessageBox.Show($"員工資料中發現重複的 ID：{ex.Message}");
            }
            catch (Exception ex)
            {
                // 捕捉其他例外
                MessageBox.Show($"更新員工資料時發生錯誤：{ex.Message}");
            }
        }

        // 更新下拉選單的方法
        private void UpdatePerformanceDropdowns()
        {
            try
            {
                // 更新 dropDownList_perf
                dropDownList_perf.Items.Clear();
                foreach (var staffName in _staffsById.Values)
                {
                    dropDownList_perf.Items.Add(staffName);
                }
                if (dropDownList_perf.Items.Count > 0)
                {
                    dropDownList_perf.SelectedIndex = 0; // 預設選擇第一項
                }

                // 更新 checkedDropDownList_perf
                checkedDropDownList_perf.Items.Clear();
                foreach (var staffName in _staffsById.Values)
                {
                    checkedDropDownList_perf.Items.Add(staffName);
                }
                if (checkedDropDownList_perf.Items.Count > 0)
                {
                    checkedDropDownList_perf.Items[0].Checked = true; // 預設勾選第一項
                }
            }
            catch (Exception ex)
            {
                // 捕捉更新介面元素時的例外
                MessageBox.Show($"更新時發生錯誤：{ex.Message}");
            }
        }


        string selectedPath = "home";


        private void radPageViewPage5_Paint(object sender, PaintEventArgs e)
        {
            //this.ActiveControl = textBox_pc;


        }



        void FillFilesandDirs(TreeNode mytreeNode)
        {
            try
            {
                GetSubfolders_PC(mytreeNode);
            }
            catch (Exception)
            {

                return;
            }
        }

        void setCurrentPath(string strPath)
        {
            selectedPath = strPath;

            if (String.Compare(strPath, "home") == 0)
            {
                textBox_pc.Text = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            }
            else
            {
                DirectoryInfo directoryInfo = new DirectoryInfo(strPath);
                if (directoryInfo.Exists)
                {
                    textBox_pc.Text = strPath;
                }
                else
                {
                    textBox_pc.Text = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                }
            }

        }
        /// <summary>
        /// 取得傳入節點所代表的資料夾的子資料夾
        /// </summary>
        /// <param name="parentNode"></param>
        void GetSubfolders_PC(TreeNode parentNode)
        {
            TreeNode myCPU;
            if (string.Equals(parentNode.Text, Desktop))
            {
                myCPU = parentNode.FirstNode;
                parentNode.Nodes.Clear();
                parentNode.Nodes.Add(myCPU);
            }
            else
            {
                parentNode.Nodes.Clear();
            }
            TreeNode node;
            if (string.Equals(parentNode.Text, MyComputer))
            {
                string[] drives = Environment.GetLogicalDrives();
                foreach (string drive in drives)
                {
                    node = new TreeNode
                    {
                        Tag = drive,
                        Text = drive
                        /*todo: 資料夾圖示*/
                    };
                    try
                    {
                        GetSubfolders_PC(node);
                        parentNode.Nodes.Add(node);
                    }
                    catch { }
                }
            }
            else
            {
                string[] directories = Directory.GetDirectories(parentNode.Tag.ToString());
                if (directories.Length > 0)
                {
                    Array.Sort(directories);
                    foreach (string dir in directories)
                    {
                        node = new TreeNode
                        {
                            Tag = dir,
                            Text = dir.Split('\\').Last(),
                            ImageIndex = 0
                        };
                        var a = Path.GetFileName(dir);
                        parentNode.Nodes.Add(node);
                    }
                }
            }
        }

        /// <summary>
        /// 傳入一個節點的子節點集合，取得子節點集合所代表的所有資料夾底下的資料夾。
        /// 如果在取得底下資料夾時出現例外(通常是路徑不存在)，會直接將該節點移除。
        /// </summary>
        /// <param name="nodes"></param>
        void GetSubfolders_PC(TreeNodeCollection nodes)
        {
            List<TreeNode> exceptionOccurredNodes = new List<TreeNode>();
            foreach (TreeNode node in nodes)
            {
                try
                {
                    GetSubfolders_PC(node);
                }
                catch
                {
                    exceptionOccurredNodes.Add(node);
                }
            }
            foreach (TreeNode node in exceptionOccurredNodes)
            {
                nodes.Remove(node);
            }
        }

        void ExplorerTreeNode(TreeNode parentNode)
        {
            string[] drives = Environment.GetLogicalDrives();
            string dir2;
            TreeNode nodeDrive;

            Cursor.Current = Cursors.WaitCursor;

            try
            {
                if (string.Equals(parentNode.Text, Desktop) && parentNode.FirstNode == null)
                {
                    parentNode.Nodes.Add(new TreeNode
                    {
                        Tag = MyComputer,
                        Text = MyComputer
                    });
                }

                if (parentNode.Nodes.Count < 2)
                {
                    FillFilesandDirs(parentNode);
                }
                // get dirs one more level deep in current dir so user can see there is
                // more dirs underneath current dir
                foreach (TreeNode node in parentNode.Nodes)
                {
                    if (string.Equals(parentNode.Text, Desktop))
                    {
                        TreeNode nodemyC = node;

                        if (string.Equals(node.Text, MyComputer) && node.GetNodeCount(true) < 2)
                        {
                            if (nodemyC.FirstNode != null)
                            {
                                nodemyC.FirstNode.Remove();
                            }

                            foreach (string drive in drives)
                            {
                                nodeDrive = new TreeNode();
                                nodeDrive.Tag = drive;
                                nodeDrive.Text = drive;

                                switch (Win32.GetDriveType(drive))
                                {
                                    case 2:
                                        nodeDrive.ImageIndex = 17;
                                        nodeDrive.SelectedImageIndex = 17;
                                        break;
                                    case 3:
                                        nodeDrive.ImageIndex = 0;
                                        nodeDrive.SelectedImageIndex = 0;
                                        break;
                                    case 4:
                                        nodeDrive.ImageIndex = 8;
                                        nodeDrive.SelectedImageIndex = 8;
                                        break;
                                    case 5:
                                        nodeDrive.ImageIndex = 7;
                                        nodeDrive.SelectedImageIndex = 7;
                                        break;
                                    default:
                                        nodeDrive.ImageIndex = 0;
                                        nodeDrive.SelectedImageIndex = 0;
                                        break;
                                }

                                nodemyC.Nodes.Add(nodeDrive);
                                try
                                {
                                    if (Directory.Exists(drive))
                                    {
                                        foreach (string dir in Directory.GetDirectories(drive))
                                        {
                                            dir2 = dir;
                                            TreeNode nodetemp = new TreeNode();
                                            nodetemp.Tag = dir;
                                            nodetemp.Text = dir.Substring(dir.LastIndexOf(@"\") + 1);
                                            nodetemp.ImageIndex = 0;
                                            nodeDrive.Nodes.Add(nodetemp);
                                        }
                                    }
                                }
                                catch (Exception)
                                {
                                }
                            }
                        }
                        else
                        {
                            FillFilesandDirs(node);
                        }
                    }
                    else
                    {
                        FillFilesandDirs(node);
                    }
                }
            }
            catch
            {
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }

        /// <summary>
        /// 載入PC端選擇的資料夾下的子資料夾和檔案。
        /// </summary>
        public void LoadData_PC()
        {
            try
            {
                listView_pc.Items.Clear();
                //listView1.Items.Add("Go Up One Level");
                //ListViewItem newGoUpItem = listView1.Items.Add("Go Up One Level");
                //newGoUpItem.ImageIndex = 24;

                //currentDirectory = currentDirectoryValue;
                DirectoryInfo newCurrentDirectory;
                DirectoryInfo[] directoryArray;
                FileInfo[] fileArray;
                try
                {
                    newCurrentDirectory = new DirectoryInfo(textBox_pc.Text);
                    directoryArray = newCurrentDirectory.GetDirectories();
                    fileArray = newCurrentDirectory.GetFiles();
                }
                catch (Exception ex)
                {
                    return;
                }
                foreach (DirectoryInfo dir in directoryArray)
                {
                    ListViewItem newDirectoryItem = listView_pc.Items.Add(dir.Name);
                    newDirectoryItem.Tag = "dir"; //Porter
                    newDirectoryItem.ImageIndex = 0;
                }
                foreach (FileInfo file in fileArray)
                {
                    ListViewItem newFileItem = listView_pc.Items.Add(file.Name);
                    newFileItem.Tag = "file"; //Porter
                    if (file.Name.IndexOf(".") > -1)
                    {
                        newFileItem.ImageIndex = 2;
                    }
                    else
                    {
                        newFileItem.ImageIndex = 1;
                    }

                }
                GC.Collect();
            }
            catch (UnauthorizedAccessException)
            {
                MessageBox.Show("Warning: Some files may not be visible due to permission setting", "Attention", 0, MessageBoxIcon.Warning);
            }
        }

        private void treeView_pc_AfterExpand(object sender, TreeViewEventArgs e)
        {
            GetSubfolders_PC(e.Node.Nodes);
        }

        private void treeView_pc_AfterSelect(object sender, TreeViewEventArgs e)
        {
            if (!string.Equals(e.Node.Text, MyComputer))
            {
                textBox_pc.Text = e.Node.Tag.ToString();
            }
        }

        private void textBox19_TextChanged(object sender, EventArgs e)
        {
            LoadData_PC();
        }

        /// <summary>
        /// 載入NC端選擇的資料夾下的子資料夾和檔案。
        /// </summary>
        public void LoadData_NC()
        {
            string path = textBox_nc.Text;
            FocasGeneral.AutoGetFreeLibHndlModel(treeView_nc.Tag.ToString(), (ushort libHndl) =>
            {
                listView_nc.Tag = libHndl;/* todo: 放這個libHndl好像不太對 */
                listView_nc.Items.Clear();
                char[] dir = new char[212];

                path.ToCharArray().CopyTo(dir, 0);
                Focas1.ODBPDFNFIL oDBPDFNFIL = new Focas1.ODBPDFNFIL();
                Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_rdpdf_subdirn(libHndl, dir, oDBPDFNFIL);

                if (ret != Focas1.EW_OK)
                {
                    /* todo: 丟例外或顯示訊息? */
                    return;
                }
                SynchronizationContext main = SynchronizationContext.Current;
                ListViewItem item;
                Task.Run(() =>
                {
                    FocasGeneral.AutoGetFreeLibHndlModel(treeView_nc.Tag.ToString(), (ushort hndl) =>
                    {
                        for (short i = 0; i < oDBPDFNFIL.dir_num + oDBPDFNFIL.file_num; i++)
                        {
                            Focas1.IDBPDFADIR input = new Focas1.IDBPDFADIR
                            {
                                path = path,
                                size_kind = 0,
                                type = 0,
                                req_num = i // (short)i;
                            };
                            Focas1.ODBPDFADIR output = new Focas1.ODBPDFADIR();
                            short num_prog = 1;
                            ret = (Focas1.focas_ret)Focas1.cnc_rdpdf_alldir(hndl, ref num_prog, input, output);
                            if (ret == Focas1.EW_OK)
                            {
                                main.Send(o =>
                                {
                                    item = listView_nc.Items.Add(output.d_f);
                                    item.Tag = libHndl.ToString();/* todo: 放這個libHndl好像不太對 */
                                    item.ImageIndex = output.data_kind;
                                    if (output.d_f.IndexOf(".") > -1)
                                    { item.ImageIndex = 2; }
                                }, null);
                            }
                        }
                    });
                });
                GC.Collect();
            });
        }

        void GetSubfolders_NC(string path, MyTreeNode parentNode, SynchronizationContext main)
        {
            FocasGeneral.AutoGetFreeLibHndlModel(parentNode.IP, (ushort libHndl) =>
            {
                char[] dirName = new char[212];
                try
                {
                    path.ToCharArray().CopyTo(dirName, 0);
                    Focas1.ODBPDFNFIL oDBPDFNFIL = new Focas1.ODBPDFNFIL();
                    // 讀取子資料夾數量
                    Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_rdpdf_subdirn(libHndl, dirName, oDBPDFNFIL);
                    if (ret != Focas1.EW_OK || oDBPDFNFIL.dir_num == 0)
                        return;

                    short num_dir = 1;
                    string subfolder;
                    MyTreeNode node;
                    for (short i = 0; i < oDBPDFNFIL.dir_num; i++)
                    {
                        Focas1.IDBPDFSDIR input = new Focas1.IDBPDFSDIR
                        {
                            path = path,
                            req_num = i
                        };
                        Focas1.ODBPDFSDIR output = new Focas1.ODBPDFSDIR();
                        ret = (Focas1.focas_ret)Focas1.cnc_rdpdf_subdir(libHndl, ref num_dir, input, output);
                        if (ret == Focas1.EW_OK)
                        {
                            subfolder = output.d_f;
                            node = new MyTreeNode(parentNode)
                            {
                                Text = subfolder
                            };
                            main.Send(obj => parentNode.Nodes.Add(node), null);
                            GetSubfolders_NC(path + subfolder + "/", node, main);
                        }
                    }
                }
                catch (Exception ex)
                {
                    string Msg = ex.Message;
                }
            });
        }

        void CNCtoPCfile(ushort cncHandle, string CNCpathfilename, string PCpathfilename)
        {

            const short BUFSIZE = 1280;
            char[] buf = new char[BUFSIZE + 1];

            int len;
            try
            {
                //textBox18.Clear();
                //ret = Focas1.cnc_upstart3(cncHandle, 0, prgnum, prgnum);
                //Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_upstart3(cncHandle, 0, filenumber, filenumber);
                //Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_upstart4(cncHandle, 0, "//CNC_MEM/USER/PATH1/O1234");
                Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_upstart4(cncHandle, 0, CNCpathfilename);
                if (ret != Focas1.EW_OK)
                    return;
                // C: \Users\porte\Downloads

                FileInfo fileInfo = new FileInfo(PCpathfilename);
                using (StreamWriter streamWriter = fileInfo.CreateText())
                {
                    do
                    {
                        len = BUFSIZE;
                        //ret = (Focas1.focas_ret)Focas1.cnc_upload3(cncHandle, ref len, buf);
                        ret = (Focas1.focas_ret)Focas1.cnc_upload4(cncHandle, ref len, buf);
                        if (ret == Focas1.focas_ret.EW_BUFFER)  // ?? why this always happened at first time 
                        {
                            //string strbuf = new string(buf);
                            //streamWriter.Write(strbuf.TrimEnd('\0')); // ?? will "\0" appeared in NC prg 
                            //streamWriter.Flush();
                            continue;
                        }
                        if (ret == Focas1.EW_OK)
                        {
                            buf[len] = '\0';
                            string strbuf = new string(buf);
                            streamWriter.Write(strbuf.TrimEnd('\0'));
                            streamWriter.Flush();
                            Console.Write(buf, 0, len);
                        }
                        if (buf[len - 1] == '%')
                        {
                            break;
                        }
                    } while ((ret == Focas1.EW_OK) || (ret == Focas1.focas_ret.EW_BUFFER));
                    ret = (Focas1.focas_ret)Focas1.cnc_upend4(cncHandle);
                    //ret = (Focas1.focas_ret)Focas1.cnc_upend3(cncHandle);

                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }

        }



        //void CNCdeletefile(ushort cncHandle, string CNCpathfilename)
        //{
        //    Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_delete(cncHandle, 1000);
        //    int x = 0;
        //}

        string CNCdeletefile(ushort cncHandle, string filepath)
        {
            string result = "";
            int startPos = 0;

            char[] path = new char[1280];
            int len;

            string filename = filepath.Substring(filepath.LastIndexOf("/") + 1, filepath.Length - filepath.LastIndexOf("/") - 1);

            if (filename.IndexOf("O") > -1)
            {
                len = filepath.Length; // ?? if len > 1280
                filepath.CopyTo(startPos, path, 0, len);
            }
            else
            {
                filepath = filepath + "/";
                len = filepath.Length; // ?? if len > 1280
                filepath.CopyTo(startPos, path, 0, len);

                char[] dirname = new char[212];
                filepath.ToCharArray().CopyTo(dirname, 0);
                Focas1.ODBPDFNFIL oDBPDFNFIL = new Focas1.ODBPDFNFIL();
                Focas1.focas_ret ret1 = (Focas1.focas_ret)Focas1.cnc_rdpdf_subdirn(cncHandle, dirname, oDBPDFNFIL);
                if (ret1 != Focas1.EW_OK)
                {
                    return "";
                }
                for (short i = 0; i < oDBPDFNFIL.dir_num + oDBPDFNFIL.file_num; i++)
                {
                    Focas1.IDBPDFADIR iDBPDFADIR = new Focas1.IDBPDFADIR();
                    Focas1.ODBPDFADIR oDBPDFADIR = new Focas1.ODBPDFADIR();
                    short num_prog = 1;
                    iDBPDFADIR.path = filepath;
                    int pathLength = filepath.Length;
                    iDBPDFADIR.size_kind = 0;
                    iDBPDFADIR.type = 0;
                    iDBPDFADIR.req_num = 0;// (short)i;

                    Focas1.focas_ret ret4 = (Focas1.focas_ret)Focas1.cnc_rdpdf_alldir(cncHandle, ref num_prog, iDBPDFADIR, oDBPDFADIR);

                    if (ret4 == Focas1.EW_OK)
                    {
                        if (oDBPDFADIR.data_kind == 0) //folder
                        {

                            string subfolderName = oDBPDFADIR.d_f;
                            CNCdeletefile(cncHandle, filepath + subfolderName);


                        }
                        else if (oDBPDFADIR.data_kind == 1) //file
                        {
                            string subfolderName = oDBPDFADIR.d_f;
                            CNCdeletefile(cncHandle, filepath + subfolderName);
                        }
                    }
                }
            }

            Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_pdf_del(cncHandle, filepath.ToCharArray());


            if (ret != Focas1.EW_OK)
            {
                switch (ret.ToString())
                {
                    case "EW_DATA":
                        Focas1.ODBERR oDBERR = new Focas1.ODBERR();
                        Focas1.cnc_getdtailerr(cncHandle, oDBERR);
                        switch (oDBERR.err_no)
                        {
                            case 1:
                                //result = string.Format("PROGRAM {0} 文件/文件夾格式錯誤。", filepath);
                                result = "文件/文件夾格式錯誤。";
                                //MessageBox.Show(string.Format( filepath));
                                break;
                            case 2:
                                //result = string.Format("PROGRAM {0} 找不到指定的文件夾。", filepath);
                                //result = "找不到指定的文件夾。";
                                //MessageBox.Show(string.Format("PROGRAM {0} 找不到指定的文件夾。", filepath));
                                break;
                            case 5:
                                //result = string.Format("PROGRAM {0} CNC端選擇指定文件/文件夾，或刪除文件夾時，文件夾不空。", filepath);
                                //result = "CNC端選擇指定文件/文件夾，或刪除文件夾時，文件夾不空。";
                                //MessageBox.Show(string.Format("PROGRAM {0} CNC端選擇指定文件/文件夾，或刪除文件夾時，文件夾不空。", filepath));
                                break;
                            case 9:
                                //result = string.Format("PROGRAM {0} 模板程序功能禁止的程序名稱（.TEMPL）包含在指定文件夾中。", filepath);
                                result = "模板程序功能禁止的程序名稱（.TEMPL）包含在指定文件夾中。";
                                //MessageBox.Show(string.Format("PROGRAM {0} 模板程序功能禁止的程序名稱（.TEMPL）包含在指定文件夾中。", filepath));
                                break;
                        }


                        break;
                    case "EW_PROT":
                        //result = string.Format("PROGRAM {0} 受保護。", filepath);
                        result = "受保護。";
                        //MessageBox.Show(string.Format("PROGRAM {0} 受保護。", filepath));
                        break;
                    case "EW_REJECT":
                        //result = string.Format("PROGRAM {0} REJECTED。", filepath);
                        result = "REJECTED。";
                        //MessageBox.Show(string.Format("PROGRAM {0} REJECTED。", filepath));
                        break;

                }
                //MessageBox.Show(ret.ToString());
            }
            return result;
        }

        //---------------Calculator------------------------------------//
        double result;
        double firstdigit;
        string abbb;
        bool isoptr = false;
        //private void CheckEnter(object sender, KeyPressEventArgs e)
        //{
        //    if (e.KeyChar == (char)13)
        //        button_userLogIn.PerformClick();
        //}
        //private void button35_Click(object sender, EventArgs e)
        //{
        //    if (textBox18.Text == "0" || isoptr)
        //    {
        //        textBox18.Clear();
        //    }
        //    isoptr = false;
        //    Button button = (Button)sender;
        //    if (textBox18.Text == ".")
        //    {
        //        if (!textBox18.Text.Contains("."))
        //        {
        //            textBox18.Text += button.Text;
        //        }
        //    }
        //    else
        //        textBox18.Text += button.Text;
        //    //textBox18.Text = button.Text;
        //}

        //private void button34_Click(object sender, EventArgs e)
        //{
        //    switch (abbb)
        //    {
        //        case "+":
        //            textBox18.Text = (firstdigit + double.Parse(textBox18.Text)).ToString();
        //            break;
        //        case "-":
        //            textBox18.Text = (firstdigit - double.Parse(textBox18.Text)).ToString();
        //            break;
        //        case "*":
        //            textBox18.Text = (firstdigit * double.Parse(textBox18.Text)).ToString();
        //            break;
        //        case "/":
        //            textBox18.Text = (firstdigit / double.Parse(textBox18.Text)).ToString();
        //            break;
        //    }
        //}

        //private void button25_Click(object sender, EventArgs e)
        //{
        //    firstdigit = double.Parse(textBox18.Text);
        //    Button Optr = (Button)sender;
        //    abbb = Optr.Text;
        //    isoptr = true;
        //}

        //private void button7_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = result * -1;
        //    textBox18.Text = result.ToString();
        //}

        //private void button6_Click(object sender, EventArgs e)
        //{

        //    int index = textBox18.Text.Length;
        //    index--;
        //    textBox18.Text = textBox18.Text.Remove(index);
        //    if (textBox18.Text == "")
        //    {
        //        textBox18.Text = "0";
        //    }
        //}

        //private void button5_Click(object sender, EventArgs e)
        //{
        //    textBox18.Text = "0";
        //}

        //private void button1_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Log10(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button3_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Sqrt(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button16_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Sinh(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button15_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Sin(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button14_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Pow(result, 2);
        //    textBox18.Text = result.ToString();
        //}

        //private void button13_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Log(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button24_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Cosh(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button23_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Cos(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button22_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Pow(result, 3);
        //    textBox18.Text = result.ToString();
        //}

        //private void button21_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = result / 100;
        //    textBox18.Text = result.ToString();
        //}

        //private void button32_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Tanh(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button31_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Tan(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button30_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = 1 / result;
        //    textBox18.Text = result.ToString();
        //}

        //private void button29_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Ceiling(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button40_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Exp(result);
        //    textBox18.Text = result.ToString();
        //}

        //private void button39_Click(object sender, EventArgs e)
        //{
        //    result = Math.PI;
        //    textBox18.Text = result.ToString();
        //}

        //private void button38_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = (firstdigit % double.Parse(textBox18.Text));
        //    textBox18.Text = result.ToString();
        //}

        //private void button37_Click(object sender, EventArgs e)
        //{
        //    result = double.Parse(textBox18.Text);
        //    result = Math.Floor(result);
        //    textBox18.Text = result.ToString();
        //}



        //---------------Calculator------------------------------------//

        //---------------Email-----------------------------------------//
        public MailMessage mail;
        public SmtpClient MySmtp;
        bool emailsending = false;

        //private static void SendCompletedCallback(object sender, AsyncCompletedEventArgs e)
        //{
        //    if (e.Cancelled)
        //        MessageBox.Show("Cancelled");
        //    if (e.Error != null)
        //        MessageBox.Show("Error");
        //    else
        //        MessageBox.Show("Email Sent!");
        //}
        private void SendCompletedCallback(object sender, AsyncCompletedEventArgs e)
        {
            // Get the unique identifier for this asynchronous operation.
            String token = (string)e.UserState;

            if (e.Cancelled)
            {
                //Console.WriteLine("[{0}] Send canceled.", token);
                //MessageBox.Show($"[{token}] Send canceled.");
                LogRecorder.WriteLog($"[{token}] Send canceled.");
            }
            if (e.Error != null)
            {
                //Console.WriteLine("[{0}] {1}", token, e.Error.ToString());
                //MessageBox.Show($"[{token}] {e.Error.ToString()}");
                LogRecorder.WriteLog($"[{token}] {e.Error.ToString()}");
                Task.Factory.StartNew(() =>      //211215
                {
                    MessageBox.Show($"[{token}] {e.Error.ToString()}");
                });
            }
            else
            {
                //Console.WriteLine("Message sent.");
            }

            //放掉宣告出來的mail
            mail.Dispose();
            //放掉宣告出來的MySmtp
            MySmtp = null;
            emailsending = false;
        }

        public void sendGmail(string strContent)
        {
            // ref: https://www.dotblogs.com.tw/chichiBlog/2018/04/20/120759
            // https://dotblogs.com.tw/chichiblog/2018/04/20/122816
            if (emailsending == true) return;

            emailsending = true;

            //MailMessage mail = new MailMessage();
            mail = new MailMessage();
            //前面是發信email後面是顯示的名稱
            mail.From = new MailAddress(textBox23.Text, textBox23.Text);

            //收信者email
            string[] mailtoadds = textBox20.Text.Split(';'); // 211208
            foreach (string mailtoadd in mailtoadds)
            {
                if (mailtoadd != "")
                {
                    mail.To.Add(mailtoadd);
                }
            }

            //副本email
            //if (textBox21.Text != "")
            //    mail.CC.Add(textBox21.Text);
            string[] mailccadds = textBox21.Text.Split(';'); // 211215
            foreach (string mailccadd in mailccadds)
            {
                if (mailccadd != "")
                {
                    mail.CC.Add(mailccadd);
                }
            }

            //設定優先權
            mail.Priority = MailPriority.Normal;

            //標題
            mail.Subject = textBox22.Text;

            //內容
            //mail.Body = txtMsg.Text;
            mail.Body = strContent;

            //內容使用html
            mail.IsBodyHtml = false;

            //設定gmail的smtp (這是google的)
            //SmtpClient MySmtp = new SmtpClient(textBox26.Text, Convert.ToInt32(textBox25.Text));
            MySmtp = new SmtpClient(textBox26.Text, Convert.ToInt32(textBox25.Text));

            //您在gmail的帳號密碼
            MySmtp.Credentials = new System.Net.NetworkCredential(textBox23.Text, textBox24.Text);

            //開啟ssl
            MySmtp.EnableSsl = true;

            //Console.WriteLine("timeout: " + MySmtp.Timeout);
            MySmtp.ServicePoint.MaxIdleTime = Convert.ToInt32(1000); //0.5 sec

            //發送郵件
            //try
            //{
            MySmtp.SendCompleted += new SendCompletedEventHandler(SendCompletedCallback);
            //MySmtp.Send(mail);
            //Test test = new Test();
            //MySmtp.SendAsync(mail, test);
            string userState = "test message1";
            MySmtp.SendAsync(mail, userState);
            //}
            //catch (SmtpException ex)
            //{
            //    Console.WriteLine("Error: {0}", ex.StatusCode);
            //}

            //放掉宣告出來的MySmtp
            //MySmtp = null;

            //放掉宣告出來的mail
            //mail.Dispose();
        }

        private void radButton36_Click(object sender, EventArgs e)
        {
            sendGmail("...auto send email test...");
        }

        private void textBox20_Leave(object sender, EventArgs e)
        {
            UpdateXMLParametersEmail("To", textBox20.Text);
        }

        private void textBox21_Leave(object sender, EventArgs e)
        {
            UpdateXMLParametersEmail("CC", textBox21.Text);
        }

        private void textBox22_Leave(object sender, EventArgs e)
        {
            UpdateXMLParametersEmail("Subject", textBox22.Text);
        }

        private void textBox23_Leave(object sender, EventArgs e)
        {
            UpdateXMLParametersEmail("Username", textBox23.Text);
        }

        private void textBox24_Leave(object sender, EventArgs e)
        {
            UpdateXMLParametersEmail("Password", textBox24.Text);
        }

        private void textBox25_Leave(object sender, EventArgs e)
        {
            UpdateXMLParametersEmail("Port", textBox25.Text);
        }

        private void textBox26_Leave(object sender, EventArgs e)
        {
            UpdateXMLParametersEmail("SMTP", textBox26.Text);
        }
        //---------------Email-----------------------------------------//

        private void radPageView1_Enter(object sender, EventArgs e)
        {

        }

        //ushort[] mycncHandle { get; set; } = new ushort[8] { 0, 0, 0, 0, 0, 0, 0, 0 };


        private void radPageViewPage5_Enter(object sender, EventArgs e)
        {
            //treeView_pc.Nodes.Clear();
            //listView_pc.Items.Clear();
            //treeView_nc.Nodes.Clear();
            //listView_nc.Items.Clear();
            //textBox_nc.Text = "";
            //textBox_pc.Text = "";
            //#region NC
            //TreeNode rootNode = new TreeNode
            //{
            //    Tag = "Machines",
            //    Text = "Machines"
            //};
            //treeView_nc.Nodes.Add(rootNode);
            //TreeNode parentNode, node;
            //for (int i = 0; i < Global.machineCount; i++)
            //{
            //    if (singletonInOutLast[i].CNCconnection == true)
            //    {
            //        /* todo: 應該不用再特地取得libHndl? */
            //        Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_allclibhndl3(Global.cncIP[i], (ushort)Global.cncport[i], 1, out mycncHandle[i]);

            //        if (ret == Focas1.EW_OK)
            //        {
            //            node = new TreeNode
            //            {
            //                Tag = mycncHandle[i].ToString(),
            //                Text = machines[i].Name.Replace("\r\n", " ")
            //            };
            //            rootNode.Nodes.Add(node);
            //            parentNode = node;

            //            Focas1.ODBPDFDRV oDBPDFDRV = new Focas1.ODBPDFDRV();
            //            ret = (Focas1.focas_ret)Focas1.cnc_rdpdf_drive(mycncHandle[i], oDBPDFDRV);
            //            int driveNum = oDBPDFDRV.max_num;
            //            string[] driveNames = new string[16] { oDBPDFDRV.drive1, oDBPDFDRV.drive2, oDBPDFDRV.drive3, oDBPDFDRV.drive4,
            //                                                   oDBPDFDRV.drive5, oDBPDFDRV.drive6, oDBPDFDRV.drive7, oDBPDFDRV.drive8,
            //                                                   oDBPDFDRV.drive9, oDBPDFDRV.drive10, oDBPDFDRV.drive11, oDBPDFDRV.drive12,
            //                                                   oDBPDFDRV.drive13, oDBPDFDRV.drive14, oDBPDFDRV.drive15, oDBPDFDRV.drive16};
            //            if (ret == Focas1.EW_OK)
            //            {
            //                for (int j = 0; j < driveNum; j++)
            //                {
            //                    node = new TreeNode
            //                    {
            //                        Tag = mycncHandle[i].ToString(),
            //                        Text = driveNames[j]
            //                    };
            //                    parentNode.Nodes.Add(node);
            //                    GetSubfolders_NC(mycncHandle[i], "//" + driveNames[j] + "/", node);
            //                }
            //            }
            //        }
            //    }
            //}
            //rootNode.Expand();
            //#endregion

            //#region PC
            //try
            //{
            //    rootNode = new TreeNode
            //    {
            //        Tag = Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
            //        Text = Desktop,
            //    };
            //    treeView_pc.Nodes.Add(rootNode);
            //    treeView_pc.SelectedNode = rootNode;
            //    parentNode = new TreeNode
            //    {
            //        Tag = MyComputer,
            //        Text = MyComputer,
            //    };
            //    rootNode.Nodes.Add(parentNode);
            //    // 取得桌面的所有資料夾
            //    GetSubfolders_PC(rootNode);
            //    // 取得所有桌面資料夾下的子資料夾
            //    rootNode.Expand();
            //}
            //catch (Exception ex)
            //{
            //    string Msg = ex.Message;
            //}
            //#endregion

            //if (Directory.Exists(selectedPath))
            //{
            //    setCurrentPath(selectedPath);
            //}
            //else
            //{
            //    setCurrentPath("home");
            //}
        }

        /// <summary>
        /// 更新當前NC treeView選擇的節點
        /// </summary>
        //public void RefreshSelectedMachineTreeNode()
        //{

        //}

        private void listView_pc_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView_pc.AllowDrop = false;
            ListViewItem[] listViewItems = listView_pc.SelectedItems.Cast<ListViewItem>().ToArray();
            listView_pc.DoDragDrop(new System.Windows.Forms.DataObject("System.Windows.Forms.ListViewItem()", listViewItems), System.Windows.Forms.DragDropEffects.Copy);
            listView_pc.AllowDrop = true;
        }

        private void listView_DragEnter(object sender, System.Windows.Forms.DragEventArgs e)
        {
            if (e.Data.GetDataPresent("System.Windows.Forms.ListViewItem()"))
            {
                e.Effect = System.Windows.Forms.DragDropEffects.Copy;
            }
            else
            {
                e.Effect = System.Windows.Forms.DragDropEffects.None;
            }
        }

        private void listView_pc_DragDrop(object sender, System.Windows.Forms.DragEventArgs e)
        {
            ListViewItem[] listViewItems = (ListViewItem[])(e.Data.GetData("System.Windows.Forms.ListViewItem()"));
            FileTransfer_NCtoPC(listViewItems);
        }
        private void listView_nc_ItemDrag(object sender, ItemDragEventArgs e)
        {
            listView_nc.AllowDrop = false;
            ListViewItem[] listViewItems = listView_nc.SelectedItems.Cast<ListViewItem>().ToArray();
            listView_nc.DoDragDrop(new System.Windows.Forms.DataObject("System.Windows.Forms.ListViewItem()", listViewItems), System.Windows.Forms.DragDropEffects.Copy);
            listView_nc.AllowDrop = true;
            //ListViewItem[] listViewItems = new ListViewItem[((ListView)(sender)).SelectedItems.Count];

            //int i = 0;
            //foreach (ListViewItem listViewItem in ((ListView)(sender)).SelectedItems)
            //{
            //    listViewItems[i] = listViewItem;
            //    i++;
            //}

            //((ListView)(sender)).DoDragDrop(new System.Windows.Forms.DataObject("System.Windows.Forms.ListViewItem()", listViewItems), System.Windows.Forms.DragDropEffects.Copy);
        }

        private void listView_nc_DragDrop(object sender, System.Windows.Forms.DragEventArgs e)
        {
            ListViewItem[] listViewItems = (ListViewItem[])(e.Data.GetData("System.Windows.Forms.ListViewItem()"));
            FileTransfer_PCtoNC(listViewItems);
        }

        private void FileTransfer_PCtoNC(ListViewItem[] listViewItems)
        {
            Dictionary<string, ListViewItem[]> existedItemsByTypes =
                listView_nc.Items.Cast<ListViewItem>().GroupBy(item => item.ImageIndex).ToDictionary(o => o.Key == 0 ? "dir" : "file", o => o.ToArray());
            FormUploadProgram form = new FormUploadProgram
            {
                Items = listViewItems,
                ExistedItems = existedItemsByTypes,
                TargetPath = textBox_nc.Text,
                SourcePath = textBox_pc.Text,
                IP = treeView_nc.Tag.ToString(),
                EventType = "PCtoNC"
            };
            if (form.ShowDialog() == DialogResult.OK)
            { UpdateNC(); }
        }

        /// <summary>
        /// 更新NC treeView和listView。用於對NC進行操作後，例如新增資料夾。
        /// </summary>
        private void UpdateNC()
        {
            if (treeView_nc.SelectedNode != null)
            {
                treeView_nc.SelectedNode.Nodes.Clear();
                GetSubfolders_NC(textBox_nc.Text, (MyTreeNode)treeView_nc.SelectedNode, SynchronizationContext.Current);
            }
            LoadData_NC();
        }

        int lastSecond = 0;

        private void timer2_Tick(object sender, EventArgs e)
        {
            int thisSecond = DateTime.Now.Second;

            if (thisSecond >= lastSecond)
            {
                lastSecond = thisSecond;
                return;
            }
            lastSecond = thisSecond;

            if (boolDesktopAlertOpen == true) return;

            foreach (string key in MessageBoardDic.Keys.ToList())
            {
                if (MessageBoardDic[key].strAlarmed == "0" && (DateTime.Now >= MessageBoardDic[key].dateTimeAlarmDateTime))
                {
                    this.radDesktopAlert1.ContentImage = imageIconMessageboardEnable;
                    this.radDesktopAlert1.CaptionText = MessageBoardDic[key].strTitle;
                    this.radDesktopAlert1.ContentText = MessageBoardDic[key].strText;
                    this.radDesktopAlert1.Opacity = 0.8f;
                    this.radDesktopAlert1.Show();

                    MessageBoardItem messageBoardItem = MessageBoardDic[key];
                    messageBoardItem.strAlarmed = "1";
                    MessageBoardDic[key] = messageBoardItem;
                    //MessageBoardDic["1"].strAlarmed = "1";

                    //MessageBoardDic.ElementAt(i).Value.strAlarmed = "1";
                    //MessageBoardDic[MessageBoardDic.ElementAt(i).Key].strAlarmed = "1";

                    //MessageBoardDic = MessageBoardDic.ToDictionary(x => x.Key , x => x.Value.strAlarmed = (x.Key == MessageBoardDic[key].strAlarmed ? "1":x.Value.strAlarmed);

                    XmlDocument xmlDoc = new XmlDocument();
                    xmlDoc.Load("xml/XMLMessageBoard.xml");
                    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Messages/Message");
                    foreach (XmlNode node in xmlNodeList)
                    {
                        if (node.SelectSingleNode("No").InnerText == key)
                        {
                            node.SelectSingleNode("Alarmed").InnerText = "1";
                            xmlDoc.Save("xml/XMLMessageBoard.xml");
                        }
                    }
                    break;
                }
            }
        }

        //private void button4_Click(object sender, EventArgs e)
        //{
        //    radPageView1.Pages.Swap(radPageViewPage3, radPageViewPage8);
        //    radPageView1.Enabled = false;
        //    radPageView1.Visible = false;
        //    radPageView2.Enabled = true;
        //    radPageView2.Visible = true;
        //}

        private void button33_Click(object sender, EventArgs e)
        {
            radPageView1.Enabled = true;
            radPageView1.Visible = true;
            radPageView2.Enabled = false;
            radPageView2.Visible = false;
        }

        private void button41_Click(object sender, EventArgs e)
        {
            this.radDesktopAlert1.ContentImage = imageIconMessageboardDisable;
            this.radDesktopAlert1.CaptionText = "New E-mail Notification";
            this.radDesktopAlert1.ContentText = "Hello Jack, I am writing to inform you " +
                                                "that the planning meeting scheduled for Wednesday has been postponed and" +
                                                "it will eventually be rescheduled, possibly for the next Tuesday";
            this.radDesktopAlert1.Opacity = 0.8f;
            this.radDesktopAlert1.Show();
        }

        private void radPageView1_ContextMenuStripChanged(object sender, EventArgs e)
        {
            var x = radPageView1.SelectedPage;
            int y = 0;
        }

        private void radPageView1_PageIndexChanging(object sender, RadPageViewIndexChangingEventArgs e)
        {
            var x = radPageView1.SelectedPage;
            int y = 0;
        }

        private void radPageViewPage14_TabIndexChanged(object sender, EventArgs e)
        {
            var x = radPageView1.SelectedPage;
            int y = 0;
        }

        Dictionary<string, MessageBoardItem> MessageBoardDic = new Dictionary<string, MessageBoardItem>();

        private void radPageView1_SelectedPageChanging(object sender, RadPageViewCancelEventArgs e)
        {
            //Console.WriteLine("Changing from " + this.radPageView1.SelectedPage + " to " + e.Page);

            //if (e.Page == radPageViewPage9) // Message board page
            //{
            //    XmlDocument xmlMessageBoardDoc = new XmlDocument();
            //    xmlMessageBoardDoc.Load("xml/XMLMessageBoard.xml");//   LoadXml(strXML);

            //    XmlNodeList xmlMessageBoardNodeList = xmlMessageBoardDoc.SelectNodes("/Messages/Message");

            //    MessageBoardDic.Clear();
            //    radListView1.Items.Clear();
            //    foreach (XmlNode node in xmlMessageBoardNodeList)
            //    {
            //        MessageBoardItem messageBoardItem = new MessageBoardItem();
            //        messageBoardItem.strNo = Convert.ToString(node.SelectSingleNode("No").InnerText);
            //        messageBoardItem.strAlarmed = Convert.ToString(node.SelectSingleNode("Alarmed").InnerText);
            //        messageBoardItem.strRecorddatetime = Convert.ToString(node.SelectSingleNode("Recorddatetime").InnerText);
            //        messageBoardItem.strAlarmdate = Convert.ToString(node.SelectSingleNode("Alarmdate").InnerText);
            //        messageBoardItem.strAlarmtime = Convert.ToString(node.SelectSingleNode("Alarmtime").InnerText);
            //        if (messageBoardItem.strAlarmdate != "" && messageBoardItem.strAlarmtime != "")
            //        {
            //            messageBoardItem.dateTimeAlarmDateTime = DateTime.Parse(node.SelectSingleNode("Alarmdate").InnerText)
            //                + TimeSpan.Parse(node.SelectSingleNode("Alarmtime").InnerText);
            //        }
            //        else
            //        {
            //            messageBoardItem.dateTimeAlarmDateTime = new DateTime(2000, 1, 1, 0, 0, 0);
            //        }
            //        messageBoardItem.strTitle = Convert.ToString(node.SelectSingleNode("Title").InnerText);
            //        messageBoardItem.strText = Convert.ToString(node.SelectSingleNode("Text").InnerText);
            //        MessageBoardDic.Add(messageBoardItem.strNo, messageBoardItem);


            //        //ListViewDataItem item = new ListViewDataItem();
            //        //radListView1.Items.Add(item);
            //        ////item[0] = "CellValue1";
            //        ////item["Column1"] = "CellValue2";
            //        ////item[radListView1.Columns[2]] = "CellValue3";
            //        //item[0] = messageBoardItem.strRecorddatetime;
            //        //item[1] = messageBoardItem.strAlarmdate + " " + messageBoardItem.strAlarmtime;
            //        //item[2] = messageBoardItem.strTitle;

            //    }

            //    MessageBoardDic = MessageBoardDic.OrderBy(x => x.Value.dateTimeAlarmDateTime).ToDictionary(x => x.Key, x => x.Value);

            //    foreach (KeyValuePair<string, MessageBoardItem> dicItem in MessageBoardDic)
            //    {
            //        ListViewDataItem item = new ListViewDataItem();
            //        radListView1.Items.Add(item);
            //        item[0] = dicItem.Value.strRecorddatetime;
            //        item[1] = dicItem.Value.strAlarmdate + " " + dicItem.Value.strAlarmtime;
            //        item[2] = dicItem.Value.strTitle;
            //    }

            //    radDateTimePicker7.Enabled = false;
            //    radTimePicker3.Enabled = false;
            //    radTextBox2.Enabled = false;
            //    radTextBox1.Enabled = false;
            //}
        }

        private void radListView1_CellFormatting(object sender, ListViewCellFormattingEventArgs e)
        {
            //if ((e.CellElement).Data.HeaderText == "Message time")
            //{
            //    if ((e.CellElement is DetailListViewDataCellElement))
            //    {
            //        e.CellElement.TextAlignment = ContentAlignment.TopRight;
            //    }
            //}
            if (((e.CellElement).Data.HeaderText == "Message time") || ((e.CellElement).Data.HeaderText == "Alarm time"))
            {
                if ((e.CellElement is DetailListViewDataCellElement))
                {
                    e.CellElement.TextAlignment = ContentAlignment.MiddleCenter;
                }

                //end so on
            }
        }

        //private void radMenuButtonItem3_Click(object sender, EventArgs e)
        //{
        //    int index = radListView1.SelectedIndex;
        //    string lastKey;


        //    //ListViewDataItem y = radListView1.SelectedItem;

        //    DateTime dateTimeDate = (DateTime)radDateTimePicker7.Value;
        //    DateTime dateTimeTime = (DateTime)radTimePicker3.Value;
        //    string datestring = dateTimeDate.ToString("yyyy/MM/dd");
        //    string timestring = dateTimeTime.ToString("hh:mm:ss");

        //    XmlDocument xmlDoc = new XmlDocument();
        //    xmlDoc.Load("xml/XMLMessageBoard.xml");
        //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Messages/Message");



        //    foreach (XmlNode node in xmlNodeList)
        //    {
        //        if (node.SelectSingleNode("No").InnerText == MessageBoardDic.ElementAt(index).Key)
        //        {
        //            node.SelectSingleNode("Alarmed").InnerText = "0";
        //            node.SelectSingleNode("Recorddatetime").InnerText = DateTime.Now.ToString("yyyy/MM/dd hh:mm:ss");
        //            node.SelectSingleNode("Alarmdate").InnerText = datestring;
        //            node.SelectSingleNode("Alarmtime").InnerText = timestring;
        //            node.SelectSingleNode("Title").InnerText = radTextBox2.Text;
        //            node.SelectSingleNode("Text").InnerText = radTextBox1.Text;
        //            xmlDoc.Save("xml/XMLMessageBoard.xml");
        //        }
        //    }

        //    lastKey = MessageBoardDic.ElementAt(index).Key;

        //    XmlDocument xmlMessageBoardDoc = new XmlDocument();
        //    xmlMessageBoardDoc.Load("xml/XMLMessageBoard.xml");//   LoadXml(strXML);

        //    XmlNodeList xmlMessageBoardNodeList = xmlMessageBoardDoc.SelectNodes("/Messages/Message");

        //    MessageBoardDic.Clear();
        //    radListView1.Items.Clear();
        //    foreach (XmlNode node in xmlMessageBoardNodeList)
        //    {
        //        MessageBoardItem messageBoardItem = new MessageBoardItem();
        //        messageBoardItem.strNo = Convert.ToString(node.SelectSingleNode("No").InnerText);
        //        messageBoardItem.strAlarmed = Convert.ToString(node.SelectSingleNode("Alarmed").InnerText);
        //        messageBoardItem.strRecorddatetime = Convert.ToString(node.SelectSingleNode("Recorddatetime").InnerText);
        //        messageBoardItem.strAlarmdate = Convert.ToString(node.SelectSingleNode("Alarmdate").InnerText);
        //        messageBoardItem.strAlarmtime = Convert.ToString(node.SelectSingleNode("Alarmtime").InnerText);
        //        if (messageBoardItem.strAlarmdate != "" && messageBoardItem.strAlarmtime != "")
        //        {
        //            messageBoardItem.dateTimeAlarmDateTime = DateTime.Parse(node.SelectSingleNode("Alarmdate").InnerText)
        //                + TimeSpan.Parse(node.SelectSingleNode("Alarmtime").InnerText);
        //        }
        //        else
        //        {
        //            messageBoardItem.dateTimeAlarmDateTime = new DateTime(2000, 1, 1, 0, 0, 0);
        //        }
        //        messageBoardItem.strTitle = Convert.ToString(node.SelectSingleNode("Title").InnerText);
        //        messageBoardItem.strText = Convert.ToString(node.SelectSingleNode("Text").InnerText);
        //        MessageBoardDic.Add(messageBoardItem.strNo, messageBoardItem);

        //    }

        //    MessageBoardDic = MessageBoardDic.OrderBy(x => x.Value.dateTimeAlarmDateTime).ToDictionary(x => x.Key, x => x.Value);

        //    foreach (KeyValuePair<string, MessageBoardItem> dicItem in MessageBoardDic)
        //    {
        //        ListViewDataItem item = new ListViewDataItem();
        //        radListView1.Items.Add(item);
        //        item[0] = dicItem.Value.strRecorddatetime;
        //        item[1] = dicItem.Value.strAlarmdate + " " + dicItem.Value.strAlarmtime;
        //        item[2] = dicItem.Value.strTitle;
        //    }

        //    for (int i = 0; i < MessageBoardDic.Count; i++)
        //    {
        //        if (MessageBoardDic.ElementAt(i).Key == lastKey)
        //        {
        //            radListView1.SelectedIndex = i;
        //            break;
        //        }
        //    }

        //    radDateTimePicker7.Enabled = false;
        //    radTimePicker3.Enabled = false;
        //    radTextBox2.Enabled = false;
        //    radTextBox1.Enabled = false;
        //}

        //private void radMenuButtonItem4_Click(object sender, EventArgs e)
        //{
        //    int index = radListView1.SelectedIndex;

        //    XmlDocument xmlDoc = new XmlDocument();
        //    xmlDoc.Load("xml/XMLMessageBoard.xml");
        //    XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Messages/Message");
        //    foreach (XmlNode node in xmlNodeList)
        //    {
        //        if (node.SelectSingleNode("No").InnerText == (index + 1).ToString())
        //        {
        //            node.SelectSingleNode("Alarmed").InnerText = "0";
        //            node.SelectSingleNode("Recorddatetime").InnerText = "";
        //            node.SelectSingleNode("Alarmdate").InnerText = "";
        //            node.SelectSingleNode("Alarmtime").InnerText = "";
        //            node.SelectSingleNode("Title").InnerText = "";
        //            node.SelectSingleNode("Text").InnerText = "";
        //            xmlDoc.Save("xml/XMLMessageBoard.xml");
        //        }
        //    }
        //    radDateTimePicker7.Enabled = false;
        //    radTimePicker3.Enabled = false;
        //    radTextBox2.Enabled = false;
        //    radTextBox1.Enabled = false;
        //}

        //private void radMenuButtonItem1_Click(object sender, EventArgs e)
        //{

        //}

        //private void radMenuButtonItem2_Click(object sender, EventArgs e)
        //{
        //    radDateTimePicker7.Enabled = true;
        //    radTimePicker3.Enabled = true;
        //    radTextBox2.Enabled = true;
        //    radTextBox1.Enabled = true;
        //    this.ActiveControl = radDateTimePicker7;
        //}

        //private void radListView1_CurrentItemChanged(object sender, ListViewItemEventArgs e)
        //{
        //    int index = radListView1.SelectedIndex;
        //    int x = 0;
        //    radDateTimePicker7.Value = DateTime.Parse(MessageBoardDic.ElementAt(index).Value.strAlarmdate);
        //    radTimePicker3.Value = DateTime.Parse(MessageBoardDic.ElementAt(index).Value.strAlarmtime);
        //    radTextBox2.Text = MessageBoardDic.ElementAt(index).Value.strTitle;
        //    radTextBox1.Text = MessageBoardDic.ElementAt(index).Value.strText;
        //}

        bool boolDesktopAlertOpen = false;
        private void radDesktopAlert1_Opening(object sender, CancelEventArgs args)
        {
            boolDesktopAlertOpen = true;
        }

        private void radDesktopAlert1_Closed(object sender, RadPopupClosedEventArgs args)
        {
            boolDesktopAlertOpen = false;
        }

        private void treeView_nc_AfterSelect(object sender, TreeViewEventArgs e)
        {
            // CNC_MEM開始的資料夾
            if (e.Node.Level > 1)
            {
                listView_nc.Cursor = Cursors.WaitCursor;
                MyTreeNode node = (MyTreeNode)e.Node;
                treeView_nc.Tag = node.IP;
                string path = "//";
                node.FullPath.Split(new string[] { "\\" }, StringSplitOptions.RemoveEmptyEntries)
                             .Skip(1)
                             .Skip(1)
                             .ToList()
                             .ForEach(text => path += text + "/");
                textBox_nc.Text = path;
                // 僅在有顯示路徑時可以拖放東西
                listView_nc.AllowDrop = true;
                LoadData_NC();
                listView_nc.Cursor = Cursors.Default;
            }
        }

        private void FileTransfer_NCtoPC(ListViewItem[] listViewItems)
        {
            FormUploadProgram form = new FormUploadProgram
            {
                Items = listViewItems,
                TargetPath = textBox_pc.Text,
                SourcePath = textBox_nc.Text,
                IP = treeView_nc.Tag.ToString(),
                EventType = "NCtoPC"
            };
            if (form.ShowDialog() == DialogResult.OK)
            {
                UpdatePC();
            }
        }
        /// <summary>
        /// 檔案傳輸，更新NC的treeView和listView
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void UpdatePC()
        {
            LoadData_PC();
            if (treeView_pc.SelectedNode != null)
            {
                treeView_pc.SelectedNode.Nodes.Clear();
                ExplorerTreeNode(treeView_pc.SelectedNode);
            }
        }

        private void MainForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            timer1.Enabled = false;
            timer2.Enabled = false;
            try
            {
                for (int i = 0; i < Global.MachineCount; i++)
                {
                    try
                    {
                        if (task[i] != null)
                        {
                            task[i].Dispose();
                        }
                    }
                    catch (Exception ex)
                    {

                    }
                }
                foreach (ushort item in Global.LibHndls)
                {
                    if (item != 0)
                    {
                        Focas1.cnc_freelibhndl(item);
                    }
                }

                using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                {
                    using (SqlCommand cmd = conn.CreateCommand())
                    {
                        cmd.CommandText = "TRUNCATE TABLE History_RealTime";
                        conn.Open();
                        cmd.ExecuteNonQuery();
                    }
                }
                XDocument doc = XDocument.Load(IpXmlFile);
                XElement elementMachine;
                foreach (IpPortSetting ipControl in ipSets)
                {
                    // 找到對應的element
                    elementMachine = doc.Root.Elements()
                                             .Select((element, id) => new { element, id })
                                             .First(set => set.id == ipControl.Number - 1).element;
                    // 更新xml裡的資料
                    elementMachine.Element("Ip").Value = ipControl.IP;
                    elementMachine.Element("Port").Value = ipControl.Port;
                    doc.Save(IpXmlFile);
                }
                GC.Collect();
            }
            catch (Exception ex)
            {

            }
        }

        private void DeleteItems(object sender, EventArgs e)
        {
            ResourceManager rm = new ResourceManager(typeof(Resx.FileTransfer.Dialogs));

            var result = MessageBox.Show(rm.GetString("delete"), "", MessageBoxButtons.YesNo);
            if (result == DialogResult.Yes)
            {
                if ((sender as ToolStripMenuItem).Owner == contextMenuStrip1) //nc
                {
                    string path = textBox_nc.Text;
                    FileTransfer.ItemTypes type;
                    List<string> failItems = new List<string>();
                    FocasGeneral.AutoGetFreeLibHndlModel(treeView_nc.Tag.ToString(), (ushort libHndl) =>
                    {
                        foreach (ListViewItem item in listView_nc.SelectedItems)
                        {
                            type = item.ImageIndex == 0 ? FileTransfer.ItemTypes.Folder : FileTransfer.ItemTypes.File;
                            try
                            {
                                FileTransfer.DeleteNCItem(libHndl, path + item.Text, type);
                            }
                            catch
                            {
                                failItems.Add(item.Text);
                            }
                        }
                    });
                    if (failItems.Count > 0)
                    {
                        string unfinishedItems = "";
                        foreach (string item in failItems)
                        {
                            unfinishedItems += "\r\n" + item;
                        }
                        MessageBox.Show(rm.GetString("unfinishedDeletion") + unfinishedItems);
                    }
                    // 更新畫面
                    UpdateNC();
                }
                else
                {
                    string path;
                    foreach (ListViewItem item in listView_pc.SelectedItems)
                    {
                        path = Path.Combine(textBox_pc.Text, item.Text);

                        if (Directory.Exists(path))
                        {
                            Directory.Delete(path, true);
                        }
                        else
                        {
                            File.Delete(path);
                        }
                    }
                    path = textBox_pc.Text;
                    LoadData_PC();

                    GetSubfolders_PC(treeView_pc.SelectedNode.Nodes);
                }
            }
        }
        private void CNCCreatFolder_Click(object sender, EventArgs e)
        {
            FocasGeneral.AutoGetFreeLibHndlModel(treeView_nc.Tag.ToString(), (ushort libHndl) =>
            {
                FormCreateFolder form = new FormCreateFolder
                {
                    TargetPath = textBox_nc.Text,
                    CNCHandle = libHndl,
                    Side = "NC"
                };
                if (form.ShowDialog() == DialogResult.OK)
                {
                    UpdateNC();
                }
            });
        }

        private void CNCUploadFile_Click(object sender, EventArgs e)
        {
            FileTransfer_NCtoPC(listView_nc.SelectedItems.Cast<ListViewItem>().ToArray());
        }

        private void CNCRename_Click(object sender, EventArgs e)
        {
            IEnumerable items = listView_nc.SelectedItems.Cast<ListViewItem>();
            FocasGeneral.AutoGetFreeLibHndlModel(treeView_nc.Tag.ToString(), (ushort libHndl) =>
            {
                foreach (ListViewItem item in items)
                {
                    FormRename form = new FormRename
                    {
                        TargetPath = textBox_nc.Text,
                        Item = item.ImageIndex == 0 ? item.Text + "/" : item.Text,
                        CNCHandle = libHndl,
                        Side = "NC"
                    };
                    form.ShowDialog();
                }
                UpdateNC();
            });
        }

        private void contextMenuStrip1_Opening(object sender, CancelEventArgs e)
        {
            bool hasSelectedItems = listView_nc.SelectedItems.Count > 0;
            CNCUploadFile.Enabled = hasSelectedItems;
            CNCDelPrg.Enabled = hasSelectedItems;
            CNCRename.Enabled = hasSelectedItems;
            CNCCreatFolder.Enabled = !hasSelectedItems && !string.IsNullOrEmpty(textBox_nc.Text);
        }

        private void PCDownload_Click(object sender, EventArgs e)
        {
            FileTransfer_PCtoNC(listView_pc.SelectedItems.Cast<ListViewItem>().ToArray());
        }

        private void PCRename_Click(object sender, EventArgs e)
        {
            IEnumerable items = listView_pc.SelectedItems.Cast<ListViewItem>();
            foreach (ListViewItem item in items)
            {
                FormRename form = new FormRename
                {
                    TargetPath = textBox_pc.Text,
                    Item = item.ImageIndex == 0 ? item.Text + "\\" : item.Text,
                    CNCHandle = 0,
                    Side = "PC"
                };
                form.ShowDialog();
            }
            UpdatePC();

        }
        private void PCCreateFolder_Click(object sender, EventArgs e)
        {
            string path = textBox_pc.Text;
            FormCreateFolder form = new FormCreateFolder
            {
                TargetPath = path,
                CNCHandle = 0,
                Side = "PC"
            };
            if (form.ShowDialog() == DialogResult.OK)
            {
                LoadData_PC();
                try
                {
                    GetSubfolders_PC(treeView_pc.SelectedNode);
                    // 連子資料夾底下的資料夾也一併取得，省去判斷SelectedNode是否展開的步驟
                    GetSubfolders_PC(treeView_pc.SelectedNode.Nodes);
                }
                catch (Exception ex)
                {
                    ResourceManager rm = new ResourceManager(typeof(Resx.FileTransfer.Dialogs));
                    MessageBox.Show(rm.GetString(ex.GetType().Name));
                    treeView_pc.SelectedNode = treeView_pc.SelectedNode.Parent;
                }
            }
        }

        private void contextMenuStripPC_Opening(object sender, CancelEventArgs e)
        {
            bool hasSelectedItems = listView_pc.SelectedItems.Count > 0;
            PCDownload.Enabled = hasSelectedItems && !string.IsNullOrEmpty(textBox_nc.Text);
            PCDel.Enabled = hasSelectedItems;
            PCRename.Enabled = hasSelectedItems;
            PCCreateFolder.Enabled = !hasSelectedItems;
        }

        public static Bitmap ResizeImage(Image image, int width, int height)
        {
            var destRect = new Rectangle(0, 0, width, height);
            var destImage = new Bitmap(width, height);

            destImage.SetResolution(image.HorizontalResolution, image.VerticalResolution);

            using (var graphics = Graphics.FromImage(destImage))
            {
                graphics.CompositingMode = CompositingMode.SourceCopy;
                graphics.CompositingQuality = CompositingQuality.HighQuality;
                graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
                graphics.SmoothingMode = SmoothingMode.HighQuality;
                graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;

                using (var wrapMode = new ImageAttributes())
                {
                    wrapMode.SetWrapMode(WrapMode.TileFlipXY);
                    graphics.DrawImage(image, destRect, 0, 0, image.Width, image.Height, GraphicsUnit.Pixel, wrapMode);
                }
            }

            return destImage;
        }

        private void button2_Click_1(object sender, EventArgs e)
        {
            int maxpageno = (int)Math.Ceiling((double)Global.SystemInfo2[Global.selectedmachineno].ctrl_axis / 5);
            if (dashboard_servopageno < (maxpageno - 1))
            {
                dashboard_servopageno++;
            }
            else if (dashboard_servopageno == (maxpageno - 1))
            {
                dashboard_servopageno = 0;
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            int maxpageno = Global.SystemInfo2[Global.selectedmachineno].ctrl_spdl;
            if (dashboard_spdlpageno < (maxpageno - 1))
            {
                dashboard_spdlpageno++;
            }
            else if (dashboard_spdlpageno == (maxpageno - 1))
            {
                dashboard_spdlpageno = 0;
            }
        }

        private void textBox28_Leave(object sender, EventArgs e)
        {
            UpdateXMLParametersSetting("OutputDir", textBox_outputDirctory.Text);
        }


        private void CultureChanged()
        {
            CultureInfo.CurrentUICulture = Culture;
            Settings.Default.Language = Languages.First(x => x.Value.Name == Culture.Name).Key;
            Settings.Default.Save();
            Image image = pageUser.Image.Clone() as Image;
            foreach (Form frm in Application.OpenForms)
            {
                var manager = new ComponentResourceManager(frm.GetType());
                manager.ApplyResources(frm, "$this");
                ApplyResources(manager, frm.Controls);
            }
            var resource = new ComponentResourceManager(GetType());
            List<ContextMenuStrip> contextMenuStrips = new List<ContextMenuStrip>
            {
                contextMenuStripPC,
                contextMenuStrip1
            };
            contextMenuStrips.ForEach(contextMenuStrip =>
            {
                contextMenuStrip.Items.Cast<ToolStripItem>()
                                      .Where(item => item.GetType() == typeof(ToolStripMenuItem))
                                      .ToList()
                                      .ForEach(item => resource.ApplyResources(item, item.Name));
            });
            SetPageAlarmStateGridViewsHeaderTexts();
            ResourceManager rm = new ResourceManager(typeof(Resx.FileTransfer.Dialogs));
            Desktop = rm.GetString("desktop");
            MyComputer = rm.GetString("myComputer");
            pageUser.Image = image;
            label_version.Text = "V" + GetType().Assembly.GetName().Version.ToString(3);
        }

        private string[] _ipConnectionStrings = new string[2];

        private void ApplyResources(ComponentResourceManager manager, Control.ControlCollection ctls)
        {
            foreach (Control ctl in ctls)
            {
                if (ctl.GetType().IsSubclassOf(typeof(UserControl)))
                {
                    try
                    {
                        // 使用使用者控制項內的語言切換
                        ((MachineControlsLib.LocalizedUserControl)ctl).Culture = Culture;
                    }
                    catch (InvalidCastException)
                    {
                        continue;
                    }
                }
                // dataColumn不是繼承自control所以要另外寫
                else if (ctl.GetType() == typeof(DataGridView) || ctl.GetType().IsSubclassOf(typeof(DataGridView)))
                {
                    ((DataGridView)ctl).Columns.Cast<DataGridViewColumn>()
                                               .ToList()
                                               .ForEach(col => manager.ApplyResources(col, col.Name));
                }
                else if (ctl.GetType() != typeof(RadDateTimePicker))
                {
                    manager.ApplyResources(ctl, ctl.Name);
                    ApplyResources(manager, ctl.Controls);
                }
            }
        }
        private void SetPageAlarmStateGridViewsHeaderTexts()
        {
            RadGridView[] gridViews = new RadGridView[] { gridView_almStateAlarm, gridView_almStateOperator };
            ResourceManager rm = new ResourceManager($"{projectName}.Resx.AlarmState.HeaderTexts", Assembly.GetExecutingAssembly());
            foreach (RadGridView gridView in gridViews)
            {
                gridView.Columns.ToList<GridViewColumn>()
                                .ForEach(col => col.HeaderText = rm.GetString(col.Name));
            }
        }

        private void ipsetPageDown_Click(object sender, EventArgs e)
        {
            int maxpageno = Global.MachineCount / 8;
            flowLayoutPanel_ip.Controls.Clear();
            ipsetPanelPage++;

            if (ipsetPanelPage > maxpageno)
            {
                ipsetPanelPage = 0;

            }
            for (int i = 0; i < 8; i++)
            {
                if ((ipsetPanelPage * 8 + i) >= Global.MachineCount)
                {
                    break;
                }
                flowLayoutPanel_ip.Controls.Add(ipSets[ipsetPanelPage * 8 + i]);
            }
        }

        private void AddMachine(object sender, EventArgs e)
        {
            timer1.Stop();

            Global.MachineCount++;

            // 重新載入設定頁的機台部分
            CheckMachineCountFromSql();
            machineTableAdapter.FillByMachineCount(kafoDataSet.Machine, Global.MachineCount);

            // 寫入新的機台數量
            Task.Run(() =>
            {
                appSettingTableAdapter1.Update(Global.MachineCount.ToString(), "MachineNumber");
            });

            flowLayoutPanel_machineStatus.Controls.RemoveAt(flowLayoutPanel_machineStatus.Controls.Count - 1);

            AddGlobal();
            AddMachineControl(Global.MachineCount);
            AddIpPortControl(Global.MachineCount - 1);
            lockList.Add(new object());

            if (Global.MachineCount != MACHINE_MAX_COUNT)
            {
                AddMachineStatus addMachineStatus = new AddMachineStatus();
                addMachineStatus.addClick += AddMachine;

                if (Global.MachineCount % 4 == 0)
                {
                    flowLayoutPanel_machineStatus.SetFlowBreak(addMachineStatus, true);
                }

                flowLayoutPanel_machineStatus.Controls.Add(addMachineStatus);
            }
            macList.Add(SingletonMach1.GetInstance(Global.MachineCount - 1));

            //建立ip的xml檔
            XDocument doc = XDocument.Load(IpXmlFile);
            doc.Root.Add(new XElement("Machine",
                                new XElement("No", Global.MachineCount),
                                new XElement("Ip"),
                                new XElement("Port", 8193)));
            doc.Save(IpXmlFile);

            runkeepfg.Add(0);
            haltkeepfg.Add(0);
            myStaffID.Add(0);
            myStaffIDLast.Add(0);

            sqlHistory.Add(new SqlHistoryFormat());
            sqlHistoryLast.Add(new SqlHistoryFormat());
            sqlAlarm.Add(new SqlAlarmFormat());
            sqlOPmsg.Add(new SqlAlarmFormat());
            almMsgLasts.Add(new AlmMsgLast());
            opMsgLasts.Add(new OpMsgLast());
            utilizationExcelStatetime.Add(new double[9]);
            singletonInOutLast.Add(new SingletonInOut()
            {
                IsConnected = new bool(),
                StatusInfo = new Focas1.ODBST(),
                AlarmMsgs = new Focas1.ODBALMMSG2(),
                hisno = new ushort(),
                AlarmData = new Focas1.ODBAHIS5(),
                Parameter = new Focas1.IODBPSD_1(),
                Parameter2 = new Focas1.IODBPSD_1(),
                Parameter3 = new Focas1.IODBPSD_1(),
                CustomMacroVar = new Focas1.ODBM(),
                prog_no = new int(),
                blk_no = new int(),
                OperatorMsg = new Focas1.OPMSG3(),
                CustomMacroVar2 = new Focas1.ODBM(),
                PMCbytes = new byte[24],
                execprog_data = new char[200],
                VariousData = new Focas1.ODBDY2_1(),
                CustomMacroVar3 = new Focas1.ODBM(),
                CustomMacroVar4 = new Focas1.ODBM(),
                CustomMacroVar5 = new Focas1.ODBM(),

                SpindleData = new Focas1.ODBSPLOAD(),
                TimerData = new Focas1.IODBTIME(),
                TimerData2 = new Focas1.IODBTIME(),
                par6750 = new int[72],
                ServoLoad = new Focas1.ODBSVLOAD(),
                PMCbytesY = new byte[9],
                teststring = "",
                strConnectionError = ""
            });

            for (int i = 0; i < 10; i++)
            {
                AlmMsg[i] = new Focas1.ODBALMMSG2_data();
                AlmMsgEncodedstr[i] = "";  //Porter 211014
            }

            var almMsgLastsStruct = almMsgLasts[Global.MachineCount - 1];
            almMsgLastsStruct.AlmMsg = new Focas1.ODBALMMSG2_data[10];
            for (int j = 0; j < 10; j++) almMsgLastsStruct.AlmMsg[j] = new Focas1.ODBALMMSG2_data();
            almMsgLasts[Global.MachineCount - 1] = almMsgLastsStruct;

            for (int i = 0; i < 5; i++)
            {
                OpMsg[i] = new Focas1.OPMSG3_data();
                OpMsgEncodedstr[i] = "";
            }

            var opMsgLastsStruct = opMsgLasts[Global.MachineCount - 1];
            opMsgLastsStruct.OpMsg = new Focas1.OPMSG3_data[5];
            for (int j = 0; j < 5; j++) opMsgLastsStruct.OpMsg[j] = new Focas1.OPMSG3_data();
            opMsgLasts[Global.MachineCount - 1] = opMsgLastsStruct;

            for (int i = 0; i < Global.MachineCount; i++)
            {
                machines[i].Image = "/Pictures/Machines/machine" + (i + 1).ToString() + ".bmp";
            }

            //machines[Global.machineCount - 1].Number = Global.machineCount;
            //ipSets[Global.machineCount - 1].Number = Global.machineCount;
            //ipSets[Global.machineCount - 1].Name = string.Format("{0}", Global.machineCount);
            //ipSets[Global.machineCount - 1].IP = Global.cncIP[Global.machineCount - 1];
            //ipSets[Global.machineCount - 1].Port = Global.cncport[Global.machineCount - 1].ToString();

            task.Add(new Task(ScanMachine, Global.MachineCount - 1, cts.Token));
            task[Global.MachineCount - 1].Start();

            timer1.Start(); //時間開始
        }

        private void dataGridView_settingStaff_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            // 人員姓名、帳號或密碼為空時
            if (e.Exception.GetType() == typeof(NoNullAllowedException))
            {
                // 用於想要放棄新增時。如果是修改舊有的列，就算把欄位中的值刪除了，values還是存有原本的值，所以全都會是false，不適用，且也不需要用
                if (string.IsNullOrWhiteSpace(dataGridView_settingStaff[dataGridView_settingStaff.ColumnCount - 1, e.RowIndex].Value.ToString())
                    && string.IsNullOrWhiteSpace(dataGridView_settingStaff[dataGridView_settingStaff.ColumnCount - 2, e.RowIndex].Value.ToString())
                    && string.IsNullOrWhiteSpace(dataGridView_settingStaff[1, e.RowIndex].Value.ToString()))
                {
                    return;
                }
                // 預設為false，如果沒取消DataError，新的一行會消失
                e.Cancel = true;
                ShowDialog("nullNotAllowed");
            }
        }

        private void dropDownList_almHistory_SelectedIndexChanged(object sender, Telerik.WinControls.UI.Data.PositionChangedEventArgs e)
        {

        }

        private void button_language_Click(object sender, EventArgs e)
        {
            Point pt = new Point(0, button_language.Height);
            pt = button_language.PointToScreen(pt);
            menu_language.Show(pt);
        }

        private void menu_language_ItemClicked(object sender, ToolStripItemClickedEventArgs e)
        {
            Culture = Languages[e.ClickedItem.Text];
        }

        private void radPageView1_Click(object sender, EventArgs e)
        {
            // 手冊查閱
            if (radPageView1.SelectedPage == pageEBook)
            {
                OpenFileDialog open = new OpenFileDialog();
                /*Process myProcess = new Process()*/
                ;
                open.Title = "Open";
                open.Filter = "PDF file|*.pdf*";
                try
                {
                    if (open.ShowDialog() == DialogResult.OK)
                    {
                        using (Process myProcess = new Process())
                        {
                            myProcess.StartInfo.FileName = open.FileName;
                            myProcess.StartInfo.Verb = "Open";
                            myProcess.StartInfo.CreateNoWindow = true;
                            myProcess.Start();
                        }
                    }
                }
                catch (ArgumentException ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.Message.ToString());
                }
            }
        }

        private void logInPanel_Load(object sender, EventArgs e)
        {

        }

        private void flowLayoutPanel_machineStatus_Paint(object sender, PaintEventArgs e)
        {

        }

        /// <summary>
        /// 驗證ip格式是否正確，如果正確就寫入Global.cncIp變數
        /// </summary>
        /// <param name="index">machine在陣列中的位置</param>
        /// <param name="ip"></param>
        /// <returns></returns>
        private bool ValidateAndWriteInAddress(short index, string ip)
        {
            if (ip != null)
            {
                bool parseSucceed = IPAddress.TryParse(ip, out _);
                if (parseSucceed)
                {
                    Global.IPs[index] = ip;
                    return true;
                }
            }
            Global.IPs[index] = "";
            return false;
        }
    }

    //[XmlType("Machine")]
    //public class Address
    //{
    //    public int No { get; set; }
    //    public string Ip { get; set; }
    //    public int Port { get; set; }
    //}

    [StructLayout(LayoutKind.Sequential, Pack = 1)]
    public struct SHQUERYRBINFO
    {
        public uint cbSize;
        public ulong i64Size;
        public ulong i64NumItems;
    };

    //Shell functions
    public class Win32
    {
        public const uint SHGFI_ICON = 0x100;
        //public const uint SHGFI_LARGEICON = 0x0;    // 'Large icon
        public const uint SHGFI_SMALLICON = 0x1;    // 'Small icon

        [DllImport("shell32.dll")]
        public static extern IntPtr SHGetFileInfo(
            string pszPath,
            uint dwFileAttributes,
            ref SHFILEINFO psfi,
            uint cbSizeFileInfo,
            uint uFlags);

        [DllImport("kernel32")]
        public static extern uint GetDriveType(
            string lpRootPathName);

        [DllImport("shell32.dll")]
        public static extern bool SHGetDiskFreeSpaceEx(
            string pszVolume,
            ref ulong pqwFreeCaller,
            ref ulong pqwTot,
            ref ulong pqwFree);

        [DllImport("shell32.Dll")]
        public static extern int SHQueryRecycleBin(
            string pszRootPath,
            ref SHQUERYRBINFO pSHQueryRBInfo);

        [StructLayout(LayoutKind.Sequential)]
        public struct SHFILEINFO
        {
            public IntPtr hIcon;
            public IntPtr iIcon;
            public uint dwAttributes;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
            public string szDisplayName;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)]
            public string szTypeName;
        };



        [StructLayout(LayoutKind.Sequential)]
        public class BITMAPINFO
        {
            public Int32 biSize;
            public Int32 biWidth;
            public Int32 biHeight;
            public Int16 biPlanes;
            public Int16 biBitCount;
            public Int32 biCompression;
            public Int32 biSizeImage;
            public Int32 biXPelsPerMeter;
            public Int32 biYPelsPerMeter;
            public Int32 biClrUsed;
            public Int32 biClrImportant;
            public Int32 colors;
        };
        [DllImport("comctl32.dll")]
        public static extern bool ImageList_Add(IntPtr hImageList, IntPtr hBitmap, IntPtr hMask);
        [DllImport("kernel32.dll")]
        private static extern bool RtlMoveMemory(IntPtr dest, IntPtr source, int dwcount);
        [DllImport("shell32.dll")]
        public static extern IntPtr DestroyIcon(IntPtr hIcon);
        [DllImport("gdi32.dll")]
        public static extern IntPtr CreateDIBSection(IntPtr hdc, [In, MarshalAs(UnmanagedType.LPStruct)] BITMAPINFO pbmi, uint iUsage, out IntPtr ppvBits, IntPtr hSection, uint dwOffset);


    }


    class SingletonMach1
    {
        // 多執行緒，lock 使用
        private static List<Object> thisLockList = new List<object>();
        private static readonly object thisLock = new object();
        private readonly int _item;
        //private  static int item1;
        public Queue<SingletonInOut> singletonInOutQ = new Queue<SingletonInOut>();
        public SingletonInOut singletonInOut;
        public bool boolConnectKeyPress;
        //private static bool boolConnectKeyPress;
        //public string s1;
        //string s2;

        private static List<SingletonMach1> instances = new List<SingletonMach1>();
        // 將唯一實例設為 private static
        private static SingletonMach1 instance = null;
        private Guid UniqueKey = Guid.NewGuid();
        // 設為 private，外界不能 new
        private SingletonMach1(int item)
        {
            /*for (int i = 0; i < item; i++) 
            {
                thisLockList.Add(thisLock);
                instances.Add(instance);
            }*/
        }
        // 外界只能使用靜態方法取得實例
        public static SingletonMach1 GetInstance(int machineNo)
        {
            for (int i = 0; i < Global.MachineCount; i++)
            {
                if (instances.Count == Global.MachineCount || thisLockList.Count == Global.MachineCount) break;
                thisLockList.Add(thisLock);
                instances.Add(instance);
            }
            //instances[machineNo] = new SingletonMach1(Global.machineCount);
            if (null == instances[machineNo])
            {

                //instances[machineNo] = new SingletonMach1(Global.machineCount);
                //// 避免多執行緒可能會產生兩個以上的實例，所以 lock
                lock (thisLockList[machineNo])
                {
                    // lock 後，再判斷一次目前有無實例
                    // 此次的判斷，是避免多執行緒，同時通過前一次的 null == instance 判斷
                    if (null == instances[machineNo])
                    {
                        instances[machineNo] = new SingletonMach1(Global.MachineCount);
                    }
                }
            }
            return instances[machineNo];

            // 先判斷目前有沒有實例，沒有的話才開始 lock，
            // 此次的判斷，是避免在有實例的情況，也執行 lock ，影響效能
        }


        public void ShowUniqueKey(int i)
        {
            Console.WriteLine("{1}, Unique Key={0}", UniqueKey, i);

        }
    }

    class SingletonMach2
    {
        // 多執行緒，lock 使用
        private static readonly object thisLock = new object();

        public Queue<SingletonInOut> singletonInOutQ = new Queue<SingletonInOut>();
        public SingletonInOut singletonInOut;
        public bool boolConnectKeyPress;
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

    /* TODO: delete */
    public class AmountforOperator
    {
        //public int OperatorID { get; }
        public string OperatorName { get; }
        public int M1 { get; }
        public int M2 { get; }
        public int M3 { get; }
        public int M4 { get; }
        public int M5 { get; }
        public int M6 { get; }
        public int M7 { get; }
        public int M8 { get; }
        public int Total { get; }
        //public AmountforOperator(int OperatorID,int M1, int M2, int M3, int M4, int M5, int M6, int M7, int M8,int Total)
        public AmountforOperator(string OperatorName, int M1, int M2, int M3, int M4, int M5, int M6, int M7, int M8, int Total)
        {
            //this.OperatorID = OperatorID;
            this.OperatorName = OperatorName;
            this.M1 = M1;
            this.M2 = M2;
            this.M3 = M3;
            this.M4 = M4;
            this.M5 = M5;
            this.M6 = M6;
            this.M7 = M7;
            this.M8 = M8;
            this.Total = Total;
        }
    }

    public class AlmMsgRealTime
    {
        //public int intMachineID { get; }
        public string strMachinename { get; }
        public string stringAlarmID { get; }
        public string stringAlarmMsg { get; }
        public string stringAlmSecondaryID { get; }

        //public AlmMsgRealTime(int intMachineID,string stringAlarmID, string stringAlarmMsg, string stringAlmSecondaryID)
        public AlmMsgRealTime(string strMachinename, string stringAlarmID, string stringAlarmMsg, string stringAlmSecondaryID)
        {
            //this.intMachineID = intMachineID;
            this.strMachinename = strMachinename;
            this.stringAlarmID = stringAlarmID;
            this.stringAlarmMsg = stringAlarmMsg;
            this.stringAlmSecondaryID = stringAlmSecondaryID;

        }
    }

    class LogRecorder
    {
        public static void WriteLog(string message)
        {
            string DIRNAME = Application.StartupPath + @"\Log\";
            string FILENAME = DIRNAME + DateTime.Now.ToString("yyyyMMdd") + ".txt";

            if (!Directory.Exists(DIRNAME))
                Directory.CreateDirectory(DIRNAME);

            if (!File.Exists(FILENAME))
            {
                // The File.Create method creates the file and opens a FileStream on the file. You neeed to close it.
                File.Create(FILENAME).Close();
            }
            using (StreamWriter sw = File.AppendText(FILENAME))
            {
                Log(message, sw);
            }
        }

        private static void Log(string logMessage, TextWriter w)
        {
            w.WriteLine("{0}", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff")); //    .ToLongTimeString(), DateTime.Now.ToLongDateString());
            w.WriteLine("{0}", logMessage);
            w.WriteLine("------------------------------------------------------------------");
        }


        public static void ReadLog(string Date_yyyyMMdd)
        {
            string DIRNAME = AppDomain.CurrentDomain.BaseDirectory + @"\Log\";
            string FILENAME = DIRNAME + Date_yyyyMMdd + ".txt";

            if (File.Exists(FILENAME))
            {
                using (StreamReader r = File.OpenText(FILENAME))
                {
                    DumpLog(r);
                }
            }
            else
            {
                Console.WriteLine(Date_yyyyMMdd + ": No Data!");
            }
        }

        private static void DumpLog(StreamReader r)
        {
            string line;
            while ((line = r.ReadLine()) != null)
            {
                Console.WriteLine(line);
            }
        }
    }

    public class CoordinatePos
    {
        public CoordinatePos(string x, string y, string z, string b, string c)
        {
            X = x;
            Y = y;
            Z = z;
            B = b;
            C = c;
        }

        public string X = "";
        public string Y = "";
        public string Z = "";
        public string B = "";
        public string C = "";
    }

    public class DashBoard
    {
        // defalut value
        public Dictionary<string, string> AxisName = new Dictionary<string, string>() { { "First", "X" }, { "Second", "Y" }, { "Third", "Z" }, { "Fourth", "B" }, { "Fifth", "C" } };
        public CoordinatePos CurPos = new CoordinatePos("000.000", "000.000", "000.000", "000.000", "000.000");
        public CoordinatePos ResPos = new CoordinatePos("000.000", "000.000", "000.000", "000.000", "000.000");
        public CoordinatePos WpPos = new CoordinatePos("000.000", "000.000", "000.000", "000.000", "000.000");
        public CoordinatePos RPos = new CoordinatePos("000.000", "000.000", "000.000", "000.000", "000.000");
        public string ProgramContent = "";
        public Dictionary<string, string> ProcessInfo = new Dictionary<string, string>();
        public CoordinatePos AxisLoad = new CoordinatePos("000.000", "000.000", "000.000", "000.000", "000.000");
        public string SpindleLoad = "";
        public Dictionary<string, string> GaugeValue = new Dictionary<string, string>();
        public string ModeSelect = "";
        public string ModeName = "";
        public string Prgnum = ""; //O
        public string Seqnum = ""; //N
        public List<string> Signals = new List<string>();
        // public int OilTempRaw { get; set; }
        // public string OilTempString { get; set; }

    }

    public class AlarmMsg
    {
        public AlarmMsg(string mid, string alarmID, string almMsg, string alarmID2)
        {
            mID = mid;
            AlarmID = alarmID;
            AlmMsg = almMsg;
            AlarmID2 = alarmID2;
        }

        public string mID = "";
        public string AlarmID = "";
        public string AlmMsg = "";
        public string AlarmID2 = "";
    }

}




