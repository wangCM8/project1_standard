using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Resources;
using System.Windows.Forms;
using TelerikWinFormsApp5.Resx.FileTransfer;
using static Focas1;
using static TelerikWinFormsApp5.Functions.FileTransfer;

namespace TelerikWinFormsApp5.Dialogs.FileTransfer
{
    public partial class FormResultUpload : Form
    {
        private ushort _libHndl = 0;
        private string _ip = "";
        public string IP
        {
            get => _ip;
            set
            {
                if (_ip != value)
                {
                    _ip = value;
                    focas_ret ret = (focas_ret)cnc_allclibhndl3(_ip, 8193, 1, out _libHndl);
                    if (ret != 0)
                    {
                        throw new Exception("GetLibHndlError");
                    }
                }
            }
        }
        public string EventType { get; set; } = "";
        public string TargetPath { get; set; } = "";
        public string SourcePath { get; set; } = "";
        public ListViewItem[] Items { get; set; }
        public Dictionary<string, ListViewItem[]> ExistedItems { get; set; }
        public bool AllowOverwrite { get; set; } = false;
        public bool Cancelprocess { get; set; } = false;
        public bool WithSubfolders { get; set; } = false;
        readonly string Success, Fail, Skip, Folder, File, Add, Overwrite;
        public FormResultUpload()
        {
            InitializeComponent();
            Success = label_success.Text;
            Fail = label_fail.Text;
            Skip = label_skip.Text;
            Folder = label_folder.Text;
            File = label_file.Text;
            ResourceManager rm = new ResourceManager(typeof(Resx.FileTransfer.Result));
            Add = rm.GetString("add");
            Overwrite = rm.GetString("overwrite");
        }

        private void FormResultUpload_FormClosing(object sender, FormClosingEventArgs e)
        {
            cnc_freelibhndl(_libHndl);
        }

        DataTable dt = new DataTable();
        private void FormResultUpLoad_Load(object sender, EventArgs e)
        {
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Type", typeof(string));
            dt.Columns.Add("Process", typeof(string));
            dt.Columns.Add("Result", typeof(string));
            dt.Columns.Add("ErrorMessage", typeof(string));

            string fileName;
            switch (EventType)
            {
                case "PCtoNC":
                    LoopThroughItems_pc();
                    break;
                case "NCtoPC":
                    LoopThroughItems_nc();
                    break;
            }

            dataGridView.AutoGenerateColumns = false;
            dataGridView.DataSource = dt;
            dataGridView.Columns[0].DataPropertyName = "Name";
            dataGridView.Columns[1].DataPropertyName = "Type";
            dataGridView.Columns[2].DataPropertyName = "Process";
            dataGridView.Columns[3].DataPropertyName = "Result";
            dataGridView.Columns[4].DataPropertyName = "ErrorMessage";
            dataGridView.AutoResizeColumns();

            textBox_folder_success.Text = dt.Select($"Result = '{Success}' AND Type = '{Folder}'").Length.ToString();
            textBox_file_success.Text = dt.Select($"Result = '{Success}' AND Type = '{File}'").Length.ToString();
            textBox_folder_fail.Text = dt.Select($"Result = '{Fail}' AND Type = '{Folder}'").Length.ToString();
            textBox_file_fail.Text = dt.Select($"Result = '{Fail}' AND Type = '{File}'").Length.ToString();
            textBox_folder_skip.Text = dt.Select($"Result = '{Skip}' AND Type = '{Folder}'").Length.ToString();
            textBox_file_skip.Text = dt.Select($"Result = '{Skip}' AND Type = '{File}'").Length.ToString();
        }

        private void LoopThroughItems_pc()
        {
            ListViewItem item;
            string type; // "dir" or "file"
            string name, targetPath;
            ItemTypes itemType;
            for (int i = 0; i < Items.Length; i++)
            {
                item = Items[i];
                name = item.Text;
                type = item.Tag.ToString();
                itemType = type == "dir" ? ItemTypes.Folder : ItemTypes.File;
                targetPath = TargetPath + name;
                try
                {
                    ListViewItem a = null;
                    try
                    {
                        a = ExistedItems[type].First(o => o.Text == item.Text);
                    }
                    catch
                    { }
                    if (a != null)
                    {
                        if (AllowOverwrite)
                        {
                            try
                            {
                                DeleteNCItem(_libHndl, targetPath, itemType);
                            }
                            catch (Exception ex)
                            {
                                AddFailDataRow(name, type == "dir" ? Folder : File, Overwrite, ex.Message);
                                return;
                            }
                            PCtoNC(Path.Combine(SourcePath, name), name, itemType, Overwrite);
                        }
                        else
                        {
                            type = type == "dir" ? Folder : File;
                            AddNewDataRow(name, type, "--", Skip, null);
                        }
                    }
                    else
                    {
                        PCtoNC(Path.Combine(SourcePath, name), name, itemType, Add);
                    }
                }
                catch (Exception ex)
                {
                    // 列出所有取消項目
                    if (ex.Message == "ProcessInterrupted")
                    {
                        ResourceManager rm = new ResourceManager(typeof(Result));
                        for (int j = i + 1; j < Items.Length; j++)
                        {
                            type = Items[j].Tag.ToString() == "dir" ? Folder : File;
                            AddNewDataRow(Items[j].Text, type, "--", "--", rm.GetString("canceled"));
                        }
                        break;
                    }
                }
            }

        }

        private void LoopThroughItems_nc()
        {
            ItemTypes type;
            string name, ncPath;
            foreach (ListViewItem item in Items)
            {
                type = ItemTypes.File;
                name = item.Text;
                ncPath = Path.Combine(SourcePath, name);
                if (item.ImageIndex == 0)
                {
                    type = ItemTypes.Folder;
                    ncPath += "/";
                }
                NCtoPC(ncPath, Path.Combine(TargetPath, name), type);
            }
        }

        void AddNewDataRow(string name, string type, string process, string result, string errMsg = "")
        {
            DataRow dr = dt.NewRow();
            dr["Name"] = name;
            dr["Type"] = type;
            dr["Process"] = process;
            dr["Result"] = result;
            dr["ErrorMessage"] = errMsg;
            dt.Rows.Add(dr);
        }

        /// <summary>
        /// 新增失敗的datarow + 決定是否要中斷之後的所有傳輸程序
        /// </summary>
        /// <param name="item"></param>
        /// <param name="type"></param>
        /// <param name="process"></param>
        /// <param name="err"></param>
        /// <exception cref="Exception"></exception>
        void AddFailDataRow(string item, string type, string process, string err)
        {
            AddNewDataRow(item, type, process, Fail, err);
            if (Cancelprocess)
            {
                ResourceManager rm = new ResourceManager(typeof(Result));
                string cancelMsg = rm.GetString("cancelProcess");
                dt.Rows[dt.Rows.Count - 1]["ErrorMessage"] = dt.Rows[dt.Rows.Count - 1]["ErrorMessage"].ToString() + cancelMsg;
                throw new Exception("ProcessInterrupted");
            }
        }

        /// <summary>
        /// 
        /// </summary>
        /// <param name="source">來源位址</param>
        /// <param name="item">項目，可以是資料夾或檔案</param>
        /// <param name="itemType">資料夾或檔案</param>
        /// <param name="process">新增或覆蓋</param>
        /// <exception cref="Exception">
        /// 程式檔案內容格式有誤且使用者勾選了如果出錯就直接取消傳輸，所以此
        /// 例外出現的時候應該要把其他剩下未傳輸的項目列出來。
        /// </exception>
        void PCtoNC(string source, string item, ItemTypes itemType, string process)
        {
            ResourceManager rm = new ResourceManager(typeof(Result));
            string targetPath = TargetPath + item;
            if (itemType == ItemTypes.Folder && item.Last() != '/')
            {
                targetPath += "/";
            }
            string type = itemType == ItemTypes.Folder ? Folder : File;

            void AddFailDataRow_express(string err)
            {
                AddFailDataRow(item, type, process, err);
            }

            if (itemType == ItemTypes.Folder)
            {
                focas_ret ret = (focas_ret)cnc_pdf_add(_libHndl, targetPath.ToCharArray());
                if (ret != EW_OK)
                {
                    AddFailDataRow_express(GetFileOperationErrMessage(_libHndl, ret, Operations.Add));
                    return;
                }
                AddNewDataRow(item, type, process, Success);
                DirectoryInfo sourceFolder = new DirectoryInfo(source);
                DirectoryInfo[] subfolders = sourceFolder.GetDirectories();
                FileInfo[] files = sourceFolder.GetFiles();
                try
                {
                    ExecuteTransfer(files, ItemTypes.File);
                }
                catch
                {
                    ListNoExecteItems(subfolders, 0);
                    throw;
                }
                if (WithSubfolders)
                {
                    ExecuteTransfer(subfolders, ItemTypes.Folder);
                }

                void ExecuteTransfer(FileSystemInfo[] pcItems, ItemTypes dataType)
                {
                    string pcItem;
                    for (int i = 0; i < pcItems.Length; i++)
                    {
                        pcItem = pcItems[i].Name;
                        try
                        {
                            PCtoNC(Path.Combine(source, pcItem), item + "/" + pcItem, dataType, Add);
                        }
                        catch
                        {
                            ListNoExecteItems(pcItems, i + 1);
                            throw;
                        }
                    }
                }
                void ListNoExecteItems(FileSystemInfo[] pcItems, int startIndex)
                {
                    string dataType = pcItems[0].GetType() == typeof(DirectoryInfo) ? Folder : File;
                    for (int i = startIndex; i < pcItems.Length; i++)
                    {
                        AddNewDataRow(item + "/" + pcItems[i], dataType, "--", rm.GetString("canceled"));
                    }
                }
            }
            else if (itemType == ItemTypes.File)
            {
                string text;
                #region 驗證檔案格式
                try
                {
                    text = System.IO.File.ReadAllText(source);
                    if (text.IndexOf("%\nO") != 0 && text.IndexOf("O") != 0 && text.IndexOf("%\r\nO") != 0)
                    {
                        AddFailDataRow_express(rm.GetString("fileNameFormatError"));
                        return;
                    }
                }
                catch (FileNotFoundException)
                {
                    AddFailDataRow_express(rm.GetString("fileNotFountError"));
                    return;
                }
                #endregion
                #region 處理檔案內容格式
                string[] SpiltArray = text.Split(new string[] { "\r\n" }, StringSplitOptions.None);
                int j = 0;
                foreach (string word in SpiltArray)
                {
                    string lineStr = word;
                    if (lineStr.Length % 2 != 0)
                    {
                        lineStr += " ";
                        SpiltArray[j] = lineStr;
                    }
                    j++;
                }

                text = string.Join("\r\n", SpiltArray);

                text = "\n" + text.Replace("%", "") + "\n%";
                #endregion
                focas_ret ret = (focas_ret)cnc_dwnstart4(_libHndl, 0, Path.GetDirectoryName(targetPath).Replace("\\", "/"));
                if (ret != EW_OK)
                {
                    string result = "";
                    switch (ret.ToString())
                    {
                        case "EW_BUSY":
                            result = rm.GetString("busyError");
                            break;
                        case "EW_ATTRIB":
                            result = rm.GetString("attributeError");
                            break;
                        case "EW_DATA":
                            result = rm.GetString("wrongFolderNameError");
                            break;
                        case "EW_PARAM":
                            result = rm.GetString("paramError");
                            break;
                        case "EW_REJECT":
                            result = rm.GetString("exeDeniedError");
                            break;
                        case "EW_ALARM":
                            result = rm.GetString("alarmStateError");
                            break;
                    }
                    AddFailDataRow_express(result);
                    return;
                }

                int len = text.Length;
                int n = len;
                char[] prg = text.ToCharArray();
                while (len > 0)
                {
                    string program = new string(prg);
                    ret = (focas_ret)cnc_download4(_libHndl, ref n, prg);
                    if (ret == EW_OK)
                    {
                        len -= n;
                        program = program.Substring(n);
                        prg = program.ToCharArray();
                    }
                    else
                    {
                        cnc_dwnend4(_libHndl);
                        // 刪除已建立的檔案
                        try
                        {
                            DeleteNCItem(_libHndl, targetPath, itemType);
                            AddFailDataRow_express(rm.GetString("processError_wellDeleted"));
                        }
                        catch
                        {
                            // 出錯的檔案未被正確刪除
                            AddFailDataRow_express(rm.GetString("processError_failDeleted"));
                        }
                        break;
                    }
                }
                cnc_dwnend4(_libHndl);
                AddNewDataRow(item, type, process, Success);
            }
            #region 心得
            //try
            //{
            //    DataRow dr = dt.NewRow();
            //    if (itemType == "dir")
            //    {
            //        #region 在NC端建立當前層級的資料夾
            //         path = Path.Combine(target, item);
            //        if (path.Last() != '/')
            //        {
            //            path += "/";
            //        }
            //        focas_ret ret = (focas_ret)cnc_pdf_add(CNCHandle, path.ToCharArray());
            //        string errorMsg = "";
            //        if (ret != EW_OK)
            //        {
            //            string file = path.Split('/').Last();
            //            ODBERR oDBERR = new ODBERR();
            //            cnc_getdtailerr(CNCHandle, oDBERR);
            //            // 資料夾已存在，可能是"略過"或"覆寫失敗或成功"
            //            if (oDBERR.err_no == 4)
            //            {
            //                if (AllowOverwrite) // 覆寫
            //                {
            //                    string delResult = DeleteNCItem(path);
            //                    if (delResult != null)
            //                    {
            //                        AddNewDataRow(file, Folder, Overwrite, Fail, delResult);
            //                        return;
            //                    }
            //                    // 因為要新增資料夾
            //                    PCtoCNC(source, target, item, itemType);
            //                }
            //                else // 略過
            //                {
            //                    AddNewDataRow(file, Folder, "--", Skip, null);
            //                    return;
            //                }
            //            }
            //            else // 資料夾已存在之外的錯誤
            //            {
            //                AddNewDataRow(file, Folder, Add, Fail, GetFocasErrMessage(ret, "add") + "\r\n" + rm.GetString("noBelowDataCopied"));
            //                return;
            //            }
            //        }
            //        #endregion
            //        // 建立資料夾成功時，才繼續複製其底下的東西
            //        #region 複製資料夾底下的資料
            //        // 抓PC資料夾底下的檔案或是資料夾
            //        DirectoryInfo sourceFolder;
            //        DirectoryInfo[] subfolders = null;
            //        FileInfo[] files = null;
            //        try
            //        {
            //            sourceFolder = new DirectoryInfo(source);
            //            subfolders = sourceFolder.GetDirectories();
            //            files = sourceFolder.GetFiles();
            //        }
            //        /* todo */
            //        catch (Exception ex)
            //        {
            //            LogRecorder.WriteLog("PCtoCNCfile:" + ex.Message);
            //        }
            //        if (WithSubfolders)
            //        {
            //            foreach (DirectoryInfo subfolder in subfolders)
            //            {
            //                PCtoCNC(Path.Combine(source, subfolder.Name), target + item + "/", subfolder.Name, "dir");
            //            }
            //        }
            //        foreach (FileInfo file in files)
            //        {
            //            PCtoCNC(Path.Combine(source, file.Name), target + item, file.Name, "file");
            //        }
            //        #endregion
            //    }
            //    else if (itemType == "file")
            //    {
            //        string process = "New";
            //        string ErrorMsg = "";
            //        string text = System.IO.File.ReadAllText(source);

            //        if (target.Last() != '/')
            //        {
            //            target += "/";
            //        }
            //        #region 檔案格式錯誤

            //        #endregion
            //        string result = "";

            //        if (AllowOverwrite)
            //        {
            //            //result = CNCdeletefile(ncPath + item);

            //            if (!string.IsNullOrWhiteSpace(result))
            //            {
            //                Global.stringDisplayDic.TryGetValue("_page5_string120", out string stringValue120_1); // 新增
            //                                                                                                      //process = "New";// language
            //                process = stringValue120_1;
            //                Global.stringDisplayDic.TryGetValue("_page5_string46", out stringValue); // 找不到指定的文件夾
            //                if (result == stringValue)// language
            //                {
            //                    result = "";
            //                }
            //            }
            //            else
            //            {
            //                Global.stringDisplayDic.TryGetValue("_page5_string121", out string stringValue121_1);// 複寫
            //                                                                                                     //process = "Overwrite";// language
            //                process = stringValue121_1;
            //            }

            //            if (!string.IsNullOrWhiteSpace(result))
            //            {
            //                Global.stringDisplayDic.TryGetValue("_page5_string111", out string stringValue111_2); //程式
            //                Global.stringDisplayDic.TryGetValue("_page5_string130", out string stringValue130_2); //失敗
            //                Global.stringDisplayDic.TryGetValue("_page5_string131", out string stringValue131_2); //成功

            //                //MessageBox.Show(result);
            //                dr = dt.NewRow();
            //                dr["Name"] = (target + item).Replace(TargetPath, "");// language
            //                                                                     //dr["Type"] = "Program";// language
            //                dr["Type"] = stringValue111_2;
            //                dr["Process"] = process;// language
            //                                        //dr["Result"] = result.Length > 0 ? "Failure" : "Success";// language
            //                dr["Result"] = result.Length > 0 ? stringValue130_2 : stringValue131_2;// language
            //                dr["ErrorMessage"] = result;// language
            //                dt.Rows.Add(dr);
            //                if (Cancelprocess)
            //                {
            //                    Global.stringDisplayDic.TryGetValue("_page5_string34", out stringValue); // 產生錯誤
            //                    throw new Exception(stringValue);
            //                }
            //                return;
            //            }
            //        }


            //        //TV Check
            //        string[] SpiltArray = text.Split(new string[] { "\r\n" }, StringSplitOptions.None);
            //        int j = 0;
            //        /* todo: restore */
            //        //foreach (string item in SpiltArray)
            //        //{
            //        //    string lineStr = item;
            //        //    if (lineStr.Length % 2 != 0)
            //        //    {
            //        //        lineStr = lineStr + " ";
            //        //        SpiltArray[j] = lineStr;
            //        //    }
            //        //    j++;
            //        //}

            //        text = string.Join("\r\n", SpiltArray);

            //        text = "\n" + text.Replace("%", "") + "\n%";

            //        int len, n;
            //        //short ret;
            //        ret = (focas_ret)cnc_dwnstart4(CNCHandle, 0, target);

            //        if (ret != EW_OK)
            //            return;


            //        int startPos = 0;
            //        len = text.Length; // ?? if len > 1280
            //        while (len > 0)
            //        {
            //            char[] prg = new char[1280];
            //            //readText.CopyTo(startPos, prg, 0, len);
            //            text.CopyTo(startPos, prg, 0, len > 1280 ? 1280 : len);

            //            //n = len;
            //            n = len > 1280 ? 1280 : len;
            //            ret = (focas_ret)cnc_download4(CNCHandle, ref n, prg);
            //            if (ret == focas_ret.EW_BUFFER)
            //            {
            //                continue;
            //            }
            //            if (ret == EW_OK)
            //            {
            //                startPos += n;
            //                len -= n;
            //            }
            //            if (ret != EW_OK)
            //            {
            //                break;
            //            }
            //        }
            //        ret = (focas_ret)cnc_dwnend4(CNCHandle);

            //        switch (ret.ToString())
            //        {
            //            case "EW_OK":
            //                break;
            //            case "EW_FUNC":
            //                Global.stringDisplayDic.TryGetValue("_page5_string35", out stringValue); // 211216
            //                                                                                         //ErrorMsg = "cnc_dwnstart4函數尚未執行";// language
            //                ErrorMsg = stringValue;
            //                break;
            //            case "EW_DATA":
            //                ODBERR oDBERR = new ODBERR();
            //                cnc_getdtailerr(CNCHandle, oDBERR);
            //                switch (oDBERR.err_no)
            //                {
            //                    case 1:
            //                        Global.stringDisplayDic.TryGetValue("_page5_string36", out stringValue); // 211216
            //                                                                                                 //ErrorMsg = "檢測到 NC 程序無法使用的字符";// language
            //                        ErrorMsg = stringValue;
            //                        break;
            //                    case 2:
            //                        Global.stringDisplayDic.TryGetValue("_page5_string37", out stringValue); // 211216
            //                                                                                                 //ErrorMsg = "當 TV check 有效時，檢測到包含奇數個字符";// language
            //                        ErrorMsg = stringValue;
            //                        break;
            //                    case 3:
            //                        Global.stringDisplayDic.TryGetValue("_page5_string38", out stringValue); // 211216
            //                                                                                                 //ErrorMsg = "註冊的程序數已滿";// language
            //                        ErrorMsg = stringValue;
            //                        break;
            //                    case 4:
            //                        Global.stringDisplayDic.TryGetValue("_page5_string39", out stringValue); // 211216
            //                                                                                                 //ErrorMsg = "已經註冊了相同的程序編號";// language
            //                        ErrorMsg = stringValue;
            //                        break;
            //                    case 5:
            //                        Global.stringDisplayDic.TryGetValue("_page5_string40", out stringValue); // 211216
            //                                                                                                 //ErrorMsg = "在 CNC 上選擇相同的程序號";// language
            //                        ErrorMsg = stringValue;
            //                        break;
            //                }
            //                break;
            //            case "EW_PROT":
            //                Global.stringDisplayDic.TryGetValue("_page5_string41", out stringValue); // 211216
            //                                                                                         //ErrorMsg = "CNC 側寫保護";// language
            //                ErrorMsg = stringValue;
            //                break;
            //            case "EW_OVRFLOW":
            //                Global.stringDisplayDic.TryGetValue("_page5_string42", out stringValue); // 211216
            //                                                                                         //ErrorMsg = "內存溢出";// language
            //                ErrorMsg = stringValue;
            //                break;
            //            case "EW_REJECT":
            //                Global.stringDisplayDic.TryGetValue("_page5_string43", out stringValue); // 211216
            //                                                                                         //ErrorMsg = "CNC 執行被拒絕";// language
            //                ErrorMsg = stringValue;
            //                break;
            //            case "EW_ALARM":
            //                Global.stringDisplayDic.TryGetValue("_page5_string44", out stringValue); // 211216
            //                                                                                         //ErrorMsg = "報警狀態";// language
            //                ErrorMsg = stringValue;
            //                break;
            //            default:
            //                ErrorMsg = ret.ToString();
            //                break;
            //        }

            //        Global.stringDisplayDic.TryGetValue("_page5_string111", out string stringValue111_3);
            //        Global.stringDisplayDic.TryGetValue("_page5_string130", out string stringValue130_3);
            //        Global.stringDisplayDic.TryGetValue("_page5_string131", out string stringValue131_3);

            //        dr = dt.NewRow();
            //        dr["Name"] = (target + item).Replace(TargetPath, "");// language
            //        dr["Type"] = stringValue111_3;
            //        dr["Process"] = process;
            //        dr["Result"] = result.Length > 0 ? stringValue130_3 : stringValue131_3;// language
            //        dr["ErrorMessage"] = ErrorMsg;// language
            //        dt.Rows.Add(dr);
            //    }
            //}
            //catch (Exception ex)
            //{
            //    if (ex.Message == "ProcessInterrupted")
            //    {
            //        throw;
            //    }
            //}
            #endregion
        }

        void NCtoPC(string ncPath, string pcPath, ItemTypes itemType)
        {
            DataRow dr;
            const short BUFSIZE = 1280;
            char[] data = new char[BUFSIZE + 1];
            ResourceManager rm = new ResourceManager(typeof(Result));

            int len;
            dr = dt.NewRow();
            dr["Name"] = pcPath.Split('\\').Last();
            dr["Type"] = itemType == ItemTypes.Folder ? Folder : File;
            switch (itemType)
            {
                case ItemTypes.Folder:
                    #region PC新增空資料夾
                    if (!Directory.Exists(pcPath))
                    {
                        dr["Process"] = Add;
                        CreateFolder(false);
                    }
                    else
                    {
                        if (AllowOverwrite)
                        {
                            dr["Process"] = Overwrite;
                            CreateFolder(true);
                        }
                        else
                        {
                            dr["Process"] = "--";
                            dr["Result"] = Skip;
                            dt.Rows.Add(dr);
                            return;
                        }
                    }
                    void CreateFolder(bool folderExists)
                    {
                        try
                        {
                            if (folderExists)
                            {
                                Directory.Delete(pcPath, true);
                            }
                            Directory.CreateDirectory(pcPath + "\\");
                            dr["Result"] = Success;
                        }
                        catch (Exception ex)
                        {
                            dr["Result"] = Fail;
                            dr["ErrorMessage"] = ex.Message;
                        }
                    }
                    dt.Rows.Add(dr);
                    #endregion

                    char[] dir = new char[212];
                    ncPath.ToCharArray().CopyTo(dir, 0);
                    ODBPDFNFIL oDBPDFNFIL = new ODBPDFNFIL();
                    // 取得NC資料夾下的檔案數量
                    focas_ret ret = (focas_ret)cnc_rdpdf_subdirn(_libHndl, dir, oDBPDFNFIL);
                    if (ret != EW_OK)
                    {
                        /* todo: 需要throw new exception? */
                        cnc_freelibhndl(_libHndl);
                        return;
                    }
                    string endChar = "";
                    for (short i = 0; i < oDBPDFNFIL.dir_num + oDBPDFNFIL.file_num; i++)
                    {
                        IDBPDFADIR input = new IDBPDFADIR
                        {
                            path = ncPath,
                            size_kind = 0,
                            type = 0,
                            req_num = i// (short)i;
                        };
                        ODBPDFADIR output = new ODBPDFADIR();
                        short num_prog = 1;

                        // 取得NC資料夾下的檔案+資料夾
                        ret = (focas_ret)cnc_rdpdf_alldir(_libHndl, ref num_prog, input, output);
                        if (ret == EW_OK)
                        {
                            ItemTypes type = ItemTypes.File;
                            if (output.data_kind == 0) // folder
                            {
                                if (!WithSubfolders)
                                { continue; }
                                endChar = "/";
                                type = ItemTypes.Folder;
                            }
                            string subfolder = output.d_f;
                            NCtoPC(ncPath + subfolder + endChar, Path.Combine(pcPath, subfolder), type);
                        }
                    }
                    return;
                case ItemTypes.File:
                    if (!System.IO.File.Exists(pcPath))
                    {
                        dr["Process"] = Add;
                    }
                    else
                    {
                        if (AllowOverwrite)
                        {
                            dr["Process"] = Overwrite;
                            System.IO.File.Delete(pcPath);
                        }
                        else
                        {
                            dr["Process"] = "--";
                            dr["Result"] = Skip;
                            dt.Rows.Add(dr);
                            return;
                        }
                    }
                    string result = Success;
                    ret = (focas_ret)cnc_upstart4(_libHndl, 0, ncPath);
                    if (ret != EW_OK)
                    {
                        cnc_freelibhndl(_libHndl);
                        return;
                    }

                    FileInfo fileInfo = new FileInfo(pcPath);
                    using (StreamWriter streamWriter = fileInfo.CreateText())
                    {
                        do
                        {
                            len = BUFSIZE;
                            ret = (focas_ret)cnc_upload4(_libHndl, ref len, data);
                            if (ret == focas_ret.EW_BUFFER)// 因為cnc_upload4自己的機制，第一次時都會回傳EW_BUFFER
                            {
                                continue;
                            }
                            if (ret == EW_OK)
                            {
                                data[len] = '\0';
                                string strbuf = new string(data);
                                streamWriter.Flush();
                                streamWriter.Write(strbuf.TrimEnd('\0'));
                            }
                            if (data[len - 1] == '%')
                            {
                                break;
                            }
                        } while ((ret == EW_OK) || (ret == focas_ret.EW_BUFFER));
                        if (ret != EW_OK)
                        {
                            result = Fail;
                            string errorMsg = rm.GetString(Enum.GetName(typeof(focas_ret), ret));
                            dr["ErrorMessage"] = errorMsg;
                        }
                        ret = (focas_ret)cnc_upend4(_libHndl);
                    }
                    dr["Result"] = result;
                    dt.Rows.Add(dr);
                    break;
            }
        }

        private void OK_Click(object sender, EventArgs e)
        {
            Close();
        }
    }
}
