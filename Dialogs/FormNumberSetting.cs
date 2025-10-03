using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;
using Telerik.WinControls;
using TelerikWinFormsApp5.Dialogs;
using TelerikWinFormsApp5.Properties;

namespace TelerikWinFormsApp5.Dialogs
{
    public partial class FormNumberSetting : Telerik.WinControls.UI.RadForm
    {
        private RSACryptoServiceProvider _rsa;
        public FormNumberSetting()
        {
            InitializeComponent();
            int x = (SystemInformation.WorkingArea.Width - Size.Width) / 2;
            int y = (SystemInformation.WorkingArea.Height - Size.Height) / 2;
            StartPosition = FormStartPosition.Manual;
            Location = new Point(x, y);

            _rsa = new RSACryptoServiceProvider(new CspParameters { KeyContainerName = "KafoKeyContainer" });
            Settings.Default.PropertyChanged += App_PropertyChanged;
            SetMaxMachineNumber();
        }

        private void App_PropertyChanged(object sender, PropertyChangedEventArgs e)
        {
            SetMaxMachineNumber();
        }

        private void SetMaxMachineNumber()
        {
            string num = "8";
            try
            {
                num = Encoding.UTF8.GetString(_rsa.Decrypt(Convert.FromBase64String(Settings.Default.MaxMachineNumber), false));
            }
            catch
            {                
                Settings.Default.PropertyChanged -= App_PropertyChanged;
                string pk = _rsa.ToXmlString(false);
                var rsa = new RSACryptoServiceProvider();
                rsa.FromXmlString(pk);
                string encryptedData = Convert.ToBase64String(rsa.Encrypt(Encoding.UTF8.GetBytes(num), false));
                Settings.Default.MaxMachineNumber = encryptedData;
                Settings.Default.Save();
                Settings.Default.PropertyChanged += App_PropertyChanged;
            }
            numericUpDown1.Maximum = Convert.ToInt32(num);
        }

        int number = 0;
        public int MachineCount { get => number; set => number = value; }
        public int MaxMachineNumber { get => Convert.ToInt32(numericUpDown1.Maximum); }
        private void sureButton_Click(object sender, EventArgs e)
        {
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Number");
            foreach (XmlNode node in xmlNodeList)
            {
                node.SelectSingleNode("no").InnerText = "";
                node.SelectSingleNode("no").InnerText = numericUpDown1.Value.ToString();
                xmlDoc.Save("xml/XMLParameters.xml");
                MachineCount = int.Parse(node.SelectSingleNode("no").InnerText);
            }
            // 更新資料庫紀錄的機台數量
            Task.Run(() =>
            {
                using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
                {
                    conn.Open();

                    string cmdText = $@"
IF EXISTS (SELECT 1 FROM AppSetting WHERE Item = 'MachineNumber')
    UPDATE AppSetting SET Data = '{numericUpDown1.Value}' WHERE Item = 'MachineNumber';
ELSE
    INSERT INTO AppSetting (Item, Data) VALUES ('MachineNumber', '{numericUpDown1.Value}');
";
                    using (SqlCommand cmd = new SqlCommand(cmdText, conn))
                    {
                        cmd.ExecuteNonQuery();
                    }
                }
            });

        }

        private void cancelButton_Click(object sender, EventArgs e)
        {
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Number");
            foreach (XmlNode node in xmlNodeList)
            {
                xmlDoc.Save("xml/XMLParameters.xml");
                MachineCount = int.Parse(node.SelectSingleNode("no").InnerText);
            }
        }

        private void RadForm3_Load(object sender, EventArgs e)
        {
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Language");
            foreach (XmlNode node in xmlNodeList)
            {
                xmlDoc.Save("xml/XMLParameters.xml");
            }
            //LanguageUpdate();
        }

        private void RadForm3_FormClosing(object sender, FormClosingEventArgs e)
        {
            XmlDocument xmlDoc = new XmlDocument();
            xmlDoc.Load("xml/XMLParameters.xml");
            XmlNodeList xmlNodeList = xmlDoc.SelectNodes("/Parameters/Number");
            foreach (XmlNode node in xmlNodeList)
            {
                xmlDoc.Save("xml/XMLParameters.xml");
                MachineCount = int.Parse(node.SelectSingleNode("no").InnerText);
            }
        }

        private void button_setting_Click(object sender, EventArgs e)
        {
            KeyInputForm form = new KeyInputForm { Location = Location };
            form.ShowDialog();
        }
    }
}
