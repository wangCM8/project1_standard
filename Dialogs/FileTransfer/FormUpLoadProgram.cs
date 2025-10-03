using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Newtonsoft.Json;

namespace TelerikWinFormsApp5.Dialogs.FileTransfer
{
    public partial class FormUploadProgram : Form
    {
        public string TargetPath { get; set; } = "";
        public string SourcePath { get; set; } = "";
        public ListViewItem[] Items { get; set; }
        public Dictionary<string, ListViewItem[]> ExistedItems { get; set; }
        public string IP { get; set; } = "";
        public string EventType { get; set; } = "";

        public FormUploadProgram()
        {
            InitializeComponent();
        }
        
        private void FormUpLoadProgram_Load(object sender, EventArgs e)
        {
            foreach (var item in Items)
            {
                switch (item.Tag.ToString())
                {
                    case "dir":
                        textBox_Items.Text = textBox_Items.Text.Length == 0 ? item.Text + "\\" : textBox_Items.Text + "\r\n" + item.Text + "\\";
                        break;
                    case "file":
                        textBox_Items.Text = textBox_Items.Text.Length == 0 ? item.Text : textBox_Items.Text + "\r\n" + item.Text;
                        break;
                    default:
                        textBox_Items.Text = textBox_Items.Text.Length == 0 ? item.Text : textBox_Items.Text + "\r\n" + item.Text;
                        break;
                }
            }
            Title.Text = TargetPath;
        }

        private void Upload_Click(object sender, EventArgs e)
        {
            FormResultUpload formResultUpLoad = new FormResultUpload
            {
                IP = IP,
                Items = Items,
                ExistedItems = ExistedItems,
                TargetPath = TargetPath,
                SourcePath = SourcePath,
                EventType = EventType,
                AllowOverwrite = !checkBox1.Checked,
                Cancelprocess = checkBox2.Checked,
                WithSubfolders = checkBox3.Checked
            };
            formResultUpLoad.ShowDialog();
            Close();
        }

        private void Cancel_Click(object sender, EventArgs e)
        {
            Close();
        }
    }
}
