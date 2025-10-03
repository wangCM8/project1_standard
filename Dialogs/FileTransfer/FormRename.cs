using System;
using System.IO;
using System.Linq;
using System.Resources;
using System.Windows.Forms;

namespace TelerikWinFormsApp5.Dialogs.FileTransfer
{

    public partial class FormRename : Form
    {
        public string TargetPath { get; set; } = "";
        private string _item = "";
        private string _seperator = "";
        public string Item
        {
            get => _item + _seperator;
            set
            {
                if (value.Last() == '/' || value.Last() == '\\')
                {
                    _seperator = value.Last().ToString();
                    value = value.Remove(value.Length - 1);
                }
                _item = value;
                textBox_old.Text = value;
            }
        }
        public ushort CNCHandle { get; set; } = 0;
        public string Side { get; set; } = "";

        public FormRename()
        {
            InitializeComponent();
        }

        void Rename_NC(ushort cncHandle, string path, string newFileName)
        {
            Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_pdf_rename(cncHandle, path, newFileName);
            if (ret != Focas1.EW_OK)
            {
                string err = Functions.FileTransfer.GetFileOperationErrMessage(CNCHandle, ret, Functions.FileTransfer.Operations.Rename);
                throw new Exception(err);
            }
        }

        void Rename_PC(string oldName, string newName)
        {
            try
            {
                if (Directory.Exists(oldName))
                {
                    Directory.Move(oldName, newName);
                }
                else
                {
                    File.Move(oldName, newName);
                }
            }
            catch (Exception ex)
            {
                ResourceManager rm = new ResourceManager(typeof(Resx.FileTransfer.Dialogs));
                if (ex is IOException)
                {
                    throw new Exception(rm.GetString(ex.GetType().Name + "_rename"));
                }
                throw new Exception(rm.GetString(ex.GetType().Name));
            }
        }

        private void button_Click(object sender, EventArgs e)
        {
            try
            {
                string newName = textBox_new.Text.Trim();
                switch (Side)
                {
                    case "NC":
                        Rename_NC(CNCHandle, TargetPath + Item, newName);
                        break;
                    case "PC":
                        Rename_PC(Path.Combine(TargetPath, Item), Path.Combine(TargetPath, newName));
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            Close();
        }

        private void textBox_new_TextChanged(object sender, EventArgs e)
        {
            button.Enabled = !string.IsNullOrWhiteSpace(textBox_new.Text);
        }

        private void textBox_new_KeyPress(object sender, KeyPressEventArgs e)
        {
            char[] invalidChars = { '\\', '/', ':', '?', '\"', '<', '>', '|' };
            foreach (char c in invalidChars)
            {
                if (c.Equals(e.KeyChar))
                {
                    e.Handled = true;
                    ToolTip tt = new ToolTip();
                    ResourceManager rm = new ResourceManager(typeof(Resx.FileTransfer.Dialogs));
                    tt.Show(rm.GetString("invalidChars"), textBox_new, 5000);
                    return;
                }
            }
        }
    }
}
