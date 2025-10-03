using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Resources;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TelerikWinFormsApp5.Dialogs.FileTransfer
{

    public partial class FormCreateFolder : Form
    {
        public string TargetPath { get; set; } = "";
        public ushort CNCHandle { get; set; } = 0;
        public string Side { get; set; } = "";

        public FormCreateFolder()
        {
            InitializeComponent();
        }

        void CreateFolder_NC(ushort libHndl, string path)
        {
            if (path.Last() != '/')
            {
                path += '/';
            }
            Focas1.focas_ret ret = (Focas1.focas_ret)Focas1.cnc_pdf_add(libHndl, path);
            if (ret != Focas1.EW_OK)
            {
                string err = Functions.FileTransfer.GetFileOperationErrMessage(libHndl, ret, Functions.FileTransfer.Operations.Add);
                MessageBox.Show(err);
            }
        }

        void CreateFolder_PC(string path)
        {
            string returnVal = Functions.FileTransfer.CreatePCFolder(path);
            if (returnVal != null)
            { MessageBox.Show(returnVal); }
        }

        private void textBox_TextChanged(object sender, EventArgs e)
        {
            button.Enabled = !string.IsNullOrWhiteSpace(textBox.Text);
        }

        private void button_Click(object sender, EventArgs e)
        {
            string path = Path.Combine(TargetPath, textBox.Text.Trim());
            switch (Side)
            {
                case "NC":
                    CreateFolder_NC(CNCHandle, path);
                    break;
                case "PC":
                    CreateFolder_PC(path);
                    break;
            }
            Close();
        }

        private void textBox_KeyPress(object sender, KeyPressEventArgs e)
        {
            char[] invalidChars = { '\\', '/', ':', '?', '\"', '<', '>', '|' };
            foreach (char c in invalidChars)
            {
                if (c.Equals(e.KeyChar))
                {
                    e.Handled = true;
                    ToolTip tt = new ToolTip();
                    ResourceManager rm = new ResourceManager(typeof(Resx.FileTransfer.Dialogs));
                    tt.Show(rm.GetString("invalidChars"), textBox, 5000);
                    return;
                }
            }
        }
    }
}
