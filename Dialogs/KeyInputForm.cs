using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using TelerikWinFormsApp5.Properties;

namespace TelerikWinFormsApp5.Dialogs
{
    public partial class KeyInputForm : Form
    {
        private RSACryptoServiceProvider _rsa;
        public new Point Location
        {
            set
            {
                base.Location = new Point(value.X + 2, value.Y + 30);
            }
        }

        public KeyInputForm()
        {
            InitializeComponent();
            CspParameters container = new CspParameters { KeyContainerName = "KafoKeyContainer" };
            _rsa = new RSACryptoServiceProvider(container);
            richTextBox1.Text = _rsa.ToXmlString(false);
        }

        private async void button_copy_Click(object sender, EventArgs e)
        {
            string text = string.IsNullOrEmpty(richTextBox1.SelectedText) ? richTextBox1.Text : richTextBox1.SelectedText;
            Clipboard.SetText(text);
            text = button_copy.Text;
            button_copy.Text = "✓";
            await Task.Run(() =>
            {
                Thread.Sleep(1000);
            });
            button_copy.Text = text;
        }

        private void button_ok_Click(object sender, EventArgs e)
        {
            try
            {
                // 可解密，再寫入
                _rsa.Decrypt(Convert.FromBase64String(richTextBox_key.Text), false);
                Settings.Default.MaxMachineNumber = richTextBox_key.Text;
                Settings.Default.Save();
                MessageBox.Show("驗證成功，機台數量上限已更新");
                Close();
            }
            catch
            {
                MessageBox.Show("金鑰錯誤");
            }
        }

        private void richTextBox_key_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
