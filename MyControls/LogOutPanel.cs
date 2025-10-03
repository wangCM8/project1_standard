using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TelerikWinFormsApp5.MyControls
{
    public partial class LogOutPanel : LocalizedUserControl
    {
        public Image UserImage { set => pictureBox.Image = value; }
        public string UserName { set => label_name.Text = value; }
        public event EventHandler LogOut;
        public LogOutPanel()
        {
            InitializeComponent();
            NotChangeLanguageControls.Add(label_name);
            NotChangeLanguageControls.Add(pictureBox);
        }
        private void OnLogOut()
        {
            EventHandler handler = LogOut;
            handler?.Invoke(this, EventArgs.Empty);
        }

        private void button_Click(object sender, EventArgs e)
        {
            Global.intStaffID = 0;
            Global.strName = null;
            Global.strPosition = null;
            for(int i = 0; i < User.AccessPermitted.Length; i++)
            { User.AccessPermitted[i] = false; }
            Global.strAccount = null;
            Global.strPassword = null;
            OnLogOut();
        }

        private void LogOutPanel_CultureChanged(object sender, EventArgs e)
        {
            // 因為有時候轉換完語言排版會跑掉所以新增此行
            Invalidate();
        }
    }
}
