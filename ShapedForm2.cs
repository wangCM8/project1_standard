using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;

namespace TelerikWinFormsApp5
{
    public partial class ShapedForm2 : Telerik.WinControls.UI.ShapedForm
    {
        public ShapedForm2()
        {
            InitializeComponent();

            
        }

        private void ShapedForm2_Load(object sender, EventArgs e)
        {

        }

        private void ShapedForm2_Click(object sender, EventArgs e)
        {
            RadForm2 radForm2 = new RadForm2();
            radForm2.ShowDialog();

            
        }
    }
}
