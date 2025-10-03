using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Windows.Forms;

namespace TelerikWinFormsApp5
{
    public partial class ShapedForm1 : Telerik.WinControls.UI.ShapedForm
    {
        Image imageSplashScreen = Image.FromFile("Pictures/SplashScreen.png");

        public ShapedForm1()
        {
            InitializeComponent();

            pictureBox1.Image = imageSplashScreen;
        }
    }
}
