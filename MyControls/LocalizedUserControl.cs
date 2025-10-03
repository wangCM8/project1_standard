using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TelerikWinFormsApp5.MyControls
{
    public partial class LocalizedUserControl : UserControl, INotifyPropertyChanged
    {
        public event EventHandler CultureChanged;
        public event PropertyChangedEventHandler PropertyChanged;
        protected List<Control> NotChangeLanguageControls = new List<Control>();

        protected void OnPropertyChanged([CallerMemberName]string prop = "")
        {
            PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(prop));
        }

        protected ComponentResourceManager rm;
        protected CultureInfo culture;
        public CultureInfo Culture
        {
            get { return culture; }
            set
            {
                if (!culture.Equals(value))
                {
                    ApplyResources(this, value);

                    culture = value;
                    OnCultureChanged();
                }
            }
        }

        public LocalizedUserControl()
        {
            rm = new ComponentResourceManager(GetType());
            culture = CultureInfo.CurrentUICulture;
        }

        private void ApplyResources(Control parent, CultureInfo culture)
        {
            rm.ApplyResources(parent, parent.Name, culture);

            parent.Controls.Cast<Control>()
                           .Where(ctl => !NotChangeLanguageControls.Contains(ctl))
                           .ToList()
                           .ForEach(ctl => ApplyResources(ctl, culture));
        }

        protected virtual void OnCultureChanged()
        {
            CultureChanged?.Invoke(this, EventArgs.Empty);
        }
    }
}
