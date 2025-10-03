using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TelerikWinFormsApp5
{
    public partial class WaitForm : Form
    {
        private Action _work;
        private Func<DataTable> _func;
        private Action<DataTable> _endWork;
        public WaitForm(Action work)
        {
            InitializeComponent();
            _work = work;
        }
        public WaitForm(Func<DataTable> func, Action<DataTable> endWork)
        {
            InitializeComponent();
            _func = func;
            _endWork = endWork;
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            backgroundWorker1.RunWorkerAsync();
            //Task.Run(_work).ContinueWith(t => { Close(); }, TaskScheduler.FromCurrentSynchronizationContext());
        }

        private void backgroundWorker1_DoWork(object sender, DoWorkEventArgs e)
        {
            _work?.Invoke();
            e.Result = _func?.Invoke();
        }

        private void backgroundWorker1_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            try
            {
                _endWork?.Invoke((DataTable)e.Result);
            }
            catch { }
            Close();
        }
    }
}
