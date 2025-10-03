using MachineControlsLib;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Windows.Forms;
using TelerikWinFormsApp5.Functions;
using System.Linq;

namespace TelerikWinFormsApp5.Dialogs.Statistics
{
    public partial class PerformanceExpectedQuantityForm : Form
    {
        public class ExpectedQuantity
        {
            public string Name { get; set; }
            public int Quantity { get; set; } = 0;
            public ExpectedQuantity(string name)
            {
                Name = name;
            }
        }
        public ExpectedQuantity[] ExpectedQuantities;
        public PerformanceExpectedQuantityForm(List<string> names)
        {
            InitializeComponent();
            int count = names.Count;
            ExpectedQuantities = new ExpectedQuantity[count];
            for (int i = 0; i < count; i++)
            {
                ExpectedQuantities[i] = new ExpectedQuantity(names[i]);
                PerformanceExpectedQuantitySettingSet set = new PerformanceExpectedQuantitySettingSet(names[i]
                    , Performance.ExpectedQuantitiesByName[names[i]]);

                BindingSource bs = new BindingSource(ExpectedQuantities, null)
                { Position = i };
                // Target: set的Quantity; Source: ExpectedQuantities的Quantity
                // OnPropertyChanged時是source的值會被改變
                set.DataBindings.Add(new Binding("Quantity", bs, "Quantity", false, DataSourceUpdateMode.OnPropertyChanged));
                flowLayoutPanel1.Controls.Add(set);
            }
        }

        private void buttonOK_Click(object sender, EventArgs e)
        {
            buttonOK.Focus();
            Performance.ExpectedQuantitiesByName = ExpectedQuantities.ToDictionary(x => x.Name, x => x.Quantity);
            Close();
        }
    }
}
