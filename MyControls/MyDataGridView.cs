using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace TelerikWinFormsApp5.MyControls
{
    internal class MyDataGridView : DataGridView
    {
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Enter)
            {
                if (CurrentCell.ColumnIndex < ColumnCount - 1)
                {
                    CurrentCell = this[CurrentCell.ColumnIndex + 1, CurrentCell.RowIndex];
                }
                else
                {
                    try
                    {
                        CurrentCell = this[0, CurrentCell.RowIndex + 1];
                    }
                    // 如果新增列的驗證沒有通過，會出現超出索引的錯誤
                    // 這時只需維持在原本的cell就好
                    catch { }
                }
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }
    }
}
