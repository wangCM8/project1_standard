
namespace TelerikWinFormsApp5.Dialogs.FileTransfer
{
    partial class FormResultUpload
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FormResultUpload));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            this.dataGridView = new System.Windows.Forms.DataGridView();
            this.ColumnName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ColumnType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ColumnProcess = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ColumnResult = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ColumnNote = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.label_success = new System.Windows.Forms.Label();
            this.label_fail = new System.Windows.Forms.Label();
            this.label_skip = new System.Windows.Forms.Label();
            this.textBox_folder_success = new System.Windows.Forms.TextBox();
            this.textBox_file_success = new System.Windows.Forms.TextBox();
            this.textBox_folder_fail = new System.Windows.Forms.TextBox();
            this.textBox_file_fail = new System.Windows.Forms.TextBox();
            this.textBox_folder_skip = new System.Windows.Forms.TextBox();
            this.textBox_file_skip = new System.Windows.Forms.TextBox();
            this.label_folder = new System.Windows.Forms.Label();
            this.label_file = new System.Windows.Forms.Label();
            this.OK = new System.Windows.Forms.Button();
            this.tableLayoutPanel1 = new System.Windows.Forms.TableLayoutPanel();
            this.tableLayoutPanel2 = new System.Windows.Forms.TableLayoutPanel();
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView)).BeginInit();
            this.tableLayoutPanel1.SuspendLayout();
            this.tableLayoutPanel2.SuspendLayout();
            this.SuspendLayout();
            // 
            // dataGridView
            // 
            this.dataGridView.AllowUserToAddRows = false;
            this.dataGridView.AllowUserToDeleteRows = false;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("微軟正黑體", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(136)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridView.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.dataGridView.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dataGridView.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.ColumnName,
            this.ColumnType,
            this.ColumnProcess,
            this.ColumnResult,
            this.ColumnNote});
            this.tableLayoutPanel2.SetColumnSpan(this.dataGridView, 2);
            resources.ApplyResources(this.dataGridView, "dataGridView");
            this.dataGridView.Name = "dataGridView";
            this.dataGridView.ReadOnly = true;
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle7.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle7.Font = new System.Drawing.Font("微軟正黑體", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(136)));
            dataGridViewCellStyle7.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle7.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle7.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle7.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.dataGridView.RowHeadersDefaultCellStyle = dataGridViewCellStyle7;
            this.dataGridView.RowHeadersVisible = false;
            this.dataGridView.RowTemplate.Height = 27;
            // 
            // ColumnName
            // 
            dataGridViewCellStyle2.Font = new System.Drawing.Font("微軟正黑體", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(136)));
            this.ColumnName.DefaultCellStyle = dataGridViewCellStyle2;
            resources.ApplyResources(this.ColumnName, "ColumnName");
            this.ColumnName.Name = "ColumnName";
            this.ColumnName.ReadOnly = true;
            // 
            // ColumnType
            // 
            dataGridViewCellStyle3.Font = new System.Drawing.Font("微軟正黑體", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(136)));
            this.ColumnType.DefaultCellStyle = dataGridViewCellStyle3;
            resources.ApplyResources(this.ColumnType, "ColumnType");
            this.ColumnType.Name = "ColumnType";
            this.ColumnType.ReadOnly = true;
            // 
            // ColumnProcess
            // 
            dataGridViewCellStyle4.Font = new System.Drawing.Font("微軟正黑體", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(136)));
            this.ColumnProcess.DefaultCellStyle = dataGridViewCellStyle4;
            resources.ApplyResources(this.ColumnProcess, "ColumnProcess");
            this.ColumnProcess.Name = "ColumnProcess";
            this.ColumnProcess.ReadOnly = true;
            // 
            // ColumnResult
            // 
            dataGridViewCellStyle5.Font = new System.Drawing.Font("微軟正黑體", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(136)));
            this.ColumnResult.DefaultCellStyle = dataGridViewCellStyle5;
            resources.ApplyResources(this.ColumnResult, "ColumnResult");
            this.ColumnResult.Name = "ColumnResult";
            this.ColumnResult.ReadOnly = true;
            // 
            // ColumnNote
            // 
            dataGridViewCellStyle6.Font = new System.Drawing.Font("微軟正黑體", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(136)));
            this.ColumnNote.DefaultCellStyle = dataGridViewCellStyle6;
            resources.ApplyResources(this.ColumnNote, "ColumnNote");
            this.ColumnNote.Name = "ColumnNote";
            this.ColumnNote.ReadOnly = true;
            // 
            // label_success
            // 
            resources.ApplyResources(this.label_success, "label_success");
            this.label_success.Name = "label_success";
            // 
            // label_fail
            // 
            resources.ApplyResources(this.label_fail, "label_fail");
            this.label_fail.Name = "label_fail";
            // 
            // label_skip
            // 
            resources.ApplyResources(this.label_skip, "label_skip");
            this.label_skip.Name = "label_skip";
            // 
            // textBox_folder_success
            // 
            resources.ApplyResources(this.textBox_folder_success, "textBox_folder_success");
            this.textBox_folder_success.Name = "textBox_folder_success";
            this.textBox_folder_success.ReadOnly = true;
            // 
            // textBox_file_success
            // 
            resources.ApplyResources(this.textBox_file_success, "textBox_file_success");
            this.textBox_file_success.Name = "textBox_file_success";
            this.textBox_file_success.ReadOnly = true;
            // 
            // textBox_folder_fail
            // 
            resources.ApplyResources(this.textBox_folder_fail, "textBox_folder_fail");
            this.textBox_folder_fail.Name = "textBox_folder_fail";
            this.textBox_folder_fail.ReadOnly = true;
            // 
            // textBox_file_fail
            // 
            resources.ApplyResources(this.textBox_file_fail, "textBox_file_fail");
            this.textBox_file_fail.Name = "textBox_file_fail";
            this.textBox_file_fail.ReadOnly = true;
            // 
            // textBox_folder_skip
            // 
            resources.ApplyResources(this.textBox_folder_skip, "textBox_folder_skip");
            this.textBox_folder_skip.Name = "textBox_folder_skip";
            this.textBox_folder_skip.ReadOnly = true;
            // 
            // textBox_file_skip
            // 
            resources.ApplyResources(this.textBox_file_skip, "textBox_file_skip");
            this.textBox_file_skip.Name = "textBox_file_skip";
            this.textBox_file_skip.ReadOnly = true;
            // 
            // label_folder
            // 
            resources.ApplyResources(this.label_folder, "label_folder");
            this.label_folder.Name = "label_folder";
            // 
            // label_file
            // 
            resources.ApplyResources(this.label_file, "label_file");
            this.label_file.Name = "label_file";
            // 
            // OK
            // 
            resources.ApplyResources(this.OK, "OK");
            this.OK.Name = "OK";
            this.OK.UseVisualStyleBackColor = true;
            this.OK.Click += new System.EventHandler(this.OK_Click);
            // 
            // tableLayoutPanel1
            // 
            resources.ApplyResources(this.tableLayoutPanel1, "tableLayoutPanel1");
            this.tableLayoutPanel1.Controls.Add(this.label_success, 0, 1);
            this.tableLayoutPanel1.Controls.Add(this.label_fail, 0, 2);
            this.tableLayoutPanel1.Controls.Add(this.textBox_file_skip, 2, 3);
            this.tableLayoutPanel1.Controls.Add(this.label_file, 2, 0);
            this.tableLayoutPanel1.Controls.Add(this.textBox_file_fail, 2, 2);
            this.tableLayoutPanel1.Controls.Add(this.label_skip, 0, 3);
            this.tableLayoutPanel1.Controls.Add(this.label_folder, 1, 0);
            this.tableLayoutPanel1.Controls.Add(this.textBox_folder_success, 1, 1);
            this.tableLayoutPanel1.Controls.Add(this.textBox_file_success, 2, 1);
            this.tableLayoutPanel1.Controls.Add(this.textBox_folder_skip, 1, 3);
            this.tableLayoutPanel1.Controls.Add(this.textBox_folder_fail, 1, 2);
            this.tableLayoutPanel1.Name = "tableLayoutPanel1";
            // 
            // tableLayoutPanel2
            // 
            resources.ApplyResources(this.tableLayoutPanel2, "tableLayoutPanel2");
            this.tableLayoutPanel2.Controls.Add(this.tableLayoutPanel1, 1, 2);
            this.tableLayoutPanel2.Controls.Add(this.OK, 2, 2);
            this.tableLayoutPanel2.Controls.Add(this.dataGridView, 1, 1);
            this.tableLayoutPanel2.Name = "tableLayoutPanel2";
            // 
            // FormResultUpload
            // 
            resources.ApplyResources(this, "$this");
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.tableLayoutPanel2);
            this.Name = "FormResultUpload";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FormResultUpload_FormClosing);
            this.Load += new System.EventHandler(this.FormResultUpLoad_Load);
            ((System.ComponentModel.ISupportInitialize)(this.dataGridView)).EndInit();
            this.tableLayoutPanel1.ResumeLayout(false);
            this.tableLayoutPanel1.PerformLayout();
            this.tableLayoutPanel2.ResumeLayout(false);
            this.tableLayoutPanel2.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion
        private System.Windows.Forms.DataGridView dataGridView;
        private System.Windows.Forms.Label label_success;
        private System.Windows.Forms.Label label_fail;
        private System.Windows.Forms.Label label_skip;
        private System.Windows.Forms.TextBox textBox_folder_success;
        private System.Windows.Forms.TextBox textBox_file_success;
        private System.Windows.Forms.TextBox textBox_folder_fail;
        private System.Windows.Forms.TextBox textBox_file_fail;
        private System.Windows.Forms.TextBox textBox_folder_skip;
        private System.Windows.Forms.TextBox textBox_file_skip;
        private System.Windows.Forms.Label label_folder;
        private System.Windows.Forms.Label label_file;
        private System.Windows.Forms.Button OK;
        private System.Windows.Forms.DataGridViewTextBoxColumn ColumnName;
        private System.Windows.Forms.DataGridViewTextBoxColumn ColumnType;
        private System.Windows.Forms.DataGridViewTextBoxColumn ColumnProcess;
        private System.Windows.Forms.DataGridViewTextBoxColumn ColumnResult;
        private System.Windows.Forms.DataGridViewTextBoxColumn ColumnNote;
        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel2;
        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel1;
    }
}