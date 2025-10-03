namespace TelerikWinFormsApp5.MyControls
{
    partial class LogInPanel
    {
        /// <summary> 
        /// 設計工具所需的變數。
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary> 
        /// 清除任何使用中的資源。
        /// </summary>
        /// <param name="disposing">如果應該處置受控資源則為 true，否則為 false。</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region 元件設計工具產生的程式碼

        /// <summary> 
        /// 此為設計工具支援所需的方法 - 請勿使用程式碼編輯器修改
        /// 這個方法的內容。
        /// </summary>
        private void InitializeComponent()
        {
            this.components = new System.ComponentModel.Container();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(LogInPanel));
            this.tableLayoutPanel1 = new System.Windows.Forms.TableLayoutPanel();
            this.pictureBox = new System.Windows.Forms.PictureBox();
            this.tableLayoutPanel2 = new System.Windows.Forms.TableLayoutPanel();
            this.textBox_pwd = new Telerik.WinControls.UI.RadTextBox();
            this.textBox_account = new Telerik.WinControls.UI.RadTextBox();
            this.button_view = new System.Windows.Forms.Button();
            this.imageList = new System.Windows.Forms.ImageList(this.components);
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.flowLayoutPanel1 = new System.Windows.Forms.FlowLayoutPanel();
            this.button_logIn = new Telerik.WinControls.UI.RadButton();
            this.button_cancel = new Telerik.WinControls.UI.RadButton();
            this.tableLayoutPanel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox)).BeginInit();
            this.tableLayoutPanel2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.textBox_pwd)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.textBox_account)).BeginInit();
            this.flowLayoutPanel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.button_logIn)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.button_cancel)).BeginInit();
            this.SuspendLayout();
            // 
            // tableLayoutPanel1
            // 
            resources.ApplyResources(this.tableLayoutPanel1, "tableLayoutPanel1");
            this.tableLayoutPanel1.Controls.Add(this.pictureBox, 0, 0);
            this.tableLayoutPanel1.Controls.Add(this.tableLayoutPanel2, 1, 0);
            this.tableLayoutPanel1.Controls.Add(this.flowLayoutPanel1, 0, 1);
            this.tableLayoutPanel1.Name = "tableLayoutPanel1";
            // 
            // pictureBox
            // 
            resources.ApplyResources(this.pictureBox, "pictureBox");
            this.pictureBox.Name = "pictureBox";
            this.pictureBox.TabStop = false;
            // 
            // tableLayoutPanel2
            // 
            resources.ApplyResources(this.tableLayoutPanel2, "tableLayoutPanel2");
            this.tableLayoutPanel2.BackColor = System.Drawing.Color.Transparent;
            this.tableLayoutPanel2.Controls.Add(this.textBox_pwd, 1, 1);
            this.tableLayoutPanel2.Controls.Add(this.textBox_account, 1, 0);
            this.tableLayoutPanel2.Controls.Add(this.button_view, 2, 1);
            this.tableLayoutPanel2.Controls.Add(this.label1, 0, 0);
            this.tableLayoutPanel2.Controls.Add(this.label2, 0, 1);
            this.tableLayoutPanel2.Name = "tableLayoutPanel2";
            // 
            // textBox_pwd
            // 
            resources.ApplyResources(this.textBox_pwd, "textBox_pwd");
            this.textBox_pwd.Name = "textBox_pwd";
            this.textBox_pwd.PasswordChar = '●';
            this.textBox_pwd.UseSystemPasswordChar = true;
            this.textBox_pwd.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox_KeyPress);
            // 
            // textBox_account
            // 
            resources.ApplyResources(this.textBox_account, "textBox_account");
            this.textBox_account.Name = "textBox_account";
            this.textBox_account.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.textBox_KeyPress);
            // 
            // button_view
            // 
            resources.ApplyResources(this.button_view, "button_view");
            this.button_view.ImageList = this.imageList;
            this.button_view.Name = "button_view";
            this.button_view.TabStop = false;
            this.button_view.UseVisualStyleBackColor = true;
            this.button_view.MouseDown += new System.Windows.Forms.MouseEventHandler(this.button_view_MouseDown);
            this.button_view.MouseUp += new System.Windows.Forms.MouseEventHandler(this.button_view_MouseUp);
            // 
            // imageList
            // 
            this.imageList.ImageStream = ((System.Windows.Forms.ImageListStreamer)(resources.GetObject("imageList.ImageStream")));
            this.imageList.TransparentColor = System.Drawing.Color.Transparent;
            this.imageList.Images.SetKeyName(0, "hide.png");
            this.imageList.Images.SetKeyName(1, "view.png");
            // 
            // label1
            // 
            resources.ApplyResources(this.label1, "label1");
            this.label1.Name = "label1";
            // 
            // label2
            // 
            resources.ApplyResources(this.label2, "label2");
            this.label2.Name = "label2";
            // 
            // flowLayoutPanel1
            // 
            resources.ApplyResources(this.flowLayoutPanel1, "flowLayoutPanel1");
            this.tableLayoutPanel1.SetColumnSpan(this.flowLayoutPanel1, 2);
            this.flowLayoutPanel1.Controls.Add(this.button_logIn);
            this.flowLayoutPanel1.Controls.Add(this.button_cancel);
            this.flowLayoutPanel1.Name = "flowLayoutPanel1";
            // 
            // button_logIn
            // 
            this.button_logIn.DialogResult = System.Windows.Forms.DialogResult.OK;
            resources.ApplyResources(this.button_logIn, "button_logIn");
            this.button_logIn.Name = "button_logIn";
            this.button_logIn.ThemeName = "FluentDark";
            this.button_logIn.Click += new System.EventHandler(this.button_logIn_Click);
            // 
            // button_cancel
            // 
            this.button_cancel.DialogResult = System.Windows.Forms.DialogResult.Cancel;
            resources.ApplyResources(this.button_cancel, "button_cancel");
            this.button_cancel.Name = "button_cancel";
            this.button_cancel.ThemeName = "FluentDark";
            this.button_cancel.Click += new System.EventHandler(this.button_cancel_Click);
            // 
            // LogInPanel
            // 
            resources.ApplyResources(this, "$this");
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.Controls.Add(this.tableLayoutPanel1);
            this.Name = "LogInPanel";
            this.Load += new System.EventHandler(this.LogInPanel_Load);
            this.tableLayoutPanel1.ResumeLayout(false);
            this.tableLayoutPanel1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.pictureBox)).EndInit();
            this.tableLayoutPanel2.ResumeLayout(false);
            this.tableLayoutPanel2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.textBox_pwd)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.textBox_account)).EndInit();
            this.flowLayoutPanel1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.button_logIn)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.button_cancel)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel1;
        private System.Windows.Forms.PictureBox pictureBox;
        private System.Windows.Forms.TableLayoutPanel tableLayoutPanel2;
        private Telerik.WinControls.UI.RadTextBox textBox_pwd;
        private Telerik.WinControls.UI.RadTextBox textBox_account;
        private System.Windows.Forms.Button button_view;
        private System.Windows.Forms.FlowLayoutPanel flowLayoutPanel1;
        private Telerik.WinControls.UI.RadButton button_logIn;
        private Telerik.WinControls.UI.RadButton button_cancel;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ImageList imageList;
    }
}
