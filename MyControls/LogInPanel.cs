using System;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Resources;
using System.Windows.Forms;
using TelerikWinFormsApp5.Properties;

namespace TelerikWinFormsApp5.MyControls
{
    internal partial class LogInPanel : LocalizedUserControl
    {
        public Image UserImage { get; set; }
        public string UserName { get; set; }
        public string Account
        {
            get => textBox_account.Text;
            set => textBox_account.Text = value;
        }

        public delegate void MyEventHandler(string name);
        public event EventHandler LogIn;
        public LogInPanel()
        {
            InitializeComponent();
            NotChangeLanguageControls.Add(pictureBox);
        }

        private void LogInPanel_Load(object sender, EventArgs e)
        {
            if(string.IsNullOrEmpty(textBox_account.Text))
            {
                textBox_account.Select();
            }
            else
            {
                textBox_pwd.Select();
            }    
        }

        private void button_view_MouseDown(object sender, MouseEventArgs e)
        {
            button_view.ImageIndex = 1;
            textBox_pwd.UseSystemPasswordChar = false;
            textBox_pwd.PasswordChar = '\0';
        }

        private void button_view_MouseUp(object sender, MouseEventArgs e)
        {
            button_view.ImageIndex = 0;
            textBox_pwd.UseSystemPasswordChar = true;
        }

        protected void OnLogInSucceed()
        {
            EventHandler handler = LogIn;
            handler?.Invoke(this, EventArgs.Empty);
        }

        private void button_logIn_Click(object sender, EventArgs e)
        {
            using (SqlConnection conn = new SqlConnection(Settings.Default.KafoConnectionString))
            {
                using (SqlCommand cmd = conn.CreateCommand())
                {
                    cmd.CommandText = "SELECT * FROM [Staff] WHERE Account=@Account AND Password=@Password";
                    cmd.Parameters.AddWithValue("@Account", textBox_account.Text.Trim());
                    cmd.Parameters.AddWithValue("@Password", textBox_pwd.Text.Trim());
                    conn.Open();
                    SqlDataReader dataReader = cmd.ExecuteReader();
                    int id = 0;
                    if (dataReader.Read())
                    {
                        UserName = dataReader["Name"].ToString();
                        try
                        {
                            UserImage = MainForm.ResizeImage(Image.FromFile($"Pictures/Staffs/{UserName}.bmp"), 100, 100);
                            id = Convert.IsDBNull(dataReader["StaffID"]) ? 0 : Convert.ToInt32(dataReader["StaffID"]);
                            Global.intStaffID = Convert.IsDBNull(dataReader["StaffID"]) ? 0 : Convert.ToInt32(dataReader["StaffID"]);
                            Global.strName = Convert.IsDBNull(dataReader["Name"]) ? "" : dataReader["Name"].ToString();
                            Global.strPosition = Convert.IsDBNull(dataReader["Position"]) ? "" : dataReader["Position"].ToString();
                            Global.strAccount = Convert.IsDBNull(dataReader["Account"]) ? "" : dataReader["Account"].ToString();
                            Global.strPassword = Convert.IsDBNull(dataReader["Password"]) ? "" : dataReader["Password"].ToString();

                            Settings.Default.LastUser = textBox_account.Text.Trim();
                            Settings.Default.Save();
                            dataReader.Close();
                            #region 權限
                            // get column name
                            string query = "select column_name from information_schema.columns" +
                                " where table_name='staff' and column_name like 'authority%'" +
                                " order by ORDINAL_POSITION";
                            cmd.CommandText = query;
                            using (dataReader = cmd.ExecuteReader())
                            {
                                query = "select ";
                                while (dataReader.Read())
                                {
                                    query += dataReader[0].ToString() + ", ";
                                }
                            }
                            query = query.Remove(query.Length - 2) + " from staff where staffid = @id";
                            cmd.Parameters.AddWithValue("@id", id);
                            cmd.CommandText = query;
                            using (dataReader = cmd.ExecuteReader())
                            {
                                dataReader.Read();
                                for (int i = 0; i < User.AccessPermitted.Length; i++)
                                {
                                    User.AccessPermitted[i] = !Convert.IsDBNull(dataReader[i]) && Convert.ToBoolean(dataReader[i]);
                                }
                            }
                            #endregion
                            OnLogInSucceed();
                            textBox_pwd.Text = "";
                        }
                        catch (FileNotFoundException)
                        {
                            dataReader.Close();
                            MessageBox.Show(GetErrorMessage("userPictureDoesNotExist"));
                        }
                    }
                    else
                    {
                        MessageBox.Show(GetErrorMessage("wrongUsernameOrPassword"));
                    }
                }
            }
            string GetErrorMessage(string key)
            {
                ResourceManager rm = new ResourceManager(typeof(Resx.Dialogs));
                return rm.GetString(key);
            }
        }

        private void button_cancel_Click(object sender, EventArgs e)
        {
            textBox_account.Text = "";
            textBox_pwd.Text = "";
        }

        private void textBox_KeyPress(object sender, KeyPressEventArgs e)
        {
            if (e.KeyChar == (char)Keys.Enter)
            {
                SendKeys.Send("{TAB}");
            }
        }
    }
}
