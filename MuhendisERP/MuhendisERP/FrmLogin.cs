using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraEditors;
using System.Data.SqlClient;
using System.Runtime.InteropServices;
using System.Threading;

namespace MuhendisERP
{
    public partial class FrmLogin : DevExpress.XtraEditors.XtraForm
    {
        public FrmLogin()
        {
            InitializeComponent();
        }
        public static string Kullanıcı_ID;
        public static string Kullanıcı_ADI;
        public static class IniReaderGENEL1
        {
            [DllImport("kernel32")]
            private static extern int GetPrivateProfileString(string section, string key, string def, StringBuilder retVal, int size, string filePath);
            public static string Read(string section, string key)
            {
                StringBuilder sb = new StringBuilder(255);
                GetPrivateProfileString(section, key, string.Empty, sb, 255, "C:\\MuhendisERP\\ini_setting.ini");
                return sb.ToString();
            }
        }
        private static class Baglanti
        {
            public static string ini_servername = IniReaderGENEL1.Read("Server", "Server Name");
            public static string ini_username = IniReaderGENEL1.Read("User", "User Name");
            public static string ini_password = IniReaderGENEL1.Read("Password", "Password");
            public static string ini_databasename = IniReaderGENEL1.Read("Database", "Database Name");
        }

        SqlConnection bag = new SqlConnection(@"Data Source=" + Baglanti.ini_servername + ";Initial Catalog=" + Baglanti.ini_databasename + "; User Id=" + Baglanti.ini_username + "; password=" + Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        string sifree;
        private void FrmLogin_Load(object sender, EventArgs e)
        {
            Thread.Sleep(3000);

            try
            {
                textEdit1.Text = IniReaderGENEL1.Read("KAA", "KAA").ToString();
                textEdit2.Text = IniReaderGENEL1.Read("PASS", "PASS").ToString();
            }
            catch (Exception err)
            {
                MessageBox.Show("Hata! " + err.Message, "Hata Oluştu", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void simpleButton1_Click(object sender, EventArgs e)
        {

            bag = new SqlConnection(@"Data Source=" + Baglanti.ini_servername + ";Initial Catalog=" + Baglanti.ini_databasename + "; User Id=" + Baglanti.ini_username + "; password=" + Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
            if (bag.State == ConnectionState.Closed)
            {
                bag.Open();
            }
            kmt.Connection = bag;
            kmt.CommandText = "SELECT Password,ID  FROM [MuhendisERP].[dbo].[User] Where USERNAME='" + textEdit1.Text + "'";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                sifree = dr["PASSWORD"].ToString();
                Kullanıcı_ID = dr["ID"].ToString();
            }
            if (textEdit2.Text == sifree)
            {
                Kullanıcı_ADI = textEdit1.Text;
                this.Hide();
                int num = (int)new AnaMenu().ShowDialog();
                Application.Exit();
            }
            else
            {
                MessageBox.Show("Kullanıcı adı veya Şifre bilgisi yanlıştır");
            }
            bag.Close();


       
        }
        private void textEdit2_KeyDown(object sender, KeyEventArgs e)
        {
            if ((e.KeyCode == Keys.Enter))
            {
                bag = new SqlConnection(@"Data Source=" + Baglanti.ini_servername + ";Initial Catalog=" + Baglanti.ini_databasename + "; User Id=" + Baglanti.ini_username + "; password=" + Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
                if (bag.State == ConnectionState.Closed)
                {
                    bag.Open();
                }
                kmt.Connection = bag;
                kmt.CommandText = "SELECT PASSWORD,ID  FROM [MuhendisERP].[dbo].[User] Where USERNAME='" + textEdit1.Text + "'";
                kmt.ExecuteNonQuery();
                SqlDataReader dr = kmt.ExecuteReader();
                if (dr.Read())
                {
                    sifree = dr["PASSWORD"].ToString();
                    Kullanıcı_ID = dr["ID"].ToString();
                }
                if (textEdit2.Text == sifree)
                {

                    Kullanıcı_ADI = textEdit1.Text;
                    this.Hide();
                    int num = (int)new AnaMenu().ShowDialog();
                    Application.Exit();
                }
                else
                {
                    MessageBox.Show("Kullanıcı adı veya Şifre bilgisi yanlıştır");
                }
                bag.Close();

            }

            }
    }
}