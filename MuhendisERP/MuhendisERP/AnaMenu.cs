using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace MuhendisERP
{
    public partial class AnaMenu : DevExpress.XtraBars.Ribbon.RibbonForm
    {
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
        public static class Baglanti
        {
            public static string ini_servername = IniReaderGENEL1.Read("Server", "Server Name");
            public static string ini_username = IniReaderGENEL1.Read("User", "User Name");
            public static string ini_password = IniReaderGENEL1.Read("Password", "Password");
            public static string ini_databasename = IniReaderGENEL1.Read("Database", "Database Name");
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + Baglanti.ini_servername + ";Initial Catalog=" + Baglanti.ini_databasename + "; User Id=" + Baglanti.ini_username + "; password=" + Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");

        public SqlCommand kmt = new SqlCommand();
        public SqlDataAdapter adtr = new SqlDataAdapter();
        public DataSet dtst = new DataSet();
      

        public AnaMenu()
        {
            InitializeComponent();
        }
        FrmRuhsatProje f_RuhsatProje= null;
        FrmRuhsatProjeIslem f_RuhsatProjeIslem = null;
        FrmUygulamaProje f_UygulamaProje = null;
        FrmEKB f_ekb = null;
        FrmSantiye f_taahhut = null;
        FrmMuhasebe f_muhasebe = null;
        FrmStok f_stok = null;
        FrmTeklif f_teklif = null;
        FrmAyarlar f_ayarlar = null;
        FrmAjanda f_ajanda = null;

        private void AnaMenu_Load(object sender, EventArgs e)
        {
            //Thread.Sleep(3000);
            barUser.Caption = "Kullanıcı: " + FrmLogin.Kullanıcı_ADI;
            barStaticItem6.Caption = FrmLogin.Kullanıcı_ID;
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            f_RuhsatProje = new FrmRuhsatProje();
            f_RuhsatProje.ShowDialog();
        }

        private void simpleButton2_Click(object sender, EventArgs e)
        {
            f_UygulamaProje = new FrmUygulamaProje();
            f_UygulamaProje.ShowDialog();
        }

        private void simpleButton4_Click(object sender, EventArgs e)
        {
            f_ekb = new FrmEKB();
            f_ekb.ShowDialog();
        }

        private void simpleButton3_Click(object sender, EventArgs e)
        {
            f_taahhut  = new FrmSantiye();
            f_taahhut.ShowDialog();
        }

        private void simpleButton7_Click(object sender, EventArgs e)
        {
            f_teklif = new FrmTeklif();
            f_teklif.ShowDialog();
        }

        private void simpleButton5_Click(object sender, EventArgs e)
        {
            f_muhasebe  = new FrmMuhasebe();
            f_muhasebe.ShowDialog();
        }

        private void simpleButton6_Click(object sender, EventArgs e)
        {
            f_stok = new FrmStok();
            f_stok.ShowDialog();
        }

        private void simpleButton8_Click(object sender, EventArgs e)
        {
            if (FrmLogin.Kullanıcı_ADI =="admin")
            {
                f_ayarlar = new FrmAyarlar();
                f_ayarlar.ShowDialog();
            }
            else
            {
                MessageBox.Show("YETKİSİZ GİRİŞ");
            }
            
        }

        private void simpleButton4_Click_1(object sender, EventArgs e)
        {
            f_RuhsatProjeIslem = new FrmRuhsatProjeIslem();
            f_RuhsatProjeIslem.ShowDialog();
        }

        private void simpleButton9_Click(object sender, EventArgs e)
        {
            f_ajanda  = new FrmAjanda();
            f_ajanda.ShowDialog();
        }
    }
}
