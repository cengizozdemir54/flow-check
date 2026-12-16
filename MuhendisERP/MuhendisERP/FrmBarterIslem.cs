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

namespace MuhendisERP
{
    public partial class FrmBarterIslem : DevExpress.XtraEditors.XtraForm
    {
        public FrmBarterIslem()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();

        public static string barter_Al_Fiyat;
        public static string barter_Firma_ID;
        public static string barter_Kayit_ID;
        public static string barter_Record_ID;
        public static string barter_Aciklama;

        private void FrmBarterIslem_Load(object sender, EventArgs e)
        {
            label2.Text = barter_Al_Fiyat;
        }
        private void Record_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", 5);
            komut.Parameters.AddWithValue("@HESAPID", barter_Firma_ID);
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", barter_Kayit_ID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(DateTime.Now.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "Barter Satışı :" + barter_Aciklama + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }


        private void simpleButton1_Click(object sender, EventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Barter satışı yapmak istediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {


                Record_Kaydet();

                bag.Open();
                SqlCommand cmd2 = new SqlCommand("Update Record_GT Set DURUM='SATILDI'  WHERE ID=" + barter_Record_ID + "  ", bag);
                cmd2.ExecuteNonQuery();
                bag.Close();


                FrmBarter frm = (FrmBarter)Application.OpenForms["FrmBarter"];
                frm.BarterListele ();
                frm.gridControl1.Refresh();
                this.Close();
            }
            this.Close();
        }
    }
}