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
    public partial class AddFrmKasa : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmKasa()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string Kasa_Islemi;
        public static string Kasa_ID;

        private void Kasa_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Hesap (ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,BAKIYE,DRM,USERID,LOGDATE) values (3,@HESAP,@YETKILI,'-','-','-','-','-','-','-','-','-',@ACIKLAMA,'-','-','-','-',0,1,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@HESAP", textEdit1.Text);
            komut.Parameters.AddWithValue("@YETKILI", textEdit2.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Kasa_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Hesap SET HESAP=@HESAP,YETKILI=@YETKILI,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE ID=" + Kasa_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@HESAP", textEdit1.Text);
            komut.Parameters.AddWithValue("@YETKILI", textEdit2.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void KasaBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT *  FROM [MuhendisERP].[dbo].[Hesap] WHERE ACCOUNTTYPE =3 AND DRM=1 AND ID=" + Kasa_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {

                textEdit1.Text = dr["HESAP"].ToString();
                textEdit2.Text = dr["YETKILI"].ToString();
                memoEdit1.Text = dr["ACIKLAMA"].ToString();

            }
            bag.Close();
        }

        private void AddFrmKasa_Load(object sender, EventArgs e)
        {
            if (Kasa_Islemi == "Kaydet")
            {

            }
            else if (Kasa_Islemi == "Guncelle")
            {
                KasaBilgileriniGetir();
            }
        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (Kasa_Islemi == "Kaydet")
            {
                Kasa_Kaydet();
            }
            else if (Kasa_Islemi == "Guncelle")
            {
                Kasa_Guncelle();
            }
            FrmKasa frm = (FrmKasa)Application.OpenForms["FrmKasa"];
            frm.Kasalistele();
            frm.gridControl1.Refresh();
            this.Close();
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
    }
}