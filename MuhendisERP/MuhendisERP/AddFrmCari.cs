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
    public partial class AddFrmCari : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmCari()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string Cari_Islemi;
        public static string Cari_ID;

        private void Cari_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Hesap (ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,BAKIYE,DRM,USERID,LOGDATE) values (1,@HESAP,@YETKILI,@GRUP,@TELEFON,@FAX,@CEPTELEFONU,@EMAIL,@WEBADRESI,@VERGIADRESI,@VERGINUMARASI,@ADRES,@ACIKLAMA,'-','-','-','-',0,1,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@HESAP", textEdit5.Text);
            komut.Parameters.AddWithValue("@YETKILI", textEdit1.Text);
            komut.Parameters.AddWithValue("@GRUP", comboBoxEdit1.Text);
            komut.Parameters.AddWithValue("@TELEFON", textEdit2.Text);
            komut.Parameters.AddWithValue("@FAX", textEdit6.Text);
            komut.Parameters.AddWithValue("@CEPTELEFONU", textEdit7.Text);
            komut.Parameters.AddWithValue("@EMAIL", textEdit8.Text);
            komut.Parameters.AddWithValue("@WEBADRESI", textEdit9.Text);
            komut.Parameters.AddWithValue("@VERGIADRESI", textEdit10.Text);
            komut.Parameters.AddWithValue("@VERGINUMARASI", textEdit11.Text);
            komut.Parameters.AddWithValue("@ADRES", memoEdit2.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit3.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Cari_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Hesap SET HESAP=@HESAP,YETKILI=@YETKILI,GRUP=@GRUP,TELEFON=@TELEFON,FAX=@FAX,CEPTELEFONU=@CEPTELEFONU,EMAIL=@EMAIL,WEBADRESI=@WEBADRESI,VERGIADRESI=@VERGIADRESI,VERGINUMARASI=@VERGINUMARASI,ADRES=@ADRES,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE ID=" + Cari_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@HESAP", textEdit5.Text);
            komut.Parameters.AddWithValue("@YETKILI", textEdit1.Text);
            komut.Parameters.AddWithValue("@GRUP", comboBoxEdit1.Text);
            komut.Parameters.AddWithValue("@TELEFON", textEdit2.Text);
            komut.Parameters.AddWithValue("@FAX", textEdit6.Text);
            komut.Parameters.AddWithValue("@CEPTELEFONU", textEdit7.Text);
            komut.Parameters.AddWithValue("@EMAIL", textEdit8.Text);
            komut.Parameters.AddWithValue("@WEBADRESI", textEdit9.Text);
            komut.Parameters.AddWithValue("@VERGIADRESI", textEdit10.Text);
            komut.Parameters.AddWithValue("@VERGINUMARASI", textEdit11.Text);
            komut.Parameters.AddWithValue("@ADRES", memoEdit2.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit3.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void CariBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT *  FROM [MuhendisERP].[dbo].[Hesap] WHERE ACCOUNTTYPE =1 AND DRM=1 AND ID=" + Cari_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                textEdit5.Text = dr["HESAP"].ToString();
                textEdit1.Text = dr["YETKILI"].ToString();
                comboBoxEdit1.Text = dr["GRUP"].ToString();
                textEdit2.Text = dr["TELEFON"].ToString();
                textEdit6.Text = dr["FAX"].ToString();
                textEdit7.Text = dr["CEPTELEFONU"].ToString();
                textEdit8.Text = dr["EMAIL"].ToString();
                textEdit9.Text = dr["WEBADRESI"].ToString();
                textEdit10.Text = dr["VERGIADRESI"].ToString();
                textEdit11.Text = dr["VERGINUMARASI"].ToString();
                memoEdit2.Text = dr["ADRES"].ToString();
                memoEdit3.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }

        private void AddFrmCari_Load(object sender, EventArgs e)
        {
            if (Cari_Islemi == "Kaydet")
            {

            }
            else if (Cari_Islemi == "Guncelle")
            {
                CariBilgileriniGetir();
            }
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (Cari_Islemi == "Kaydet")
            {
                Cari_Kaydet();
            }
            else if (Cari_Islemi == "Guncelle")
            {
                Cari_Guncelle();
            }
            FrmCariHesap frm = (FrmCariHesap)Application.OpenForms["FrmCariHesap"];
            frm.Carilistele ();
            frm.gridControl1.Refresh();
            this.Close();
     
        }
        
    }
}