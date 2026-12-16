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
    public partial class AddFrmBanka : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmBanka()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string Banka_Islemi;
        public static string Banka_ID;

        private void Banka_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Hesap (ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,BAKIYE,DRM,USERID,LOGDATE) values (2,@HESAP,'-','-','-','-','-','-','-','-','-',@ADRES,@ACIKLAMA,@B_SUBE,@B_HESAPNO,@B_SUBENO,@B_IBAN,0,1,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@HESAP", textEdit5.Text);
            komut.Parameters.AddWithValue("@B_SUBE", textEdit1.Text);
            komut.Parameters.AddWithValue("@B_HESAPNO", textEdit2.Text);
            komut.Parameters.AddWithValue("@B_SUBENO", textEdit6.Text);
            komut.Parameters.AddWithValue("@B_IBAN", textEdit7.Text);
            komut.Parameters.AddWithValue("@ADRES", memoEdit2.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit3.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Banka_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Hesap SET HESAP=@HESAP,B_SUBE=@B_SUBE,B_HESAPNO=@B_HESAPNO,B_SUBENO=@B_SUBENO,B_IBAN=@B_IBAN,ADRES=@ADRES,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE ID=" + Banka_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@HESAP", textEdit5.Text);
            komut.Parameters.AddWithValue("@B_SUBE", textEdit1.Text);
            komut.Parameters.AddWithValue("@B_HESAPNO", textEdit2.Text);
            komut.Parameters.AddWithValue("@B_SUBENO", textEdit6.Text);
            komut.Parameters.AddWithValue("@B_IBAN", textEdit7.Text);
            komut.Parameters.AddWithValue("@ADRES", memoEdit2.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit3.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void BankaBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT *  FROM [MuhendisERP].[dbo].[Hesap] WHERE ACCOUNTTYPE =2 AND DRM=1 AND ID=" + Banka_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {

                textEdit5.Text = dr["HESAP"].ToString();
                textEdit1.Text = dr["B_SUBE"].ToString();
                textEdit2.Text = dr["B_HESAPNO"].ToString();
                textEdit6.Text = dr["B_SUBENO"].ToString();
                textEdit7.Text = dr["B_IBAN"].ToString();
                memoEdit2.Text = dr["ADRES"].ToString();
                memoEdit3.Text = dr["ACIKLAMA"].ToString();
             
            }
            bag.Close();
        }

        private void AddFrmBanka_Load(object sender, EventArgs e)
        {
            if (Banka_Islemi == "Kaydet")
            {

            }
            else if (Banka_Islemi == "Guncelle")
            {
                BankaBilgileriniGetir();
            }
        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (Banka_Islemi == "Kaydet")
            {
                Banka_Kaydet();
            }
            else if (Banka_Islemi == "Guncelle")
            {
                Banka_Guncelle();
            }
            FrmBanka frm = (FrmBanka)Application.OpenForms["FrmBanka"];
            frm.Bankalistele();
            frm.gridControl1.Refresh();
            this.Close();
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
    }
}