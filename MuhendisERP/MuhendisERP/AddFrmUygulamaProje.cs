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
    public partial class AddFrmUygulamaProje : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmUygulamaProje()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string UygulamaProje_Islemi;
        public static string UygulamaProje_ID;
        FrmCariHesap f_cari = null;
        private void AddFrmUygulamaProje_Load(object sender, EventArgs e)
        {
            if (UygulamaProje_Islemi == "Kaydet")
            {
               
            }
            else if (UygulamaProje_Islemi == "Guncelle")
            {
                UygulamaProjeBilgileriniGetir();
            }
        }

     
        int ProjeKaydedilenSonID;

        private void UygylamaProje_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Servis_Tanim (TANIM,FIYAT,ACIKLAMA,DRM,USERID,LOGDATE) values (@TANIM,@FIYAT,@ACIKLAMA,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY() ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TANIM", memoEdit1.Text);
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit3.Text));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit2.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            ProjeKaydedilenSonID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();
        }
        private void UygulamaProje_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Servis_Tanim SET TANIM=@TANIM,FIYAT=@FIYAT,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE DRM=1 AND  ID=" + UygulamaProje_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TANIM", memoEdit1.Text);
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit3.Text));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit2.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void UygulamaProjeBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT * FROM Servis_Tanim  WHERE ID=" + UygulamaProje_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                textEdit3.Text = dr["FIYAT"].ToString();
                memoEdit1.Text = dr["TANIM"].ToString();
                memoEdit1.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }



        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
          
                if (memoEdit1.Text == "" || textEdit3.Text == "" )
                {
                    MessageBox.Show("Lütfen zorunlu alanları doldurunuz..");
                }
                else
                {
                    if (UygulamaProje_Islemi == "Kaydet")
                    {
                        
                        UygylamaProje_Kaydet();
                        FrmUygulamaProje frm = (FrmUygulamaProje)Application.OpenForms["FrmUygulamaProje"];
                        frm.UygulamaProjeListele();
                        frm.gridControl1.Refresh();
                        this.Close();
                        

                    }
                    else if (UygulamaProje_Islemi == "Guncelle")
                    {
                        UygulamaProje_Guncelle();
                        FrmUygulamaProje frm = (FrmUygulamaProje)Application.OpenForms["FrmUygulamaProje"];
                        frm.UygulamaProjeListele();
                        frm.gridControl1.Refresh();
                        this.Close();
                    }

                }
            
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult Secim = new DialogResult();

            Secim = MessageBox.Show("Çıkmak istediğinizden emin misiniz?", "İPTAL!", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);

            if (Secim == DialogResult.Yes)
            {
                this.Close();
            }
        }
   
       
    }
}