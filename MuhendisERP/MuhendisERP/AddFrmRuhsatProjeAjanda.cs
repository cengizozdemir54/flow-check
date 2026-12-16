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
    public partial class AddFrmRuhsatProjeAjanda : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmRuhsatProjeAjanda()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string RuhsatProje_Islemi;
        public static string RuhsatProje_ID;
        FrmCariHesap f_cari = null;
        private void AddFrmRuhsatProje_Load(object sender, EventArgs e)
        {
            RuhsatProjeBilgileriniGetir();
        }

   
        int ProjeKaydedilenSonID;

        private void RuhsatProje_Kaydet()
        {
            //if (bag.State == ConnectionState.Closed) bag.Open();
            //string ekle = "insert into Proje (PROJETIP,FIRMAID,PLAKA,TESLIMALINANTARIH,MARKA,MODEL,DURUM,ACIKLAMA,FIYAT,DRM,USERID,LOGDATE) values (@PROJETIP,@FIRMAID,@PLAKA,@TESLIMALINANTARIH,@MARKA,@MODEL,@DURUM,@ACIKLAMA,@FIYAT,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY() ";
            //SqlCommand komut = new SqlCommand(ekle, bag);
            //komut.Parameters.AddWithValue("@PROJETIP", 1);
            //komut.Parameters.AddWithValue("@FIRMAID", Convert.ToInt32 ( labelControl15.Text));
            //komut.Parameters.AddWithValue("@PLAKA", textEdit1.Text);
            //komut.Parameters.AddWithValue("@TESLIMALINANTARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            //komut.Parameters.AddWithValue("@MARKA", textEdit2.Text);
            //komut.Parameters.AddWithValue("@MODEL", textEdit4.Text);
            //komut.Parameters.AddWithValue("@DURUM", "SERVİSE KABUL EDİLDİ");
            ////komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            //komut.Parameters.AddWithValue("@FIYAT", 0);
            //komut.Parameters.AddWithValue("@DRM", 1);
            //komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            //komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            //ProjeKaydedilenSonID = Convert.ToInt32 ( komut.ExecuteScalar());
            //bag.Close();


            //if (bag.State == ConnectionState.Closed) bag.Open();
            //ekle = "insert into ServisDurum (SERVISID      ,TARIH      ,DURUM            ,DRM      ,USERID      ,LOGDATE) VALUES (@SERVISID      ,@TARIH      ,@DURUM         ,@DRM      ,@USERID      ,@LOGDATE) ";
            //komut = new SqlCommand(ekle, bag);
            //komut.Parameters.AddWithValue("@SERVISID", ProjeKaydedilenSonID);
            //komut.Parameters.AddWithValue("@DURUM", "SERVİSE KABUL EDİLDİ");
            //komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            //komut.Parameters.AddWithValue("@DRM", 1);
            //komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            //komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            //komut.ExecuteNonQuery();
            //bag.Close();
        }
        DateTime servistarihi;
        private void RuhsatProjeBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT Proje.ID,PLAKA,FIRMAID,HP.HESAP,TESLIMALINANTARIH,MARKA,MODEL,DURUM,Proje.ACIKLAMA,Proje.DRM  FROM Proje LEFT OUTER JOIN Hesap HP ON HP.ID = Proje.FIRMAID AND HP.ACCOUNTTYPE =1 WHERE PROJETIP=1 AND PROJE.DRM=1 and Proje.ID=" + RuhsatProje_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                //gridLookUpEdit1.Properties.NullText = dr["HESAP"].ToString();
                //gridLookUpEdit1.EditValue  = dr["FIRMAID"].ToString();
                //gridLookUpEdit1.Text = dr["HESAP"].ToString();
                textEdit1.Text = dr["PLAKA"].ToString();
                textEdit2.Text = dr["MARKA"].ToString();
                textEdit4.Text = dr["MODEL"].ToString();
                labelControl9.Text = dr["FIRMAID"].ToString();
                servistarihi = Convert.ToDateTime(dr["TESLIMALINANTARIH"]);
                //memoEdit1.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }

      
       

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            
                if ( textEdit1.Text == "" || comboBoxEdit1.Text == "")
                {
                    MessageBox.Show("Lütfen zorunlu alanları doldurunuz..");
                }
                else
                {
                    TimeSpan ts = dateTimePicker1.Value - servistarihi;
                    int GunFarkiSay;
                    int AyHaftaSecim;
                    int KayitSayisi;
                    GunFarkiSay = ts.Days;

                    if (comboBoxEdit1.Text == "AY")
                        AyHaftaSecim = 30;
                    else
                        AyHaftaSecim = 7;

                   KayitSayisi = GunFarkiSay / (AyHaftaSecim* Convert.ToInt32 (textEdit3.Text )) ;
                   
                    if (KayitSayisi==0)
                    KayitSayisi = 1;


                    for (int i = 0; i < KayitSayisi; i++)
                    {
                        servistarihi = servistarihi.AddMonths(-(i) * Convert.ToInt32(textEdit3.Text));
                        servistarihi = servistarihi.AddMonths((i + 1) * Convert.ToInt32(textEdit3.Text));
                        DateTime hatirlatmatarihnew = servistarihi;
                        if (bag.State == ConnectionState.Closed) bag.Open();
                        string ekle = "insert into Proje_R (SERVISID,PROJETIP,FIRMAID,PLAKA,TESLIMALINANTARIH,MARKA,MODEL,DURUM,ACIKLAMA,FIYAT,TOPLAMTUTAR,GENELTOPLAM,HATIRLATMATARIHI,DRM,USERID,LOGDATE) values (@SERVISID,@PROJETIP,@FIRMAID,@PLAKA,@TESLIMALINANTARIH,@MARKA,@MODEL,@DURUM,@ACIKLAMA,@FIYAT,@TOPLAMTUTAR,@GENELTOPLAM,@HATIRLATMATARIHI,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY() ";
                        SqlCommand komut = new SqlCommand(ekle, bag);
                        komut.Parameters.AddWithValue("@SERVISID", RuhsatProje_ID);
                        komut.Parameters.AddWithValue("@PROJETIP", 10);
                        komut.Parameters.AddWithValue("@FIRMAID", Convert.ToInt32(labelControl9.Text));
                        komut.Parameters.AddWithValue("@PLAKA", textEdit1.Text);
                        komut.Parameters.AddWithValue("@TESLIMALINANTARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                        komut.Parameters.AddWithValue("@HATIRLATMATARIHI", Convert.ToDateTime(hatirlatmatarihnew.ToShortDateString()));
                        komut.Parameters.AddWithValue("@MARKA", textEdit2.Text);
                        komut.Parameters.AddWithValue("@MODEL", textEdit4.Text);
                        komut.Parameters.AddWithValue("@DURUM", "HATIRLATMA");
                        komut.Parameters.AddWithValue("@ACIKLAMA", "HATIRLATMA");
                        komut.Parameters.AddWithValue("@FIYAT", 1000);
                        komut.Parameters.AddWithValue("@TOPLAMTUTAR", 1000);
                        komut.Parameters.AddWithValue("@GENELTOPLAM", 1000);
                        komut.Parameters.AddWithValue("@DRM", 1);
                        komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                        komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                        ProjeKaydedilenSonID = Convert.ToInt32(komut.ExecuteScalar());
                        bag.Close();
                }


                this.Close();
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
        private void gridLookUpEdit1_EditValueChanged(object sender, EventArgs e)
        {
            try
            {
                //labelControl15.Text = gridLookUpEdit1.EditValue.ToString();
            }
            catch (Exception)
            { }
        }
        private void simpleButton3_Click(object sender, EventArgs e)
        {
            f_cari = new FrmCariHesap();
            f_cari.ShowDialog();
            //Musteri_Listesi();
        }

      
    }
}