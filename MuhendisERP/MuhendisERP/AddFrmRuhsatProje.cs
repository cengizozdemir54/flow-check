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
    public partial class AddFrmRuhsatProje : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmRuhsatProje()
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
            if (RuhsatProje_Islemi == "Kaydet")
            {
                Musteri_Listesi();
            }
            else if (RuhsatProje_Islemi == "Guncelle")
            {
                Musteri_Listesi();
                RuhsatProjeBilgileriniGetir();
                gridLookUpEdit1.Enabled = false;
            }
        }

        private void Musteri_Listesi()
        {
            bag.Open();
            SqlDataAdapter adtr = new SqlDataAdapter("SELECT HESAP,YETKILI,GRUP,CEPTELEFONU,ID   FROM [MuhendisERP].[dbo].[Hesap]  WHERE ACCOUNTTYPE =1 AND DRM=1", bag);
            DataSet dt = new DataSet();
            adtr.Fill(dt, "Hesap");
            gridLookUpEdit1.Properties.DataSource = dt.Tables[0];
            gridLookUpEdit1.Properties.DisplayMember = "HESAP";
            gridLookUpEdit1.Properties.ValueMember = "ID";
            adtr.Dispose();
            bag.Close();

        }
        int ProjeKaydedilenSonID;

        private void RuhsatProje_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Proje (PROJETIP,FIRMAID,PLAKA,TESLIMALINANTARIH,MARKA,MODEL,DURUM,ACIKLAMA,FIYAT,DRM,USERID,LOGDATE) values (@PROJETIP,@FIRMAID,@PLAKA,@TESLIMALINANTARIH,@MARKA,@MODEL,@DURUM,@ACIKLAMA,@FIYAT,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY() ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@PROJETIP", 1);
            komut.Parameters.AddWithValue("@FIRMAID", Convert.ToInt32 ( labelControl15.Text));
            komut.Parameters.AddWithValue("@PLAKA", textEdit1.Text);
            komut.Parameters.AddWithValue("@TESLIMALINANTARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@MARKA", textEdit2.Text);
            komut.Parameters.AddWithValue("@MODEL", textEdit4.Text);
            komut.Parameters.AddWithValue("@DURUM", "SERVİSE KABUL EDİLDİ");
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@FIYAT", 0);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            ProjeKaydedilenSonID = Convert.ToInt32 ( komut.ExecuteScalar());
            bag.Close();


            if (bag.State == ConnectionState.Closed) bag.Open();
            ekle = "insert into ServisDurum (SERVISID      ,TARIH      ,DURUM            ,DRM      ,USERID      ,LOGDATE) VALUES (@SERVISID      ,@TARIH      ,@DURUM         ,@DRM      ,@USERID      ,@LOGDATE) ";
            komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@SERVISID", ProjeKaydedilenSonID);
            komut.Parameters.AddWithValue("@DURUM", "SERVİSE KABUL EDİLDİ");
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void RuhsatProje_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Proje SET PLAKA=@PLAKA,TESLIMALINANTARIH=@TESLIMALINANTARIH,MARKA=@MARKA,MODEL=@MODEL,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE DRM=1 AND ID=" + RuhsatProje_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@PLAKA", textEdit1.Text);
            komut.Parameters.AddWithValue("@TESLIMALINANTARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@MARKA", textEdit2.Text);
            komut.Parameters.AddWithValue("@MODEL", textEdit4.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void RuhsatProjeBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT Proje.ID,PLAKA,FIRMAID,HP.HESAP,TESLIMALINANTARIH,MARKA,MODEL,DURUM,Proje.ACIKLAMA,Proje.DRM  FROM Proje LEFT OUTER JOIN Hesap HP ON HP.ID = Proje.FIRMAID AND HP.ACCOUNTTYPE =1 WHERE PROJETIP=1 AND PROJE.DRM=1 and Proje.ID=" + RuhsatProje_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                gridLookUpEdit1.Properties.NullText = dr["HESAP"].ToString();
                gridLookUpEdit1.EditValue  = dr["FIRMAID"].ToString();
                //gridLookUpEdit1.Text = dr["HESAP"].ToString();
                textEdit1.Text = dr["PLAKA"].ToString();
                dateTimePicker1.Value = Convert.ToDateTime ( dr["TESLIMALINANTARIH"].ToString());
                textEdit2.Text = dr["MARKA"].ToString();
                textEdit4.Text = dr["MODEL"].ToString();
                memoEdit1.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }

        private void Record_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", 1);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
          //  komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit3.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "Ruhsat Proje İsmi:" + textEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Record_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE VERITIPI=1 AND DRM=1 AND KAYITID=" + RuhsatProje_ID  +" ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
          //  komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit3.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "Ruhsat Proje İsmi:" + textEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Record_Guncelle_Iptal()
        {
            //    if (bag.State == ConnectionState.Closed) bag.Open();
            //    string ekle = "UPDATE Record KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE WHERE VERITIPI=1 AND KAYITID=" + RuhsatProje_ID + " ";
            //    SqlCommand komut = new SqlCommand(ekle, bag);
            //    komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            //    komut.Parameters.AddWithValue("@BORC", 0);
            //    komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit3.Text));
            //    string RecordAciklama;
            //    RecordAciklama = "IPTAL - Proje İsmi:" + textEdit1.Text + "";
            //    komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            //    komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            //    komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            //    komut.ExecuteNonQuery();
            //    bag.Close();
            bag.Open();
            SqlCommand cmd = new SqlCommand("Delete Record  WHERE VERITIPI=1 AND KAYITID=" + RuhsatProje_ID + " ", bag);
            cmd.ExecuteNonQuery();
            bag.Close();

        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (gridLookUpEdit1.Text == "")
            {
                MessageBox.Show("Lütfen Firma seçimi yapınız..");
            }
            else
            {
                if (textEdit1.Text =="" || textEdit2.Text == "" || textEdit1.Text =="" || textEdit4.Text =="")
                {
                    MessageBox.Show("Lütfen zorunlu alanları doldurunuz..");
                }
                else
                {
                    if (RuhsatProje_Islemi == "Kaydet")
                    {
                            RuhsatProje_Kaydet();
                        //    Record_Kaydet();
                            FrmRuhsatProje frm = (FrmRuhsatProje)Application.OpenForms["FrmRuhsatProje"];
                            frm.RuhsatProjeListele();
                            frm.gridControl1.Refresh();
                            this.Close();
                     
                    }
                    else if (RuhsatProje_Islemi == "Guncelle")
                    {
                        RuhsatProje_Guncelle();
                    //    Record_Guncelle();
                        FrmRuhsatProje frm = (FrmRuhsatProje)Application.OpenForms["FrmRuhsatProje"];
                        frm.RuhsatProjeListele();
                        frm.gridControl1.Refresh();
                        this.Close();
                    }
                    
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
        private void gridLookUpEdit1_EditValueChanged(object sender, EventArgs e)
        {
            try
            {
                labelControl15.Text = gridLookUpEdit1.EditValue.ToString();
            }
            catch (Exception)
            { }
        }
        private void simpleButton3_Click(object sender, EventArgs e)
        {
            f_cari = new FrmCariHesap();
            f_cari.ShowDialog();
            Musteri_Listesi();
        }

      
    }
}