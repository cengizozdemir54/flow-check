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
    public partial class FrmSantiyeAdd : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmSantiyeAdd()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string Santiye_Islemi;
        public static string Santiye_ID;
        FrmCariHesap f_cari = null;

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


        private void Santiye_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Santiye (FIRMAID,SANTIYEADI,SOZLESMETARIHI,SOZLESMEBEDELI,SOZLESMEBEDELI2,YETKILI,TELEFON,YETKILI2,TELEFON2,ACIKLAMA,DRM,USERID,LOGDATE) values (@FIRMAID,@SANTIYEADI,@SOZLESMETARIHI,@SOZLESMEBEDELI,@SOZLESMEBEDELI2,@YETKILI,@TELEFON,@YETKILI2,@TELEFON2,@ACIKLAMA,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY() ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@FIRMAID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@SANTIYEADI", textEdit1.Text);
            komut.Parameters.AddWithValue("@SOZLESMETARIHI", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@SOZLESMEBEDELI", textEdit3.Text);
            komut.Parameters.AddWithValue("@SOZLESMEBEDELI2", Convert.ToDecimal (txtBedel.Text));
            komut.Parameters.AddWithValue("@YETKILI", textEdit4.Text);
            komut.Parameters.AddWithValue("@TELEFON", textEdit5.Text);
            komut.Parameters.AddWithValue("@YETKILI2", textEdit6.Text);
            komut.Parameters.AddWithValue("@TELEFON2", textEdit7.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            ProjeKaydedilenSonID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();
        }
        private void Santiye_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Santiye SET SANTIYEADI=@SANTIYEADI,SOZLESMETARIHI=@SOZLESMETARIHI,SOZLESMEBEDELI=@SOZLESMEBEDELI,SOZLESMEBEDELI2=@SOZLESMEBEDELI2,YETKILI=@YETKILI,TELEFON=@TELEFON,YETKILI2=@YETKILI2,TELEFON2=@TELEFON2,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE DRM=1 AND  ID=" + Santiye_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@SANTIYEADI", textEdit1.Text);
            komut.Parameters.AddWithValue("@SOZLESMETARIHI", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@SOZLESMEBEDELI", textEdit3.Text);
            komut.Parameters.AddWithValue("@SOZLESMEBEDELI2", Convert.ToDecimal(txtBedel.Text));
            komut.Parameters.AddWithValue("@YETKILI", textEdit4.Text);
            komut.Parameters.AddWithValue("@TELEFON", textEdit5.Text);
            komut.Parameters.AddWithValue("@YETKILI2", textEdit6.Text);
            komut.Parameters.AddWithValue("@TELEFON2", textEdit7.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void SantiyeBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "  SELECT HP.HESAP,FIRMAID,SANTIYEADI,SOZLESMETARIHI,SOZLESMEBEDELI,SOZLESMEBEDELI2,Santiye.YETKILI,Santiye.YETKILI2,Santiye.TELEFON2,Santiye.TELEFON,Santiye.ACIKLAMA  FROM Santiye   LEFT OUTER JOIN Hesap HP ON HP.ID = Santiye.FIRMAID AND HP.ACCOUNTTYPE =1   WHERE   Santiye.DRM=1 AND Santiye.ID=" + Santiye_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                gridLookUpEdit1.Properties.NullText = dr["HESAP"].ToString();
                gridLookUpEdit1.EditValue = dr["FIRMAID"].ToString();
                textEdit1.Text = dr["SANTIYEADI"].ToString();
                dateTimePicker1.Value = Convert.ToDateTime(dr["SOZLESMETARIHI"].ToString());
                textEdit3.Text = dr["SOZLESMEBEDELI"].ToString();
                txtBedel.Text = dr["SOZLESMEBEDELI2"].ToString();
                textEdit4.Text = dr["YETKILI"].ToString();
                textEdit5.Text = dr["TELEFON"].ToString();
                textEdit6.Text = dr["YETKILI2"].ToString();
                textEdit7.Text = dr["TELEFON2"].ToString();
                memoEdit1.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }

        private void Record_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", 4);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(txtBedel.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "ŞANTİYE SÖZLEŞMESİ :" + textEdit1.Text + "";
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
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE VERITIPI=4 AND DRM=1 AND KAYITID=" + Santiye_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(txtBedel.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "ŞANTİYE SÖZLEŞMESİ :" + textEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }

        private void FrmSantiyeAdd_Load(object sender, EventArgs e)
        {
            if (Santiye_Islemi == "Kaydet")
            {
                Musteri_Listesi();
            }
            else if (Santiye_Islemi == "Guncelle")
            {
                Musteri_Listesi();
                SantiyeBilgileriniGetir();
                gridLookUpEdit1.Enabled = false;
            }
        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (gridLookUpEdit1.Text == "")
            {
                MessageBox.Show("Lütfen Firma seçimi yapınız..");
            }
            else
            {
                if (textEdit1.Text == "" || textEdit3.Text == "" || textEdit5.Text == "" || textEdit4.Text == "")
                {
                    MessageBox.Show("Lütfen zorunlu alanları doldurunuz..");
                }
                else
                {
                    if (Santiye_Islemi == "Kaydet")
                    {

                        Santiye_Kaydet();
                        Record_Kaydet();
                        FrmSantiye frm = (FrmSantiye)Application.OpenForms["FrmSantiye"];
                        frm.SantiyeListele();
                        frm.gridControl2.Refresh();
                        this.Close();

                    }
                    else if (Santiye_Islemi == "Guncelle")
                    {
                        Santiye_Guncelle();
                        Record_Guncelle();
                        FrmSantiye frm = (FrmSantiye)Application.OpenForms["FrmSantiye"];
                        frm.SantiyeListele();
                        frm.gridControl2.Refresh();
                        this.Close();
                    }

                }
            }
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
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

        private void txtBedel_EditValueChanged(object sender, EventArgs e)
        {
            textEdit3.Text = txtBedel.Text + " TL KDV DAHİL";
        }
    }
}