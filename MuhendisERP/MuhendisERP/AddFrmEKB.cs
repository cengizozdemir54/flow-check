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
    public partial class AddFrmEKB : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmEKB()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string EKB_Islemi;
        public static string EKB_ID;
        FrmCariHesap f_cari = null;

        private void AddFrmEKB_Load(object sender, EventArgs e)
        {
            if (EKB_Islemi == "Kaydet")
            {
                Musteri_Listesi();
            }
            else if (EKB_Islemi == "Guncelle")
            {
                Musteri_Listesi();
                EKBBilgileriniGetir();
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

        private void EKB_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Proje (PROJETIP,FIRMAID,PROJEISMI,TESLIMALINANTARIH,METREKARE,FIYAT,DURUM,ACIKLAMA,DRM,USERID,LOGDATE) values (@PROJETIP,@FIRMAID,@PROJEISMI,@TESLIMALINANTARIH,@METREKARE,@FIYAT,@DURUM,@ACIKLAMA,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY() ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@PROJETIP", 3);
            komut.Parameters.AddWithValue("@FIRMAID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@PROJEISMI", textEdit1.Text);
            komut.Parameters.AddWithValue("@TESLIMALINANTARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@METREKARE", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit3.Text));
            komut.Parameters.AddWithValue("@DURUM", comboBoxEdit1.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            ProjeKaydedilenSonID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();
        }
        private void EKB_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Proje SET PROJEISMI=@PROJEISMI,TESLIMALINANTARIH=@TESLIMALINANTARIH,METREKARE=@METREKARE,FIYAT=@FIYAT,DURUM=@DURUM,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE DRM=1 AND  ID=" + EKB_ID  + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@PROJEISMI", textEdit1.Text);
            komut.Parameters.AddWithValue("@TESLIMALINANTARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@METREKARE", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit3.Text));
            komut.Parameters.AddWithValue("@DURUM", comboBoxEdit1.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void EKBBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT Proje.ID,PROJETIP,FIRMAID,HP.HESAP,PROJEISMI,TESLIMALINANTARIH,METREKARE,FIYAT,DURUM,Proje.ACIKLAMA,Proje.DRM  FROM Proje LEFT OUTER JOIN Hesap HP ON HP.ID = Proje.FIRMAID AND HP.ACCOUNTTYPE =1   WHERE   PROJETIP=3 and Proje.DRM=1 AND Proje.ID=" + EKB_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                gridLookUpEdit1.Properties.NullText = dr["HESAP"].ToString();
                gridLookUpEdit1.EditValue = dr["FIRMAID"].ToString();
                //gridLookUpEdit1.Text = dr["HESAP"].ToString();
                textEdit1.Text = dr["PROJEISMI"].ToString();
                dateTimePicker1.Value = Convert.ToDateTime(dr["TESLIMALINANTARIH"].ToString());
                textEdit2.Text = dr["METREKARE"].ToString();
                textEdit3.Text = dr["FIYAT"].ToString();
                comboBoxEdit1.Text = dr["DURUM"].ToString();
                memoEdit1.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }

        private void Record_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", 3);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit3.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "EKB İsmi:" + textEdit1.Text + "";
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
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE VERITIPI=3 AND DRM=1 AND KAYITID=" + EKB_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit3.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "EKB İsmi:" + textEdit1.Text + "";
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
            SqlCommand cmd = new SqlCommand("Delete Record  WHERE VERITIPI=3 AND KAYITID=" + EKB_ID + " ", bag);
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
                if (textEdit1.Text == "" || textEdit2.Text == "" || textEdit3.Text == "" || comboBoxEdit1.Text == "")
                {
                    MessageBox.Show("Lütfen zorunlu alanları doldurunuz..");
                }
                else
                {
                    if (EKB_Islemi == "Kaydet")
                    {
                        if (comboBoxEdit1.Text == "İPTAL EDİLDİ")
                        {
                            MessageBox.Show("Yeni proje kayıt durumu İptal Edildi yapılamaz..");
                        }
                        else
                        {
                            EKB_Kaydet();
                            Record_Kaydet();
                            FrmEKB frm = (FrmEKB)Application.OpenForms["FrmEKB"];
                            frm.EKBListele();
                            frm.gridControl1.Refresh();
                            this.Close();
                        }

                    }
                    else if (EKB_Islemi == "Guncelle")
                    {
                        EKB_Guncelle();
                        if (comboBoxEdit1.Text == "İPTAL EDİLDİ")
                        {
                            Record_Guncelle_Iptal();
                        }
                        else
                        {
                            Record_Guncelle();
                        }
                        FrmEKB frm = (FrmEKB)Application.OpenForms["FrmEKB"];
                        frm.EKBListele();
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

        private void gridLookUpEdit1_EditValueChanged_1(object sender, EventArgs e)
        {
            try
            {
                labelControl15.Text = gridLookUpEdit1.EditValue.ToString();
            }
            catch (Exception)
            { }
        }

        private void simpleButton3_Click_1(object sender, EventArgs e)
        {
            f_cari = new FrmCariHesap();
            f_cari.ShowDialog();
            Musteri_Listesi();
        }
    }
}