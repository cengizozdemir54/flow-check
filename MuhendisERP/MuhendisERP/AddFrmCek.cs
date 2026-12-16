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
    public partial class AddFrmCek : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmCek()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string Cek_Islemi;
        public static string Cek_Hareket_TIP;
        public static string Cek_ID;
        public static string Cek_SANTIYE_ID;
 
        int FIS_ID;
        FrmCariHesap f_Cari = null;
        string veritip;


        private void Musteri_Listesi()
        {
                bag.Open();
                adtr = new SqlDataAdapter("SELECT HESAP,YETKILI,GRUP,CEPTELEFONU,ID   FROM [MuhendisERP].[dbo].[Hesap]  WHERE ACCOUNTTYPE =1 AND DRM=1", bag);
                DataSet dt = new DataSet();
                adtr.Fill(dt, "Hesap");
                gridLookUpEdit1.Properties.DataSource = dt.Tables[0];
                gridLookUpEdit1.Properties.DisplayMember = "HESAP";
                gridLookUpEdit1.Properties.ValueMember = "ID";

                adtr.Dispose();
                bag.Close();
        }
        private void CekBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT Cek_Senet.ID,ISLEMTARIHI,FIRMAID,TUTAR,Cek_Senet.HESAPNO,Cek_Senet.BANKASUBE,Cek_Senet.BANKAADI,Cek_Senet.CEKNO,Cek_Senet.ACIKLAMA,HP.HESAP,DURUMU,VADETARIHI  FROM Cek_Senet LEFT OUTER JOIN Hesap HP ON HP.ID = Cek_Senet.FIRMAID AND HP.ACCOUNTTYPE IN (1,2,3)  where  Cek_Senet.DRM=1 AND VERITIP IN (13,14) and Cek_Senet.ID=" + Cek_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                gridLookUpEdit1.Properties.NullText = dr["HESAP"].ToString();
                gridLookUpEdit1.EditValue = dr["FIRMAID"].ToString();
                dateTimePicker1.Value = Convert.ToDateTime(dr["ISLEMTARIHI"].ToString());
                dateTimePicker2.Value = Convert.ToDateTime(dr["VADETARIHI"].ToString());
                textEdit1.Text = dr["TUTAR"].ToString();
                textEdit3.Text = dr["CEKNO"].ToString();
                textEdit2.Text = dr["BANKAADI"].ToString();
                textEdit4.Text = dr["BANKASUBE"].ToString();
                textEdit5.Text = dr["HESAPNO"].ToString();
                memoEdit1.Text = dr["ACIKLAMA"].ToString();
                comboBoxEdit1.Text = dr["DURUMU"].ToString();
            }
            bag.Close();
        }

        private void Odeme_Kaydet()
        {
                if (bag.State == ConnectionState.Closed) bag.Open();
                string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                SqlCommand komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", veritip);
                komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
                komut.Parameters.AddWithValue("@HESAPIDTO", 0);
                komut.Parameters.AddWithValue("@KAYITID", FIS_ID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit1.Text));
                komut.Parameters.AddWithValue("@ALACAK", 0);
                string RecordAciklama;
                RecordAciklama = Cek_Hareket_TIP + " : " + memoEdit1.Text + "";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();

        }
        private void Tahsilat_Kaydet()
        {
                if (bag.State == ConnectionState.Closed) bag.Open();
                string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                SqlCommand komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", veritip);
                komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
                komut.Parameters.AddWithValue("@HESAPIDTO", 0);
                komut.Parameters.AddWithValue("@KAYITID", FIS_ID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", 0);
                komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit1.Text));
                string RecordAciklama;
                RecordAciklama = Cek_Hareket_TIP + " : " + memoEdit1.Text + "";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();
        }

        private void Record_TG_Kaydet()
        {
           
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Cek_Senet (FIRMAID,VERITIP,SANTIYEID,ISLEMTARIHI,VADETARIHI,TUTAR,CEKNO,BANKAADI,BANKASUBE,HESAPNO,ACIKLAMA,DURUMU,DRM,USERID,LOGDATE) values (@FIRMAID,@VERITIP,@SANTIYEID,@ISLEMTARIHI,@VADETARIHI,@TUTAR,@CEKNO,@BANKAADI,@BANKASUBE,@HESAPNO,@ACIKLAMA,@DURUMU,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY()";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@FIRMAID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@VERITIP", veritip);
            komut.Parameters.AddWithValue("@SANTIYEID", Cek_SANTIYE_ID);
            komut.Parameters.AddWithValue("@ISLEMTARIHI", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@VADETARIHI", Convert.ToDateTime(dateTimePicker2.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@TUTAR", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@CEKNO", textEdit3.Text );
            komut.Parameters.AddWithValue("@BANKAADI", textEdit2.Text);
            komut.Parameters.AddWithValue("@BANKASUBE", textEdit4.Text);
            komut.Parameters.AddWithValue("@HESAPNO", textEdit5.Text);
            komut.Parameters.AddWithValue("@DURUMU", comboBoxEdit1.Text );
            string RecordAciklama;
            RecordAciklama = Cek_Hareket_TIP + " : " + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            FIS_ID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();

        }
        private void Record_TG_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Cek_Senet SET ISLEMTARIHI=@ISLEMTARIHI,VADETARIHI=@VADETARIHI,TUTAR=@TUTAR,CEKNO=@CEKNO,BANKAADI=@BANKAADI,DURUMU=@DURUMU,BANKASUBE=@BANKASUBE,HESAPNO=@HESAPNO,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + Cek_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@ISLEMTARIHI", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@VADETARIHI", Convert.ToDateTime(dateTimePicker2.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@TUTAR", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@CEKNO", textEdit3.Text);
            komut.Parameters.AddWithValue("@BANKAADI", textEdit2.Text);
            komut.Parameters.AddWithValue("@BANKASUBE", textEdit4.Text);
            komut.Parameters.AddWithValue("@HESAPNO", textEdit5.Text);
            string RecordAciklama;
            RecordAciklama = Cek_Hareket_TIP + " : " + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DURUMU", comboBoxEdit1.Text );
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }

        //--
        private void Tahsilat_Guncelle()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE  DRM=1 AND KAYITID=" + Cek_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", 0);
            komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit1.Text));
            string RecordAciklama;
            RecordAciklama = Cek_Hareket_TIP + " : " + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Odeme_Guncelle()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE  DRM=1 AND KAYITID=" + Cek_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = Cek_Hareket_TIP + " : " + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        //--

        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

            if (textEdit2.Text == "" || memoEdit1.Text == "" || textEdit1.Text == "" || labelControl15.Text =="0")
            {
                MessageBox.Show("Lütfen zorunlu alanları doldurunuz..");
            }
            else
            {
                if (Cek_Islemi == "Kaydet")
                {
                    Record_TG_Kaydet();
                    if (veritip == "13")
                    {
                        Odeme_Kaydet(); 
                    }
                    if (veritip == "14")
                    {
                        Tahsilat_Kaydet();
                    }
                    try
                    {
                        FrmCek frm = (FrmCek)Application.OpenForms["FrmCek"];
                        frm.CekListele();
                        frm.gridControl1.Refresh();
                        this.Close();
                    }
                    catch (Exception)
                    { this.Close(); }
                    

                }
                else if (Cek_Islemi == "Guncelle")
                {
                    Record_TG_Guncelle();
                    if (veritip == "13")
                    {
                        Odeme_Guncelle();
                    }
                    if (veritip == "14")
                    {
                        Tahsilat_Guncelle();
                    }
                    try
                    {
                        FrmCek frm = (FrmCek)Application.OpenForms["FrmCek"];
                        frm.CekListele();
                        frm.gridControl1.Refresh();
                        this.Close();
                    }
                    catch (Exception)
                    { this.Close(); }
                }
            }
        }
        private void AddFrmCek_Load(object sender, EventArgs e)
        {
            if (Cek_Hareket_TIP == "Verilen Çek/Senet") { veritip = "13"; }
            if (Cek_Hareket_TIP == "Alınan Çek/Senet") { veritip = "14"; }
            if (Cek_Islemi == "Kaydet")
            {
                Musteri_Listesi();
            }
            else
            {
                CekBilgileriniGetir();
                gridLookUpEdit1.Enabled = false;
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
            f_Cari = new FrmCariHesap();
            f_Cari.ShowDialog();
            Musteri_Listesi();
        }
    }
}