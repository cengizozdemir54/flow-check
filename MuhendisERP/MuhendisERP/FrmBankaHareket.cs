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
    public partial class FrmBankaHareket : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmBankaHareket()
        {
            InitializeComponent();
        }

        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        //int ProjeKaydedilenSonID;
        int FIS_ID;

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
        public static string Banka_Hareket_Islemi;
        public static string Banka_Hareket_TIP;
        public static string Banka_Hareket_ID;
        public static string Banka_ID;
        public static string Banka_Santiye_ID = "0";
        string veritip;

        private void Odeme_Kaydet()
        {
            //if (labelControl15.Text == "0")
            //{
            //    if (bag.State == ConnectionState.Closed) bag.Open();
            //    string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            //    SqlCommand komut = new SqlCommand(ekle, bag);
            //    komut.Parameters.AddWithValue("@VERITIPI", veritip);
            //    komut.Parameters.AddWithValue("@HESAPID", Banka_ID);
            //    komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            //    komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
            //    komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            //    komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit2.Text));
            //    komut.Parameters.AddWithValue("@ALACAK", 0);
            //    string RecordAciklama;
            //    RecordAciklama = "Kasa Ödeme :" + memoEdit1.Text + "";
            //    komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            //    komut.Parameters.AddWithValue("@DRM", 1);
            //    komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            //    komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            //    komut.ExecuteNonQuery();
            //    bag.Close();
            //}
            //else
            //{
                if (bag.State == ConnectionState.Closed) bag.Open();
                string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                SqlCommand komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", veritip);
                komut.Parameters.AddWithValue("@HESAPID", Banka_ID);
                komut.Parameters.AddWithValue("@HESAPIDTO", 0);
                komut.Parameters.AddWithValue("@KAYITID", FIS_ID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", 0);
                komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit2.Text));
                string RecordAciklama;
                RecordAciklama = "Banka Ödeme, Ödeme Şekli :" + comboBoxEdit1 .Text + " " + memoEdit1.Text + "";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();


                if (bag.State == ConnectionState.Closed) bag.Open();
                ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", veritip);
                komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
                komut.Parameters.AddWithValue("@HESAPIDTO", 0);
                komut.Parameters.AddWithValue("@KAYITID", FIS_ID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", 0);
                komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit2.Text));
                RecordAciklama = "Banka Ödeme, Ödeme Şekli :" + comboBoxEdit1.Text + " " + memoEdit1.Text + "";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();
            //}

        }
        private void Tahsilat_Kaydet()
        {
            //if (labelControl15.Text == "0")
            //{
            //    if (bag.State == ConnectionState.Closed) bag.Open();
            //    string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            //    SqlCommand komut = new SqlCommand(ekle, bag);
            //    komut.Parameters.AddWithValue("@VERITIPI", veritip);
            //    komut.Parameters.AddWithValue("@HESAPID", Kasa_ID);
            //    komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            //    komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
            //    komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            //    komut.Parameters.AddWithValue("@BORC", 0);
            //    komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit2.Text));
            //    string RecordAciklama;
            //    RecordAciklama = "Kasa Tahsilat :" + memoEdit1.Text + "";
            //    komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            //    komut.Parameters.AddWithValue("@DRM", 1);
            //    komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            //    komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            //    komut.ExecuteNonQuery();
            //    bag.Close();
            //}
            //else
            //{
                if (bag.State == ConnectionState.Closed) bag.Open();
                string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                SqlCommand komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", veritip);
                komut.Parameters.AddWithValue("@HESAPID", Banka_ID);
                komut.Parameters.AddWithValue("@HESAPIDTO", 0);
                komut.Parameters.AddWithValue("@KAYITID", FIS_ID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit2.Text));
                komut.Parameters.AddWithValue("@ALACAK", 0);
                string RecordAciklama;
                RecordAciklama = "Banka Tahsilat, Ödeme Şekli :" + comboBoxEdit1.Text + " " + memoEdit1.Text + "";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();


                if (bag.State == ConnectionState.Closed) bag.Open();
                ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", veritip);
                komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
                komut.Parameters.AddWithValue("@HESAPIDTO", 0);
                komut.Parameters.AddWithValue("@KAYITID", FIS_ID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit2.Text));
                komut.Parameters.AddWithValue("@ALACAK",0);
                RecordAciklama = "Banka Tahsilat, Ödeme Şekli :" + comboBoxEdit1.Text + " " + memoEdit1.Text + "";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();
            //}
        }

        private void Record_TG_Kaydet()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record_GT (SANTIYEID,HESAPID,VERITIP,TARIH,ACIKLAMA,NOTE,FIYAT,DURUM,DRM,USERID,LOGDATE) values (@SANTIYEID,@HESAPID,@VERITIP,@TARIH,@ACIKLAMA,@NOTE,@FIYAT,@DURUM,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY()";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@SANTIYEID", Banka_Santiye_ID);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@VERITIP", veritip);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            string RecordAciklama;
            RecordAciklama = "Banka Ödeme :" + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@NOTE", "-");
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@DURUM", "-");
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            FIS_ID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();

        }
        private void Record_TG_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record_GT SET TARIH=@TARIH,ACIKLAMA=@ACIKLAMA,NOTE=@NOTE,FIYAT=@FIYAT,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + Banka_Hareket_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            string RecordAciklama;
            RecordAciklama = "Banka Ödeme :" + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@NOTE", "-");
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }

        //--
        private void Tahsilat_Guncelle()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE  DRM=1 AND KAYITID=" + Banka_Hareket_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", 0);
            komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit2.Text));
            string RecordAciklama;
            RecordAciklama = "Banka Tahsilat, Ödeme Şekli :" + comboBoxEdit1.Text + " " + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Odeme_Guncelle()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE  DRM=1 AND KAYITID=" + Banka_Hareket_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "Banka Ödeme, Ödeme Şekli :" + comboBoxEdit1.Text + " " + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Record_Guncelle_Iptal()
        {

            bag.Open();
            SqlCommand cmd = new SqlCommand("Delete Record  WHERE VERITIPI=" + veritip.ToString() + " AND KAYITID=" +  Banka_Hareket_ID + " ", bag);
            cmd.ExecuteNonQuery();
            bag.Close();

        }
        //--

        private void UygulamaProjeBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT Record_GT.ID,TARIH,HESAPID,FIYAT,Record_GT.ACIKLAMA,VERITIP,HP.HESAP  FROM Record_GT LEFT OUTER JOIN Hesap HP ON HP.ID = Record_GT.HESAPID AND HP.ACCOUNTTYPE IN (1,2,3)  where  Record_GT.DRM=1  AND Record_GT.ID= " + Banka_Hareket_ID  + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                gridLookUpEdit1.Properties.NullText = dr["HESAP"].ToString();
                gridLookUpEdit1.EditValue = dr["HESAPID"].ToString();
                dateTimePicker1.Value = Convert.ToDateTime(dr["TARIH"].ToString());
                textEdit2.Text = dr["FIYAT"].ToString();
                memoEdit1.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }
        private void FrmBankaHareket_Load(object sender, EventArgs e)
        {
            if (Banka_Hareket_TIP == "Ödeme") { veritip = "6"; }
            if (Banka_Hareket_TIP == "Tahsilat") { veritip = "7"; }
            if (Banka_Hareket_Islemi  == "Kaydet")
            {
                Musteri_Listesi();
            }
            else
            {
                UygulamaProjeBilgileriniGetir();
                gridLookUpEdit1.Enabled = false;
            }
        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

            if (textEdit2.Text == "" || memoEdit1.Text == "")
            {
                MessageBox.Show("Lütfen zorunlu alanları doldurunuz..");
            }
            else
            {
                if (Banka_Hareket_Islemi == "Kaydet")
                {
                    Record_TG_Kaydet();
                    if (veritip == "6")
                    {
                        Odeme_Kaydet();
                        
                    }
                    if (veritip == "7")
                    {
                        Tahsilat_Kaydet();
                    }
                    try
                    {
                        FrmBanka frm = (FrmBanka)Application.OpenForms["FrmBanka"];
                        frm.Bankalistele();
                        frm.gridControl1.Refresh();
                        
                    }
                    catch (Exception)
                    {
                    }
                    this.Close();
                }
                else if (Banka_Hareket_Islemi == "Guncelle")
                {
                    Record_TG_Guncelle();
                    
                    
                    if (veritip == "6" || veritip == "11")
                    {
                        Odeme_Guncelle();
                    }
                    if (veritip == "7" || veritip == "12")
                    {
                        Tahsilat_Guncelle();
                    }
                    try
                    {
                        FrmBanka frm = (FrmBanka)Application.OpenForms["FrmBanka"];
                        frm.Bankalistele();
                        frm.gridControl1.Refresh();

                    }
                    catch (Exception)
                    {
                    }
                    this.Close();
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

        private void ribbonControl_Click(object sender, EventArgs e)
        {

        }
    }
}