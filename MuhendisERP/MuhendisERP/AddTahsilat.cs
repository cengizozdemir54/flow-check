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
    public partial class AddTahsilat : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddTahsilat()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmSantiye afsantiye = null;
        int ProjeKaydedilenSonID;

        public static string TAHSILAT_ID;
        public static string TAHSILAT_ISLEM;
        public static string TAHSILAT_SANTIYE_ID;
        public static string TAHSILAT_SANTIYE_CARI_ID_X;
        public static string TAHSILAT_SANTIYE_CARI_ADI_X;
        public static string TAHSILAT_SANTIYE_CARI_ID_2;
        public static string TAHSILAT_TUTAR;

        private void Musteri_Listesi()
        {
                bag.Open();
                adtr = new SqlDataAdapter("SELECT HESAP,YETKILI,GRUP,CEPTELEFONU,ID   FROM [MuhendisERP].[dbo].[Hesap]  WHERE ACCOUNTTYPE IN (2,3) AND DRM=1 ", bag);
                DataSet dt = new DataSet();
                adtr.Fill(dt, "Hesap");
                gridLookUpEdit1.Properties.DataSource = dt.Tables[0];
                gridLookUpEdit1.Properties.DisplayMember = "HESAP";
                gridLookUpEdit1.Properties.ValueMember = "ID";
                adtr.Dispose();
                bag.Close();
        }

        private void Record_TG_Kaydet()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record_GT (SANTIYEID,HESAPID,VERITIP,TARIH,ACIKLAMA,NOTE,FIYAT,DURUM,DRM,USERID,LOGDATE) values (@SANTIYEID,@HESAPID,@VERITIP,@TARIH,@ACIKLAMA,@NOTE,@FIYAT,@DURUM,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY()";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@SANTIYEID", TAHSILAT_SANTIYE_ID);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@VERITIP", 12);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@NOTE", memoEdit2.Text);
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@DURUM", "-");
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            ProjeKaydedilenSonID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();

        }
        private void Record_TG_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record_GT SET TARIH=@TARIH,ACIKLAMA=@ACIKLAMA,NOTE=@NOTE,FIYAT=@FIYAT,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + TAHSILAT_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@NOTE", memoEdit2.Text);
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Record_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", 12);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", 0);
            komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit2.Text));
            string RecordAciklama;
            RecordAciklama = "Tahsilat :" + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

            if (bag.State == ConnectionState.Closed) bag.Open();
            ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", 12);
            komut.Parameters.AddWithValue("@HESAPID", TAHSILAT_SANTIYE_CARI_ID_2);
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", 0);
            komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit2.Text));
            RecordAciklama = "Tahsilat :" + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

            if (txtIskonto.Text =="" || txtIskonto.Text =="0")
            {}
            else
            {
                if (bag.State == ConnectionState.Closed) bag.Open();
                ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", 19);
                komut.Parameters.AddWithValue("@HESAPID", TAHSILAT_SANTIYE_CARI_ID_2);
                komut.Parameters.AddWithValue("@HESAPIDTO", 0);
                komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", 0);
                komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(txtIskonto.Text));
                RecordAciklama = "İskonto :" + memoEdit1.Text + "";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();
            }

        }
        private void Record_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE VERITIPI=12 AND DRM=1 AND KAYITID=" + TAHSILAT_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", 0);
            komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit2.Text));
            string RecordAciklama;
            RecordAciklama = "Gider :" + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

            if (txtIskonto.Text == "" || txtIskonto.Text == "0")
            { }
            else
            {
                if (bag.State == ConnectionState.Closed) bag.Open();
                ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE VERITIPI=19 AND DRM=1 AND KAYITID=" + TAHSILAT_ID + " ";
                komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", 0);
                komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(txtIskonto.Text));
                RecordAciklama = "İskonto :" + memoEdit1.Text + "";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();
            }
        }



        private void TahsilatBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT  Record_GT.ID,SANTIYEID,VERITIP,Record_GT.HESAPID,Record_GT.TARIH,Record_GT.ACIKLAMA,NOTE,FIYAT,DURUM,Record_GT.DRM,Record_GT.USERID,Record_GT.LOGDATE,HP.HESAP,ISK.ALACAK    FROM MuhendisERP.dbo.Record_GT LEFT OUTER JOIN Hesap HP ON HP.ID = Record_GT.HESAPID AND HP.ACCOUNTTYPE IN (1,2,3)  LEFT OUTER JOIN Record ISK ON ISK.KAYITID  = Record_GT.ID AND ISK.VERITIPI IN (19) WHERE VERITIP=12 AND Record_GT.ID=" + TAHSILAT_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                gridLookUpEdit1.Properties.NullText = dr["HESAP"].ToString();
                gridLookUpEdit1.EditValue = dr["HESAPID"].ToString();
                dateTimePicker1.Value = Convert.ToDateTime(dr["TARIH"].ToString());
                memoEdit1.Text = dr["ACIKLAMA"].ToString();
                memoEdit2.Text = dr["NOTE"].ToString();
                textEdit2.Text = dr["FIYAT"].ToString();
                txtIskonto.Text = dr["ALACAK"].ToString();
            }
            bag.Close();
        }

        private void AddTahsilat_Load(object sender, EventArgs e)
        {
            if (TAHSILAT_ISLEM == "Kaydet")
            {
                labelControl15.Text = TAHSILAT_SANTIYE_CARI_ID_X;
                gridLookUpEdit1.Properties.NullText = TAHSILAT_SANTIYE_CARI_ADI_X;
                gridLookUpEdit1.Enabled = false;
            }
            else if (TAHSILAT_ISLEM == "Guncelle")
            {
                //Musteri_Listesi();
                TahsilatBilgileriniGetir();
                gridLookUpEdit1.Enabled = false;
            }
            else if (TAHSILAT_ISLEM == "Kaydet2")
            {
                labelControl15.Text = TAHSILAT_SANTIYE_CARI_ID_X;
                textEdit2.Text = TAHSILAT_TUTAR;
                gridLookUpEdit1.Properties.NullText = TAHSILAT_SANTIYE_CARI_ADI_X;
                gridLookUpEdit1.Enabled = false;
            }

        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (TAHSILAT_ISLEM == "Kaydet")
            {
                Record_TG_Kaydet();
                Record_Kaydet();
                AddFrmSantiye frm = (AddFrmSantiye)Application.OpenForms["AddFrmSantiye"];
                //frm.SantiyeBilgileriniGetirGider();
                //frm.gridControl1.Refresh();
                this.Close();

            }
            else if (TAHSILAT_ISLEM == "Guncelle")
            {
                Record_TG_Guncelle();
                Record_Guncelle();
                AddFrmSantiye frm = (AddFrmSantiye)Application.OpenForms["AddFrmSantiye"];
                //frm.SantiyeBilgileriniGetirGider();
                //frm.gridControl1.Refresh();
                this.Close();
            }
            else if (TAHSILAT_ISLEM == "Kaydet2")
            {
                Record_TG_Kaydet();
                Record_Kaydet();
                AddFrmSantiye frm = (AddFrmSantiye)Application.OpenForms["AddFrmSantiye"];
                //frm.SantiyeBilgileriniGetirGider();
                //frm.gridControl1.Refresh();
                this.Close();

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
    }
}