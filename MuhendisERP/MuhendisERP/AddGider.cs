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
    public partial class AddGider : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddGider()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmSantiye afsantiye = null;
        int ProjeKaydedilenSonID;

        public static string GIDER_ID;
        public static string GIDER_ISLEM;
        public static string GIDER_SANTIYE_ID;

        private void Musteri_Listesi()
        {
            if (comboBoxEdit1.Text == "Ödendi" || comboBoxEdit1.Text == "Ödenmedi")
            {
                bag.Open();

                if (comboBoxEdit1.Text == "Ödendi")
                {
                    adtr = new SqlDataAdapter("SELECT HESAP,YETKILI,GRUP,CEPTELEFONU,ID   FROM [MuhendisERP].[dbo].[Hesap]  WHERE ACCOUNTTYPE IN (2,3) AND DRM=1", bag);
                }
                else if (comboBoxEdit1.Text == "Ödenmedi")
                {
                    adtr = new SqlDataAdapter("SELECT HESAP,YETKILI,GRUP,CEPTELEFONU,ID   FROM [MuhendisERP].[dbo].[Hesap]  WHERE ACCOUNTTYPE =1 AND DRM=1", bag);
                }

                DataSet dt = new DataSet();
                adtr.Fill(dt, "Hesap");
                gridLookUpEdit1.Properties.DataSource = dt.Tables[0];
                gridLookUpEdit1.Properties.DisplayMember = "HESAP";
                gridLookUpEdit1.Properties.ValueMember = "ID";

                adtr.Dispose();
                bag.Close();
            }
            else
            {
                bag.Open();

                adtr = new SqlDataAdapter("SELECT HESAP,YETKILI,GRUP,CEPTELEFONU,ID   FROM [MuhendisERP].[dbo].[Hesap]  WHERE 1=0", bag);
                DataSet dt = new DataSet();
                adtr.Fill(dt, "Hesap");
                gridLookUpEdit1.Properties.DataSource = dt.Tables[0];
                gridLookUpEdit1.Properties.DisplayMember = "HESAP";
                gridLookUpEdit1.Properties.ValueMember = "ID";

                adtr.Dispose();
                bag.Close();
            }
               

        }
        private void Record_TG_Kaydet()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record_GT (SANTIYEID,HESAPID,VERITIP,TARIH,ACIKLAMA,NOTE,FIYAT,DURUM,DRM,USERID,LOGDATE) values (@SANTIYEID,@HESAPID,@VERITIP,@TARIH,@ACIKLAMA,@NOTE,@FIYAT,@DURUM,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY()";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@SANTIYEID", GIDER_SANTIYE_ID);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@VERITIP", 11);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text );
            komut.Parameters.AddWithValue("@NOTE", memoEdit2.Text);
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@DURUM", comboBoxEdit1.Text );
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            ProjeKaydedilenSonID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();

        }
        private void Record_TG_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record_GT SET TARIH=@TARIH,ACIKLAMA=@ACIKLAMA,NOTE=@NOTE,FIYAT=@FIYAT,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + GIDER_ID + " ";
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
            komut.Parameters.AddWithValue("@VERITIPI", 11);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "Gider :" + memoEdit1.Text + "";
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
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE VERITIPI=11 AND DRM=1 AND KAYITID=" + GIDER_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "Gider :" + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }

        private void Record_Kaydet2()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", 11);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", 0);
            komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit2.Text));
            string RecordAciklama;
            RecordAciklama = "Gider :" + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Record_Guncelle2()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE VERITIPI=11 AND DRM=1 AND KAYITID=" + GIDER_ID + " ";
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
        }

        private void GiderBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT  Record_GT.ID,SANTIYEID,VERITIP,HESAPID,TARIH,Record_GT.ACIKLAMA,NOTE,FIYAT,DURUM,Record_GT.DRM,Record_GT.USERID,Record_GT.LOGDATE,HP.HESAP   FROM MuhendisERP.dbo.Record_GT LEFT OUTER JOIN Hesap HP ON HP.ID = Record_GT.HESAPID AND HP.ACCOUNTTYPE IN (1,2,3)  WHERE VERITIP=11 AND Record_GT.ID=" + GIDER_ID + "";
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
                comboBoxEdit1.Text = dr["DURUM"].ToString();
            }
            bag.Close();
        }

        private void comboBoxEdit1_Validated(object sender, EventArgs e)
        {
            Musteri_Listesi();
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (GIDER_ISLEM == "Kaydet")
            {
                if (comboBoxEdit1.Text =="Ödendi")
                {
                    Record_TG_Kaydet();
                    Record_Kaydet();
                    AddFrmSantiye frm = (AddFrmSantiye)Application.OpenForms["AddFrmSantiye"];
                    frm.SantiyeBilgileriniGetirGider();
                    frm.gridControl1.Refresh();
                    this.Close();
                }
                else if (comboBoxEdit1.Text == "Ödenmedi")
                {
                    Record_TG_Kaydet();
                    Record_Kaydet2();
                    AddFrmSantiye frm = (AddFrmSantiye)Application.OpenForms["AddFrmSantiye"];
                    frm.SantiyeBilgileriniGetirGider();
                    frm.gridControl1.Refresh();
                    this.Close();
                }
              

            }
            else if (GIDER_ISLEM == "Guncelle")
            {
                if (comboBoxEdit1.Text == "Ödendi")
                {
                    Record_TG_Guncelle();
                    Record_Guncelle();
                    AddFrmSantiye frm = (AddFrmSantiye)Application.OpenForms["AddFrmSantiye"];
                    frm.SantiyeBilgileriniGetirGider();
                    frm.gridControl1.Refresh();
                    this.Close();
                }
                else if (comboBoxEdit1.Text == "Ödenmedi")
                {
                    Record_TG_Guncelle();
                    Record_Guncelle2();
                    AddFrmSantiye frm = (AddFrmSantiye)Application.OpenForms["AddFrmSantiye"];
                    frm.SantiyeBilgileriniGetirGider();
                    frm.gridControl1.Refresh();
                    this.Close();
                }
              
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
        private void AddGider_Load(object sender, EventArgs e)
        {
            if (GIDER_ISLEM == "Kaydet")
            {
                Musteri_Listesi();
            }
            else if (GIDER_ISLEM == "Guncelle")
            {
                //Musteri_Listesi();
                GiderBilgileriniGetir();
                gridLookUpEdit1.Enabled = false;
                comboBoxEdit1.Enabled = false;
            }
        }
    }
}