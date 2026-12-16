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
    public partial class AddFrmHesapVirman : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmHesapVirman()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        int ProjeKaydedilenSonID;

        private void Musteri_Listesi()
        {
            bag.Open();
            adtr = new SqlDataAdapter("SELECT HESAP,YETKILI,GRUP,CEPTELEFONU,ID   FROM [MuhendisERP].[dbo].[Hesap]  WHERE ACCOUNTTYPE  IN (2,3) AND DRM=1", bag);
            DataSet dt = new DataSet();
            adtr.Fill(dt, "Hesap");
            gridLookUpEdit1.Properties.DataSource = dt.Tables[0];
            gridLookUpEdit1.Properties.DisplayMember = "HESAP";
            gridLookUpEdit1.Properties.ValueMember = "ID";
            adtr.Dispose();
            bag.Close();
        }
        private void Musteri_Listesi2()
        {
            bag.Open();
            adtr = new SqlDataAdapter("SELECT HESAP,YETKILI,GRUP,CEPTELEFONU,ID   FROM [MuhendisERP].[dbo].[Hesap]  WHERE ACCOUNTTYPE  IN (2,3) AND DRM=1", bag);
            DataSet dt = new DataSet();
            adtr.Fill(dt, "Hesap");
            gridLookUpEdit2.Properties.DataSource = dt.Tables[0];
            gridLookUpEdit2.Properties.DisplayMember = "HESAP";
            gridLookUpEdit2.Properties.ValueMember = "ID";
            adtr.Dispose();
            bag.Close();
        }
        private void Virman()
        {
           
                if (bag.State == ConnectionState.Closed) bag.Open();
                string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                SqlCommand komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", 18);
                komut.Parameters.AddWithValue("@HESAPID",Convert.ToInt32(labelControl15.Text));
                komut.Parameters.AddWithValue("@HESAPIDTO", Convert.ToInt32(labelControl16.Text));
                komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit2.Text));
                komut.Parameters.AddWithValue("@ALACAK", 0);
                string RecordAciklama;
                RecordAciklama = "Virman :" + memoEdit1.Text + "";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();


                if (bag.State == ConnectionState.Closed) bag.Open();
                ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", 18);
                komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl16.Text));
                komut.Parameters.AddWithValue("@HESAPIDTO", Convert.ToInt32(labelControl15.Text));
                komut.Parameters.AddWithValue("@KAYITID", ProjeKaydedilenSonID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", 0);
                komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit2.Text));
                RecordAciklama = "Virman :" + memoEdit1.Text + "";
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
            string ekle = "insert into Record_GT (SANTIYEID,HESAPID,VERITIP,TARIH,ACIKLAMA,NOTE,FIYAT,DURUM,DRM,USERID,LOGDATE) values (@SANTIYEID,@HESAPID,@VERITIP,@TARIH,@ACIKLAMA,@NOTE,@FIYAT,@DURUM,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY()";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@SANTIYEID", 0);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@VERITIP", 18);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            string RecordAciklama;
            RecordAciklama = "Virman :" + memoEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@NOTE", "-");
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@DURUM", "-");
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            ProjeKaydedilenSonID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();

        }
        private void AddFrmHesapVirman_Load(object sender, EventArgs e)
        {
            Musteri_Listesi();
            Musteri_Listesi2();
        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (labelControl15.Text =="0" || labelControl16.Text =="0")
            {
                MessageBox.Show("Lütfen virman yapacağınız hesapları seçiniz");
            }
            else
            {
                Record_TG_Kaydet();
                Virman();
                FrmKasa frm = (FrmKasa)Application.OpenForms["FrmKasa"];
                frm.Kasalistele();
                frm.gridControl1.Refresh();
                //FrmBanka frm2 = (FrmBanka)Application.OpenForms["FrmBanka"];
                //frm2.Bankalistele();
                //frm2.gridControl1.Refresh();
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
        private void gridLookUpEdit2_EditValueChanged(object sender, EventArgs e)
        {
            try
            {
                labelControl16.Text = gridLookUpEdit2.EditValue.ToString();
            }
            catch (Exception)
            { }
        }
    }
}