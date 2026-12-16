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
    public partial class AddIsAnlasma : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddIsAnlasma()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string IsAnlasma_Islemi;
        public static string IsAnlasma_ID;
        public static string IsAnlasma_SANTIYE_ID;
        int FaturaID;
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
        private void Fatura_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Is_Anlasma (SANTIYEID,FIRMAID,TARIH,YETKILI,TELEFON,FIYAT,ACIKLAMA,DRM,USERID,LOGDATE) values (@SANTIYEID,@FIRMAID,@TARIH,@YETKILI,@TELEFON,@FIYAT,@ACIKLAMA,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY() ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@SANTIYEID", IsAnlasma_SANTIYE_ID);
            komut.Parameters.AddWithValue("@FIRMAID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@YETKILI", textEdit1.Text);
            komut.Parameters.AddWithValue("@TELEFON", textEdit3.Text);
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit2.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            FaturaID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();
        }
        private void Fatura_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Is_Anlasma SET TARIH=@TARIH,YETKILI=@YETKILI,TELEFON=@TELEFON,FIYAT=@FIYAT,ACIKLAMA=@ACIKLAMA,DRM=@DRM,USERID=@USERID,LOGDATE=@LOGDATE WHERE ID=" + IsAnlasma_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@YETKILI", textEdit1.Text);
            komut.Parameters.AddWithValue("@TELEFON", textEdit3.Text);
            komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit2.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
            }
        private void IsAnlasmaBilgileriniGetir()
            {
                if (bag.State == ConnectionState.Closed) bag.Open();
                kmt.Connection = bag;
                kmt.CommandText = "SELECT  Is_Anlasma.ID,SANTIYEID,FIRMAID,TARIH,Is_Anlasma.YETKILI,Is_Anlasma.ACIKLAMA,FIYAT,Is_Anlasma.ACIKLAMA,Is_Anlasma.DRM,Is_Anlasma.USERID,Is_Anlasma.LOGDATE,HP.HESAP,Is_Anlasma.TELEFON   FROM MuhendisERP.dbo.Is_Anlasma LEFT OUTER JOIN Hesap HP ON HP.ID = Is_Anlasma.FIRMAID AND HP.ACCOUNTTYPE IN(1,2,3)  WHERE  Is_Anlasma.ID =" + IsAnlasma_ID + "";
                kmt.ExecuteNonQuery();
                SqlDataReader dr = kmt.ExecuteReader();
                if (dr.Read())
                {
                    gridLookUpEdit1.Properties.NullText = dr["HESAP"].ToString();
                    gridLookUpEdit1.EditValue = dr["FIRMAID"].ToString();
                    dateTimePicker1.Value = Convert.ToDateTime(dr["TARIH"].ToString());
                    textEdit1.Text = dr["YETKILI"].ToString();
                    textEdit3.Text = dr["TELEFON"].ToString();
                    textEdit2.Text = dr["FIYAT"].ToString();
                    memoEdit2.Text = dr["ACIKLAMA"].ToString();
                }
                bag.Close();
            }

       
        private void AddIsAnlasma_Load(object sender, EventArgs e)
        {
            if (IsAnlasma_Islemi == "Kaydet")
            {
                Musteri_Listesi();
            }
            else if (IsAnlasma_Islemi == "Guncelle")
            {
                IsAnlasmaBilgileriniGetir();
                gridLookUpEdit1.Enabled = false;
            }
        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (IsAnlasma_Islemi == "Kaydet")
            {
                    Fatura_Kaydet();
                    AddFrmSantiye frm = (AddFrmSantiye)Application.OpenForms["AddFrmSantiye"];
                    frm.SantiyeIsAnlasmalariGetir();
                    frm.gridControl3.Refresh();
                    this.Close();
            }
            else if (IsAnlasma_Islemi == "Guncelle")
            {
                    Fatura_Guncelle();
                    AddFrmSantiye frm = (AddFrmSantiye)Application.OpenForms["AddFrmSantiye"];
                    frm.SantiyeIsAnlasmalariGetir();
                    frm.gridControl3.Refresh();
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