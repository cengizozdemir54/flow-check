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
    public partial class AddSozlesmeDIsler : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddSozlesmeDIsler()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmSantiye afsantiye = null;
        int ProjeKaydedilenSonID;
        
        
        private void Fatura_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into ServisDurum (SERVISID      ,TARIH      ,DURUM      ,ACIKLAMA      ,DRM      ,USERID      ,LOGDATE) VALUES (@SERVISID      ,@TARIH      ,@DURUM      ,@ACIKLAMA      ,@DRM      ,@USERID      ,@LOGDATE) ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@SERVISID", SOZ_D_ISLER_SANTIYE_ID);
            komut.Parameters.AddWithValue("@DURUM", comboBoxEdit1.Text );
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit2.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void Fatura_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  ServisDurum SET TARIH=@TARIH,DURUM=@DURUM,ACIKLAMA=@ACIKLAMA,DRM=@DRM,USERID=@USERID,LOGDATE=@LOGDATE  WHERE ID=" + SOZ_D_ISLER_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@DURUM", comboBoxEdit1.Text);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit2.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }

        private void SozlesmeDISLERBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "  SELECT  * FROM ServisDurum  WHERE  ID =" + SOZ_D_ISLER_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                dateTimePicker1.Value = Convert.ToDateTime(dr["TARIH"].ToString());
                comboBoxEdit1.Text = dr["DURUM"].ToString();
                memoEdit2.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }


        public static string SOZ_D_ISLER_ID;
        public static string SOZ_D_ISLER_ISLEM;
        public static string SOZ_D_ISLER_SANTIYE_ID;

        private void AddSozlesmeDIsler_Load(object sender, EventArgs e)
        {
            if (SOZ_D_ISLER_ISLEM == "Kaydet")
            {
               
            }
            else if (SOZ_D_ISLER_ISLEM == "Guncelle")
            {
              
                SozlesmeDISLERBilgileriniGetir();
            
            }
        }

        private void SiparisDurum_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Proje SET DURUM=(SELECT TOP 1 DURUM FROM ServisDurum WHERE DRM=1 AND SERVISID=" + SOZ_D_ISLER_SANTIYE_ID + " ORDER BY ID DESC) WHERE  ID=" + SOZ_D_ISLER_SANTIYE_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }

      

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            if (SOZ_D_ISLER_ISLEM == "Kaydet")
            {
                    Fatura_Kaydet();
                    SiparisDurum_Guncelle();
                    if (comboBoxEdit1.Text == "TAMAMLANDI")
                    {

                    }
                    AddRuhsatProjeIslem  frm = (AddRuhsatProjeIslem)Application.OpenForms["AddRuhsatProjeIslem"];
                    frm.ServisdurumListesi ();
                    frm.gridControl4.Refresh();
                    this.Close();

            }
            else if (SOZ_D_ISLER_ISLEM == "Guncelle")
            {
                Fatura_Guncelle();
                SiparisDurum_Guncelle();
                if (comboBoxEdit1.Text == "TAMAMLANDI")
                {

                }
                AddRuhsatProjeIslem frm = (AddRuhsatProjeIslem)Application.OpenForms["AddRuhsatProjeIslem"];
                frm.ServisdurumListesi();
                frm.gridControl4.Refresh();
                this.Close();
            }
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
       
    }
}