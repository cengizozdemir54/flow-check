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
    public partial class AddFrmFatura : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmFatura()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string Fatura_Islemi;
        public static string Fatura_Tipi;
        public static string Fatura_ID;
        FrmCariHesap f_cari = null;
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
            string ekle = "insert into Fatura (FATURATIPI,TARIH,FATURANO,FIRMAID,TUTAR,KDV,TOPLAMTUTAR,ACIKLAMA,DRM,USERID,LOGDATE) values (@FATURATIPI,@TARIH,@FATURANO,@FIRMAID,@TUTAR,@KDV,@TOPLAMTUTAR,@ACIKLAMA,@DRM,@USERID,@LOGDATE) SELECT SCOPE_IDENTITY() ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@FATURATIPI", textEdit4.Text );
            komut.Parameters.AddWithValue("@FIRMAID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@FATURANO", textEdit3.Text );
            komut.Parameters.AddWithValue("@TUTAR", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@KDV", Convert.ToDecimal(textEdit1.Text.Replace ("%","")));
            komut.Parameters.AddWithValue("@TOPLAMTUTAR", Convert.ToDecimal(textEdit6.Text));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            FaturaID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();
        }
        private void Fatura_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Fatura SET TARIH=@TARIH,FATURANO=@FATURANO,TUTAR=@TUTAR,KDV=@KDV,TOPLAMTUTAR=@TOPLAMTUTAR,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE ID=" + Fatura_ID + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@FATURANO", textEdit3.Text);
            komut.Parameters.AddWithValue("@TUTAR", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@KDV", Convert.ToDecimal(textEdit1.Text.Replace("%", "")));
            komut.Parameters.AddWithValue("@TOPLAMTUTAR", Convert.ToDecimal(textEdit6.Text));
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void FaturaBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT Fatura.ID,FATURATIPI,TARIH,FATURANO,FIRMAID,TUTAR,KDV,TOPLAMTUTAR,Fatura.ACIKLAMA,Fatura.DRM,Fatura.USERID,Fatura.LOGDATE,HP.HESAP  FROM Fatura LEFT OUTER JOIN Hesap HP ON HP.ID = Fatura.FIRMAID AND HP.ACCOUNTTYPE =1  where  Fatura.DRM=1 and Fatura.ID=" + Fatura_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                gridLookUpEdit1.Properties.NullText = dr["HESAP"].ToString();
                gridLookUpEdit1.EditValue = dr["FIRMAID"].ToString();
                textEdit4.Text = dr["FATURATIPI"].ToString();
                dateTimePicker1.Value = Convert.ToDateTime(dr["TARIH"].ToString());
                textEdit3.Text = dr["FATURANO"].ToString();
              
                textEdit2.Text = dr["TUTAR"].ToString();
                textEdit1.Text = dr["KDV"].ToString();
                textEdit6.Text = dr["TOPLAMTUTAR"].ToString();
                memoEdit1.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }

        private void AddFrmFatura_Load(object sender, EventArgs e)
        {
            if (Fatura_Islemi == "Kaydet")
            {
                Musteri_Listesi();
                textEdit4.Text = Fatura_Tipi;
            }
            else if (Fatura_Islemi == "Guncelle")
            {
                //Musteri_Listesi();
                FaturaBilgileriniGetir();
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
                if (textEdit1.Text == "" || textEdit2.Text == "" || textEdit3.Text == "" || textEdit6.Text == "")
                {
                    MessageBox.Show("Lütfen zorunlu alanları doldurunuz..");
                }
                else
                {
                    if (Fatura_Islemi == "Kaydet")
                    {
                        
                        Fatura_Kaydet();
                        FrmFatura frm = (FrmFatura)Application.OpenForms["FrmFatura"];
                        frm.FaturaListele ();
                        frm.gridControl1.Refresh();
                        this.Close();
                   
                    }
                    else if (Fatura_Islemi == "Guncelle")
                    {
                        Fatura_Guncelle();
                        FrmFatura frm = (FrmFatura)Application.OpenForms["FrmFatura"];
                        frm.FaturaListele();
                        frm.gridControl1.Refresh();
                        this.Close();
                    }

                }
            }
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
        private void simpleButton3_Click(object sender, EventArgs e)
        {
            f_cari = new FrmCariHesap();
            f_cari.ShowDialog();
            Musteri_Listesi();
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
        decimal tutar, kdv,toplam;

        private void textEdit1_EditValueChanged(object sender, EventArgs e)
        {
            try
            {
                tutar = Convert.ToDecimal(textEdit2.Text);
                kdv = Convert.ToDecimal(textEdit1.Text.Replace ("%",""));
                toplam = tutar + ((tutar * kdv) / 100);
                textEdit6.Text = toplam.ToString();
            }
            catch (Exception)
            {
            }
        }
        private void textEdit2_EditValueChanged(object sender, EventArgs e)
        {
            try
            {
                tutar =Convert.ToDecimal ( textEdit2.Text);
                kdv = Convert.ToDecimal(textEdit1.Text.Replace("%", ""));
                toplam = tutar+ ((tutar * kdv)/100);
                textEdit6.Text = toplam.ToString();
            }
            catch (Exception)
            {
            }
        }
    }
}