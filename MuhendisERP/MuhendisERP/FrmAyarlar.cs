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
    public partial class FrmAyarlar : DevExpress.XtraEditors.XtraForm
    {
        public FrmAyarlar()
        {
            InitializeComponent();
        }

        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();

        public void HareketListele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Record.KAYITID ,Record.ID,TARIH,HESAPID, -(1 * (BORC) - (ALACAK)) AS TUTAR,Record.ACIKLAMA,VT.TANIM_TIP ,HP.HESAP,VERITIPI ,Record.DRM,US.USERNAME FROM Record LEFT OUTER JOIN Hesap HP ON HP.ID = Record.HESAPID AND HP.ACCOUNTTYPE IN (1,2,3) LEFT OUTER JOIN Veri_Tip VT ON VT.TIP = Record .VERITIPI LEFT OUTER JOIN [User] US ON US.ID = Record.[USERID] ORDER BY Record.ID  DESC ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Record");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void HareketListele2()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Record_GT.ID,Record_GT.TARIH ,HESAPID, Record_GT.FIYAT AS TUTAR,Record_GT.ACIKLAMA ,VT.TANIM_TIP ,HP.HESAP ,VERITIP ,ST.SANTIYEADI AS KAYITID ,Record_GT.DRM,US.USERNAME FROM Record_GT LEFT OUTER JOIN Hesap HP ON HP.ID = Record_GT.HESAPID AND HP.ACCOUNTTYPE IN (1,2,3)  LEFT OUTER JOIN Veri_Tip VT ON VT.TIP = Record_GT .VERITIP   LEFT OUTER JOIN Santiye ST ON ST.ID = Record_GT.SANTIYEID LEFT OUTER JOIN [User] US ON US.ID = Record_GT.[USERID]  ORDER BY Record_GT.ID DESC ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Record_GT");
            gridControl2.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void KullaniciListele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT * FROM [User] ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "[User]");
            gridControl3.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void FrmAyarlar_Load(object sender, EventArgs e)
        {
            HareketListele();
            HareketListele2();
            KullaniciListele();
        }

        private void repositoryItemButtonEdit1_Click(object sender, EventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Update Record Set DRM=0  WHERE ID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();
                HareketListele();
                gridControl1.Refresh();
            }
        }

        private void repositoryItemButtonEdit2_Click(object sender, EventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Update Record_GT Set DRM=0  WHERE ID='" + gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();
                HareketListele2();
                gridControl1.Refresh();
            }
        }

        private void gridControl1_Click(object sender, EventArgs e)
        {

        }


        private void User_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into [User] (USERNAME,TELEFON,GOREV,ACIKLAMA,PASSWORD) values (@USERNAME,@TELEFON,@GOREV,@ACIKLAMA,@PASSWORD)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@USERNAME", textEdit1.Text );
            komut.Parameters.AddWithValue("@PASSWORD", textEdit2.Text );
            komut.Parameters.AddWithValue("@TELEFON", textEdit3.Text );
            komut.Parameters.AddWithValue("@GOREV", textEdit4.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text );
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void User_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE [User] SET USERNAME=@USERNAME,TELEFON=@TELEFON,GOREV=@GOREV,ACIKLAMA=@ACIKLAMA,PASSWORD=@PASSWORD WHERE ID=" + label15.Text  + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@USERNAME", textEdit1.Text);
            komut.Parameters.AddWithValue("@PASSWORD", textEdit2.Text);
            komut.Parameters.AddWithValue("@TELEFON", textEdit3.Text);
            komut.Parameters.AddWithValue("@GOREV", textEdit4.Text);
            komut.Parameters.AddWithValue("@ACIKLAMA", memoEdit1.Text);
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void simpleButton1_Click(object sender, EventArgs e)
        {
            if (label15.Text =="0")
            {
                User_Kaydet();

            }
            else
            {
                User_Guncelle();
            }
            label15.Text = "0";
            KullaniciListele();
            gridControl3.Refresh();
        }

        private void simpleButton2_Click(object sender, EventArgs e)
        {
            textEdit1.Text = "";
            textEdit2.Text = "";
            textEdit3.Text = "";
            textEdit4.Text = "";
            memoEdit1.Text = "";
            label15.Text = "0";
        }

        private void gridControl3_DoubleClick(object sender, EventArgs e)
        {
            textEdit1.Text = gridView3.GetRowCellValue (gridView3.FocusedRowHandle, "USERNAME").ToString ();
            textEdit2.Text = gridView3.GetRowCellValue(gridView3.FocusedRowHandle, "PASSWORD").ToString();
            textEdit3.Text = gridView3.GetRowCellValue(gridView3.FocusedRowHandle, "TELEFON").ToString();
            textEdit4.Text = gridView3.GetRowCellValue(gridView3.FocusedRowHandle, "GOREV").ToString();
            memoEdit1.Text = gridView3.GetRowCellValue(gridView3.FocusedRowHandle, "ACIKLAMA").ToString();
            label15.Text = gridView3.GetRowCellValue(gridView3.FocusedRowHandle, "ID").ToString();
        }

        private void repositoryItemButtonEdit3_Click(object sender, EventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Delete [User]   WHERE ID='" + gridView3.GetRowCellValue(gridView3.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();
                KullaniciListele ();
                gridControl3.Refresh();
            }
        }
    }
}