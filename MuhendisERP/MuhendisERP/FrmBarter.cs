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
    public partial class FrmBarter : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmBarter()
        {
            InitializeComponent();
        }
        void ComboYillar()
        {
            repositoryItemComboBox1.Properties.Items.Add("Tüm Yıllar");
            for (int i = 2018; i < 3000; i++)
            {
                repositoryItemComboBox1.Properties.Items.Add(i.ToString());
            }
            repositoryItemComboBox1.Properties.NullText = DateTime.Today.Year.ToString();



            for (int i = 1; i < 13; i++)
            {
                repositoryItemComboBox2.Properties.Items.Add(i.ToString());
            }
            repositoryItemComboBox2.Properties.NullText = DateTime.Today.Month.ToString();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        FrmCekUpdateCari f_cek_up = null;
        FrmBarterIslem f_barter_Islem = null;
        FrmBarterRapor f_barter_rapor = null;

        public void BarterListele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT  Record_GT.ID,SANTIYEID,VERITIP,HESAPID,TARIH,Record_GT.ACIKLAMA,NOTE,FIYAT,DURUM,Record_GT.DRM,Record_GT.USERID,Record_GT.LOGDATE,HP.HESAP   FROM MuhendisERP.dbo.Record_GT LEFT OUTER JOIN Hesap HP ON HP.ID = Record_GT.HESAPID AND HP.ACCOUNTTYPE =1 WHERE VERITIP IN (5) AND Record_GT.DRM=1 ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Record_GT");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void barButtonItem4_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            BarterListele();
        }
        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            BarterListele();
        }
        private void comboYIL_EditValueChanged(object sender, EventArgs e)
        {
            try
            {
                DateTime dt_Ay = new DateTime(Convert.ToInt32(comboYIL.EditValue), 1, 1);
                dt_Ay.AddMonths(12).AddDays(-1);

                //dateEdit1.EditValue = DateTime.Now.ToString("dd-MM-yyyy");
                dateEdit1.EditValue = dt_Ay.ToString("dd-MM-yyyy");
                dateEdit2.EditValue = dt_Ay.AddMonths(12).AddDays(-1).ToString("dd-MM-yyyy");
            }
            catch (Exception)
            { }
        }
        private void comboAy_EditValueChanged(object sender, EventArgs e)
        {
          


            try
            {
                DateTime dt_Ay = new DateTime(DateTime.Now.Year, Convert.ToInt32(comboAy.EditValue), 1);
                dt_Ay.AddMonths(1).AddDays(-1);

                //dateEdit1.EditValue = DateTime.Now.ToString("dd-MM-yyyy");
                dateEdit1.EditValue = dt_Ay.ToString("dd-MM-yyyy");
                dateEdit2.EditValue = dt_Ay.AddMonths(1).AddDays(-1).ToString("dd-MM-yyyy");
            }
            catch (Exception)
            { }

        }
        private void  FrmBarter_Load(object sender, EventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmBarter.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmBarter.XML");
                }
            }

            catch (Exception)
            { }
            DateTime dt_Ay = new DateTime(DateTime.Now.Year, DateTime.Now.Month, 1);
            dt_Ay.AddMonths(1).AddDays(-1);

            //dateEdit1.EditValue = DateTime.Now.ToString("dd-MM-yyyy");
            dateEdit1.EditValue = dt_Ay.ToString("dd-MM-yyyy");
            dateEdit2.EditValue = dt_Ay.AddMonths(1).AddDays(-1).ToString("dd-MM-yyyy");

            ComboYillar();
            BarterListele();
        }
        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Barter (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

                gridView1.ExportToXls(saveFileDialog1.FileName, _Options);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "Excel dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }

        }
        private void barButtonItem2_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "PDF Dosyaları (*.pdf)|*.pdf";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.PdfExportOptions _Options = new DevExpress.XtraPrinting.PdfExportOptions();

                gridView1.ExportToPdf(saveFileDialog1.FileName);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "PDF dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }
        }

        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }

        public static string Barter_Cari_ID;
        public static string Barter_Satis_Tutar;

        private void Record_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", 5);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(Barter_Cari_ID));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", gridView1.GetRowCellValue (gridView1.FocusedRowHandle ,"ID").ToString ());
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(DateTime.Now.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(Barter_Satis_Tutar));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "Barter Satış :" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ACIKLAMA").ToString();
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }

        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            string Vert;
            string Cek_Durumu;
            Cek_Durumu = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "DURUM").ToString();

            if (Cek_Durumu == "SATILDI")
            {
                MessageBox.Show("Satışı yapılan barter için düzenleme yapılamaz.");
            }
            else
            {
                FrmCekUpdateCari.CU2_Grup = "CARİ";
                Barter_Cari_ID = "";
                f_cek_up = new FrmCekUpdateCari();
                f_cek_up.ShowDialog();

                FrmBarterIslem.barter_Al_Fiyat = "Alış Fiyatı :" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "FIYAT").ToString() + " TL";
                FrmBarterIslem.barter_Firma_ID = Barter_Cari_ID;
                FrmBarterIslem.barter_Kayit_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                FrmBarterIslem.barter_Aciklama = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ACIKLAMA").ToString();
                FrmBarterIslem.barter_Record_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();

                f_barter_Islem = new FrmBarterIslem();
                f_barter_Islem.ShowDialog();
            }

           
           
        }

        private void barButtonItem6_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmBarterRapor .BARTER_HAREKET_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_barter_rapor = new FrmBarterRapor();
            f_barter_rapor.ShowDialog();
        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmBarter.XML");
        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmBarter.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmBarter.XML");
                }
            }
            catch (Exception)
            { }

        }
    }
}