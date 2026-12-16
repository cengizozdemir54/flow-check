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
    public partial class FrmKasa : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmKasa()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmKasa f_kasa = null;
        AddFrmHesapVirman f_virman = null;
        FrmKasaRapor f_kasa_rapor = null;
        FrmKasaHareket f_kasa_hareket = null;

        public void Kasalistele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE =3 AND Hesap.DRM=1", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void FrmKasa_Load(object sender, EventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmKasa.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmKasa.XML");
                }
            }
            catch (Exception)
            { }


            Kasalistele();
        }

        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmKasa.Kasa_Islemi  = "Kaydet";
            f_kasa = new AddFrmKasa();
            f_kasa.ShowDialog();
        }
        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                AddFrmKasa.Kasa_Islemi  = "Guncelle";
                AddFrmKasa.Kasa_ID  = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                f_kasa = new AddFrmKasa();
                f_kasa.ShowDialog();
            }
            catch (Exception)
            { }
        }
        private void barButtonItem6_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            f_virman = new AddFrmHesapVirman();
            f_virman.ShowDialog();
        }

        private void btnOdeme_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmKasaHareket.Kasa_Hareket_Islemi = "Kaydet";
            FrmKasaHareket.Kasa_Hareket_TIP = "Ödeme";
            FrmKasaHareket.Kasa_Hareket_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            FrmKasaHareket.Kasa_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_kasa_hareket = new FrmKasaHareket();
            f_kasa_hareket.ShowDialog();
        }
        private void btnTahsilat_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmKasaHareket.Kasa_Hareket_Islemi = "Kaydet";
            FrmKasaHareket.Kasa_Hareket_TIP = "Tahsilat";
            FrmKasaHareket.Kasa_Hareket_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            FrmKasaHareket.Kasa_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_kasa_hareket = new FrmKasaHareket();
            f_kasa_hareket.ShowDialog();
        }
        private void iSil_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Update Hesap Set DRM=0  WHERE ID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();
                Kasalistele();
                gridControl1.Refresh();
            }
        }
        private void barButtonItem4_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmKasaRapor.KASA_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString ();
            f_kasa_rapor = new FrmKasaRapor();
            f_kasa_rapor.ShowDialog();
            
            Kasalistele();
        }
        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Kasa (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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

        private void ribbonControl_Click(object sender, EventArgs e)
        {

        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmKasa.XML");
        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmKasa.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmKasa.XML");
                }
            }
            catch (Exception)
            { }
        }
    }
}