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
    public partial class FrmBanka : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmBanka()
        {
            InitializeComponent();
        }

        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmBanka f_banka = null;
        AddFrmHesapVirman f_virman = null;
        FrmBankaRapor f_banka_rapor = null;
        FrmBankaHareket f_banka_hareket = null;

        public void Bankalistele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE =2 AND Hesap.DRM=1", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd)
;
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }

        private void FrmBanka_Load(object sender, EventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmBanka.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmBanka.XML");
                }
            }
            catch (Exception)
            { }
            Bankalistele();
        }

        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmBanka.Banka_Islemi = "Kaydet";
            f_banka = new AddFrmBanka();
            f_banka.ShowDialog();
        }
        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                AddFrmBanka.Banka_Islemi = "Guncelle";
                AddFrmBanka.Banka_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                f_banka = new AddFrmBanka();
                f_banka.ShowDialog();
            }
            catch (Exception)
            {}         
        }
        private void barButtonItem6_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            f_virman = new AddFrmHesapVirman();
            f_virman.ShowDialog();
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
                Bankalistele();
                gridControl1.Refresh();
            }
        }

        private void barButtonItem4_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmBankaRapor .BANKA_ID= gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_banka_rapor = new FrmBankaRapor();
            f_banka_rapor.ShowDialog();
            Bankalistele();
        }
        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Banka (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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

        private void barButtonItem7_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmBankaHareket.Banka_Hareket_Islemi = "Kaydet";
            FrmBankaHareket.Banka_Hareket_TIP = "Ödeme";
            FrmBankaHareket.Banka_Hareket_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            FrmBankaHareket.Banka_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_banka_hareket = new FrmBankaHareket();
            f_banka_hareket.ShowDialog();
        }

        private void barButtonItem8_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmBankaHareket.Banka_Hareket_Islemi = "Kaydet";
            FrmBankaHareket.Banka_Hareket_TIP = "Tahsilat";
            FrmBankaHareket.Banka_Hareket_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            FrmBankaHareket.Banka_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_banka_hareket = new FrmBankaHareket();
            f_banka_hareket.ShowDialog();
        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmBanka.XML");
        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmBanka.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmBanka.XML");
                }
            }
            catch (Exception)
            { }
        }
    }
}