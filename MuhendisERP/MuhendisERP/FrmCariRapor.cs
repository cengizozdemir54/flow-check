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
using DevExpress.XtraGrid.Views.Grid;
using DevExpress.XtraPrinting;
using DevExpress.XtraReports.UI;

namespace MuhendisERP
{
    public partial class FrmCariRapor : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmCariRapor()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string CariRapor_HesapID;
        public static string CariRapor_HesapADI;
        public static string CariRapor_HesapBAKIYE;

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
        public void HareketListele()
        {

            DateTime date1, date2;
            date1 = Convert.ToDateTime(dateEdit1.EditValue);
            date2 = Convert.ToDateTime(dateEdit2.EditValue);


            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Record.ID,TARIH,HESAPID, -(1 * (BORC) - (ALACAK)) AS TUTAR,Record.ACIKLAMA,VT.TANIM_TIP ,HP.HESAP,VERITIPI  FROM Record LEFT OUTER JOIN Hesap HP ON HP.ID = Record.HESAPID AND HP.ACCOUNTTYPE IN (1) LEFT OUTER JOIN Veri_Tip VT ON VT.TIP = Record .VERITIPI   where  Record.DRM=1  AND Record .HESAPID ="+ CariRapor_HesapID + " AND HP.ACCOUNTTYPE =1 AND Record.TARIH  between '" + date1.ToString("yyyy-MM-dd") + "' and  '" + date2.ToString("yyyy-MM-dd") + "'   ORDER BY Record.TARIH,Record.ID ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Record");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }

        private void FrmCariRapor_Load(object sender, EventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmCariRapor.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmCariRapor.XML");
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
            HareketListele();
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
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

        private void barButtonItem4_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            HareketListele();
        }
        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            HareketListele();
        }

        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Cari Rapor (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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

        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            Ekstre report = new Ekstre();

            GridView view = gridControl1 .FocusedView as GridView;

            report.xrLabel56.Text = CariRapor_HesapADI ;
            report.xrLabel58.Text = CariRapor_HesapBAKIYE + " TL";
    




            for (int i = 0; i < gridView1.RowCount ; i++)
            {
                DataRow dRowDetail = report.raporDataset31.Ekstre_T.NewEkstre_TRow();

                string abbb;
                abbb= view.GetRowCellValue(i, "TARIH").ToString ();
                dRowDetail["TARIH"] = abbb.Substring(0, 10);
                dRowDetail["HESAP"] = view.GetRowCellValue(i, "HESAP");
                dRowDetail["ACIKLAMA"] = view.GetRowCellValue(i, "ACIKLAMA");
                dRowDetail["TANIM_TIP"] = view.GetRowCellValue(i, "TANIM_TIP");
                dRowDetail["TUTAR"] = String.Format("{0:n2}", view.GetRowCellValue(i, "TUTAR")) + " TL";

                report.raporDataset31.Ekstre_T.Rows.Add(dRowDetail);
            }

            //DizaynSec = FrmYazdirKontrol.yazdirkontrol;
            //DizaynSec = DizaynSec.Replace("/", "//");
            //if (System.IO.File.Exists(DizaynSec) == true)
            //{
            //    report.LoadLayout(DizaynSec);
            //}

            report.Name = "Ekstre";
            PdfExportOptions pdfOptions = report.ExportOptions.Pdf;
            report.ShowPreview();
            this.Dispose();
        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmCariRapor.XML");

        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmCariRapor.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmCariRapor.XML");
                }
            }
            catch (Exception)
            { }

        }

        private void barButtonItem6_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            string Vert;
            Vert = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "VERITIPI").ToString();


            if (Vert == "8" || Vert == "9" ) {
                DialogResult cevap;
                cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (cevap == DialogResult.Yes)
                {

                    bag.Open();
                    SqlCommand cmd = new SqlCommand("Update Record Set DRM=0  WHERE ID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + "'", bag);
                    cmd.ExecuteNonQuery();
                    bag.Close();

                    bag.Open();
                    cmd = new SqlCommand("Update Record_GT Set DRM=0  WHERE ID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KAYITID") + "'", bag);
                    cmd.ExecuteNonQuery();
                    bag.Close();


                    HareketListele();
                    gridControl1.Refresh();
                }
            }
            else
            {
                MessageBox.Show("Hakediş ve Borçlanma dışındaki hareketler bu rapordan silnemez", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            }
             
         
        }
    }
}