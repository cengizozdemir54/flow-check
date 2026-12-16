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
    public partial class FrmStok : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddStok f_stok = null;
        AddStokCik f_stokc = null;
        FrmStokRapor f_stokhareket = null;

        public FrmStok()
        {
            InitializeComponent();
        }

        private void iSil_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

            //AddStokCik.Stok_C_Id = gridView1.GetRowCellValue(gridView1.FocusedRowHandle,"ID").ToString ();
            //AddStokCik.Stok_C_Adi = gridView1.GetRowCellValue(gridView1.FocusedRowHandle,"STOKADI").ToString();
            f_stokc = new AddStokCik();
            f_stokc.ShowDialog();
        }

        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            f_stok = new AddStok();
            f_stok.ShowDialog();
        }

        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
        public void Stoklistele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,STOKADI ,BIRIM,ALISFIYAT,SATISFIYAT ,SEV.MIKTAR-ISNULL(SCV.MIKTAR,0) AS STOK,* FROM Stok SS LEFT OUTER JOIN Stok_C_V SCV ON SCV.STOKID = SS.ID LEFT OUTER JOIN Stok_E_V SEV ON SEV.STOKID = SS.ID WHERE SS.DRM=1", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Stok");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void FrmStok_Load(object sender, EventArgs e)
        {

            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmStok.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmStok.XML");
                }
            }
            catch (Exception)
            { }

            Stoklistele();
        }

        private void barButtonItem4_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            f_stokhareket = new FrmStokRapor();
            f_stokhareket.ShowDialog();
        }

        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Stok (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmStok.XML");
        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmStok.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmStok.XML");
                }
            }
            catch (Exception)
            { }

        }

        private void ribbonControl_Click(object sender, EventArgs e)
        {

        }

        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
           
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Update Stok Set DRM=0  WHERE ID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();


                Stoklistele();
                gridControl1.Refresh();
            }
        }
    }
}