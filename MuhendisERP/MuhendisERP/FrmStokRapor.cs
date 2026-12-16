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
    public partial class FrmStokRapor : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmStokRapor()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        void ComboYillar()
        {
            repositoryItemComboBox2.Properties.Items.Add("Tüm Yıllar");
            for (int i = 2018; i < 3000; i++)
            {
                repositoryItemComboBox2.Properties.Items.Add(i.ToString());
            }
            repositoryItemComboBox2.Properties.NullText = DateTime.Today.Year.ToString();



            for (int i = 1; i < 13; i++)
            {
                repositoryItemComboBox1.Properties.Items.Add(i.ToString());
            }
            repositoryItemComboBox1.Properties.NullText = DateTime.Today.Month.ToString();
        }
        private void FrmStokRapor_Load(object sender, EventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmStokRapor.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmStokRapor.XML");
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
            Stoklistele();
        }
        public void Stoklistele()
        {
            DateTime date1, date2;
            date1 = Convert.ToDateTime(dateEdit1.EditValue);
            date2 = Convert.ToDateTime(dateEdit2.EditValue);

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT [TARIH],SS.[STOKADI],[MIKTAR],SS.[BIRIM], 'Stok Ekle' as ISLEM  FROM [MuhendisERP].[dbo].[StoK_Ekle] LEFT OUTER JOIN Stok SS ON SS.ID =Stok_Ekle.STOKID where TARIH between '" + date1.ToString("yyyy-MM-dd") + "' and  '" + date2.ToString("yyyy-MM-dd") + "'  UNION ALL SELECT [TARIH],SS.[STOKADI],[MIKTAR],SS.[BIRIM] ,'Stok Çıkart' as ISLEM FROM [MuhendisERP].[dbo].[Stok_Cik] LEFT OUTER JOIN Stok SS ON SS.ID =Stok_Cik.STOKID where TARIH between '" + date1.ToString("yyyy-MM-dd") + "' and  '" + date2.ToString("yyyy-MM-dd") + "' ORDER BY TARIH ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Stok");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            Stoklistele();
        }

        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }

        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Stok Rapor (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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
        private void barButtonItem4_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            Stoklistele();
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

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmStokRapor.XML");
        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmStokRapor.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmStokRapor.XML");
                }
            }
            catch (Exception)
            { }

        }

        private void ribbonControl_Click(object sender, EventArgs e)
        {

        }
    }
}