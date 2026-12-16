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
    public partial class FrmRuhsatProje : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmRuhsatProje()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmRuhsatProje f_AddRuhsatProje = null;

        public void RuhsatProjeListele()
        {
            DateTime date1, date2;
            date1 = Convert.ToDateTime(dateEdit1.EditValue);
            date2 = Convert.ToDateTime(dateEdit2.EditValue);

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Proje.ID,PROJETIP,FIRMAID,HP.HESAP,PLAKA,TESLIMALINANTARIH,MARKA,MODEL,DURUM,Proje.ACIKLAMA,Proje.DRM  FROM Proje LEFT OUTER JOIN Hesap HP ON HP.ID = Proje.FIRMAID AND HP.ACCOUNTTYPE =1  where PROJETIP=1 AND Proje.DRM=1  AND TESLIMALINANTARIH between '" + date1.ToString("yyyy-MM-dd") + "' and  '" + date2.ToString("yyyy-MM-dd") + "' ORDER BY TESLIMALINANTARIH,ID ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Proje");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }

        void ComboYillar()
        {
            repositoryItemComboBox2.Properties.Items.Add("Tüm Yıllar");
            for (int i = 2018; i < 3000; i++)
            {
                repositoryItemComboBox2.Properties.Items.Add(i.ToString());
            }
            repositoryItemComboBox2.Properties.NullText  = DateTime.Today.Year.ToString();



            for (int i = 1; i < 13; i++)
            {
                repositoryItemComboBox1.Properties.Items.Add(i.ToString());
            }
            repositoryItemComboBox1.Properties.NullText = DateTime.Today.Month.ToString();
        }

        private void FrmRuhsatProje_Load(object sender, EventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmRuhsatProje.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmRuhsatProje.XML");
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
            RuhsatProjeListele();
        }
        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmRuhsatProje.RuhsatProje_Islemi= "Kaydet";
            f_AddRuhsatProje = new AddFrmRuhsatProje();
            f_AddRuhsatProje.ShowDialog();
        }
        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "DURUM").ToString() == "İPTAL EDİLDİ")
                {
                    MessageBox.Show("Proje durumu 'İPTAL EDİLDİ' olan kayıt değiştirilemez.");
                }
                else
                {
                    AddFrmRuhsatProje.RuhsatProje_Islemi = "Guncelle";
                    AddFrmRuhsatProje.RuhsatProje_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                    f_AddRuhsatProje = new AddFrmRuhsatProje();
                    f_AddRuhsatProje.ShowDialog();
                }
            }
            catch (Exception)
            {
            }
               
        }
        private void iSil_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Update Proje Set DRM=0  WHERE ID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();

                bag.Open();
                SqlCommand cmd2 = new SqlCommand("Update Record Set DRM=0  WHERE VERITIPI=1 AND KAYITID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + "'", bag);
                cmd2.ExecuteNonQuery();
                bag.Close();

                RuhsatProjeListele();
                gridControl1.Refresh();
            }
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

                _Options.SheetName = "Ruhsat Proje (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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

                DevExpress.XtraPrinting.PdfExportOptions  _Options = new DevExpress.XtraPrinting.PdfExportOptions();

                gridView1.ExportToPdf(saveFileDialog1.FileName);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "PDF dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }
        }
        private void barButtonItem6_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            RuhsatProjeListele();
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
        private void comboYil_EditValueChanged(object sender, EventArgs e)
        {
            try
            {
                DateTime dt_Ay = new DateTime(Convert.ToInt32(comboYil.EditValue), 1, 1);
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
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmRuhsatProje.XML");

        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmRuhsatProje.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmRuhsatProje.XML");
                }
            }
            catch (Exception)
            { }
        }
    }
}