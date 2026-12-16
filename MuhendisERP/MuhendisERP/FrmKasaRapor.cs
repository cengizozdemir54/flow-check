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
    public partial class FrmKasaRapor : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmKasaRapor()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        FrmKasaHareket f_kasa_hareket = null;
        public static string KASA_ID = null;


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
        public void HareketListele()
        {

            DateTime date1, date2;
            date1 = Convert.ToDateTime(dateEdit1.EditValue);
            date2 = Convert.ToDateTime(dateEdit2.EditValue);
            if (bag.State == ConnectionState.Closed) bag.Open();
            //SqlCommand cmd = new SqlCommand("SELECT Record_GT.ID,TARIH,HESAPID,FIYAT,Record_GT.ACIKLAMA,VERITIP,HP.HESAP  FROM Record_GT LEFT OUTER JOIN Hesap HP ON HP.ID = Record_GT.HESAPID AND HP.ACCOUNTTYPE IN (1,2,3)  where  Record_GT.DRM=1 AND VERITIP IN (16,17,18,12)  AND TARIH  between '" + date1.ToString("yyyy-MM-dd") + "' and  '" + date2.ToString("yyyy-MM-dd") + "' AND HESAPID ="+ KASA_ID +" ORDER BY Record_GT.TARIH,Record_GT.ID  ", bag);
            SqlCommand cmd = new SqlCommand("SELECT Record.ID,TARIH,HESAPID, -(1 * (BORC) - (ALACAK)) AS TUTAR,Record.ACIKLAMA,VT.TANIM_TIP ,HP.HESAP,Record.VERITIPI,Record.KAYITID    FROM Record LEFT OUTER JOIN Hesap HP ON HP.ID = Record.HESAPID AND HP.ACCOUNTTYPE IN (1) LEFT OUTER JOIN Veri_Tip VT ON VT.TIP = Record .VERITIPI   where  Record.DRM=1 and (HESAPID=" + KASA_ID  + ") AND TARIH  between '" + date1.ToString("yyyy-MM-dd") + "' and  '" + date2.ToString("yyyy-MM-dd") + "' ORDER BY Record.TARIH,Record.ID  ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Record");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }

        private void barButtonItem4_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            HareketListele();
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
        private void FrmKasaRapor_Load(object sender, EventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmKasaRapor.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmKasaRapor.XML");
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

        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            HareketListele();
        }
        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmKasaHareket.Kasa_Hareket_Islemi = "Guncelle";
            string Vert;
            Vert = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "VERITIPI").ToString();
            if (Vert == "16") Vert = "Ödeme";
            if (Vert == "17") Vert = "Tahsilat";
          
            if (Vert == "12") Vert = "Tahsilat2";
            if (Vert == "11") Vert = "Ödeme2";


            //if (Vert == "Ödeme" || Vert == "Tahsilat")
            //{
                FrmKasaHareket.Kasa_Hareket_TIP = Vert;
                FrmKasaHareket.Kasa_Hareket_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KAYITID").ToString();
                FrmKasaHareket.Kasa_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                f_kasa_hareket = new FrmKasaHareket();
                f_kasa_hareket.ShowDialog();
                HareketListele();
             
            //}
            //else
            //{
            //    MessageBox.Show("Düzenleme sadece kasa hareketi ödeme veya tahsilat olan kayıtlar için yapılabilir", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            //}
           

        }
        private void barButtonItem6_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            string Vert;
            Vert = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "VERITIPI").ToString();
            //if (Vert == "16" || Vert == "17")
            //{
                DialogResult cevap;
                cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (cevap == DialogResult.Yes)
                {
                    bag.Open();
                    SqlCommand cmd = new SqlCommand("Update Record_GT Set DRM=0  WHERE ID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KAYITID") + "'", bag);
                    cmd.ExecuteNonQuery();
                    bag.Close();

                    bag.Open();
                    SqlCommand cmd2 = new SqlCommand("Update Record Set DRM=0  WHERE VERITIPI='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "VERITIPI") + "' AND KAYITID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KAYITID") + "'", bag);
                    cmd2.ExecuteNonQuery();
                    bag.Close();

                    HareketListele();
                    gridControl1.Refresh();
                }
                
            //}
            //else
            //{
            //    MessageBox.Show("Düzenleme sadece kasa hareketi ödeme veya tahsilat olan kayıtlar için yapılabilir", "Hata", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            //}
        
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

                _Options.SheetName = "Kasa Rapor (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmKasaRapor.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmKasaRapor.XML");
                }
            }
            catch (Exception)
            { }

        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmKasaRapor.XML");
        }
    }
}