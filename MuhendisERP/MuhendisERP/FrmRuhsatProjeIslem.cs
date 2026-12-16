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
using DevExpress.XtraGrid.Columns;

namespace MuhendisERP
{
    public partial class FrmRuhsatProjeIslem : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmRuhsatProjeIslem()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmRuhsatProje f_AddRuhsatProje = null;
        FrmTahsilatSekli F_T_Sekli = null;
        AddTahsilat f_Tahsilat = null;
        AddFrmCek f_cek_hareket = null;

        public void RuhsatProjeListele()
        {
            DateTime date1, date2;
            date1 = Convert.ToDateTime(dateEdit1.EditValue);
            date2 = Convert.ToDateTime(dateEdit2.EditValue);

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT FIYAT,Proje.ID,PROJETIP,FIRMAID,HP.HESAP,PLAKA,TESLIMALINANTARIH,MARKA,MODEL,DURUM,Proje.ACIKLAMA,Proje.DRM,FIRMAID  FROM Proje LEFT OUTER JOIN Hesap HP ON HP.ID = Proje.FIRMAID AND HP.ACCOUNTTYPE =1  where PROJETIP=1 AND Proje.DRM=1  AND TESLIMALINANTARIH between '" + date1.ToString("yyyy-MM-dd") + "' and  '" + date2.ToString("yyyy-MM-dd") + "' ORDER BY TESLIMALINANTARIH,ID ", bag);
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

        public static string SERVIS_ID;
        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                SERVIS_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                AddRuhsatProjeIslem.TeklifIslemi = "Guncelle";
                AddRuhsatProjeIslem frmteklif = new AddRuhsatProjeIslem();
                frmteklif.Show();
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

        private void barButtonItem14_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

            gridView1.Columns["DURUM"].FilterInfo = new ColumnFilterInfo("[DURUM] LIKE '%%' ");
        }

        private void barButtonItem7_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.Columns["DURUM"].FilterInfo = new ColumnFilterInfo("[DURUM] LIKE 'SERVİSE KABUL EDİLDİ'");
        }

        private void barButtonItem8_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.Columns["DURUM"].FilterInfo = new ColumnFilterInfo("[DURUM] LIKE 'ONAY BEKLİYOR'");
        }

        private void barButtonItem9_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.Columns["DURUM"].FilterInfo = new ColumnFilterInfo("[DURUM] LIKE 'PARÇA BEKLENİYOR'");
        }

        private void barButtonItem10_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.Columns["DURUM"].FilterInfo = new ColumnFilterInfo("[DURUM] LIKE 'İADE'");
        }

        private void barButtonItem11_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.Columns["DURUM"].FilterInfo = new ColumnFilterInfo("[DURUM] LIKE 'TESLİMATA HAZIR'");
        }

        private void barButtonItem12_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.Columns["DURUM"].FilterInfo = new ColumnFilterInfo("[DURUM] LIKE 'TAMAMLANDI");
        }

        private void barButtonItem15_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                SERVIS_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                AddRuhsatProjeIslem.TeklifIslemi = "Yazdir";
                AddRuhsatProjeIslem frmteklif = new AddRuhsatProjeIslem();
                frmteklif.Show();
            }
            catch (Exception)
            {
            }
        }

        private void barButtonItem13_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            F_T_Sekli = new FrmTahsilatSekli();
            F_T_Sekli.ShowDialog();

          
            if (FrmTahsilatSekli.TAHSILAT_SECILEN_FORM == "BANKA" || FrmTahsilatSekli.TAHSILAT_SECILEN_FORM == "KASA")
            {
                AddTahsilat.TAHSILAT_ISLEM = "Kaydet2";
                AddTahsilat.TAHSILAT_SANTIYE_ID = "";
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_X = "";
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ADI_X = "";
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_2 = "";
                AddTahsilat.TAHSILAT_SANTIYE_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_X = FrmTahsilatSekli.TAHSILAT_CARI_ID;
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ADI_X = FrmTahsilatSekli.TAHSILAT_CARI_ADI;
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_2 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "FIRMAID").ToString();
                AddTahsilat.TAHSILAT_TUTAR  = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "FIYAT").ToString();

                if (AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_X != "")
                {
                    f_Tahsilat = new AddTahsilat();
                    f_Tahsilat.ShowDialog();
                }

            }
            else if (FrmTahsilatSekli.TAHSILAT_SECILEN_FORM == "ÇEK/SENET")
            {
                AddFrmCek.Cek_SANTIYE_ID = "";
                AddFrmCek.Cek_SANTIYE_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                AddFrmCek.Cek_Islemi = "Kaydet";
                AddFrmCek.Cek_Hareket_TIP = "Alınan Çek/Senet";
                f_cek_hareket = new AddFrmCek();
                f_cek_hareket.ShowDialog();
                AddFrmCek.Cek_SANTIYE_ID = "0";
               
            }
        }

        private void gridControl1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                SERVIS_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                AddRuhsatProjeIslem.TeklifIslemi = "Guncelle";
                AddRuhsatProjeIslem frmteklif = new AddRuhsatProjeIslem();
                frmteklif.Show();
            }
            catch (Exception)
            {
            }
        }
    }
}