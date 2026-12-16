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
    public partial class FrmCariHesap : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmCariHesap()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmCari f_cari = null;
        FrmCariHakedis f_hakedis = null;
        FrmCariRapor f_cari_rapor = null;
        FrmCariBorcAdd f_borc = null;

        public static string Cari_Grup_SEC;
        public void Carilistele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE =1 AND Hesap.DRM=1 AND GRUP <>'Personel'", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void Personellistele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE =1 AND Hesap.DRM=1 AND  GRUP ='Personel'", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void Ustalistele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE =1 AND Hesap.DRM=1 AND  GRUP ='Usta'", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void FrmCariHesap_Load(object sender, EventArgs e)
        {

            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmCariHesap.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmCariHesap.XML");
                }
            }
            catch (Exception)
            { }

            if (Cari_Grup_SEC == "CARİ")
            {
                Carilistele();
                ribbonPageGroup2.Visible = false;
                ribbonPageGroup3.Visible = true;
            }
            if (Cari_Grup_SEC == "PERSONEL") 
            {
                Personellistele();
                ribbonPageGroup2.Visible = true;
                ribbonPageGroup3.Visible = false;
            }
            if (Cari_Grup_SEC == "USTA") 
            {
                Ustalistele();
                ribbonPageGroup2.Visible = true;
                ribbonPageGroup3.Visible = false;
            }
        }
        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmCari.Cari_Islemi = "Kaydet";
            f_cari = new AddFrmCari();
            f_cari.ShowDialog();
        }
        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmCari.Cari_Islemi = "Guncelle";
            AddFrmCari.Cari_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_cari = new AddFrmCari();
            f_cari.ShowDialog();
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
                Carilistele();
                gridControl1.Refresh();
            }
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }

        private void barButtonItem6_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmCariHakedis.Hakedis_HesapADI  = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "HESAP").ToString();
            FrmCariHakedis.Hakedis_HesapID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            FrmCariBorcAdd.Iskonto_kontrol = "0";
            f_hakedis = new FrmCariHakedis();
            f_hakedis.ShowDialog();
        }
        private void barButtonItem4_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmCariRapor.CariRapor_HesapID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            FrmCariRapor.CariRapor_HesapADI  = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "HESAP").ToString();
            FrmCariRapor.CariRapor_HesapBAKIYE  = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "BAKIYE").ToString();

            f_cari_rapor = new FrmCariRapor();
            f_cari_rapor.ShowDialog();
        }

        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Cari Hesap (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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

            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmCariHesap.XML");
        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmCariHesap.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmCariHesap.XML");
                }
            }
            catch (Exception)
            { }
        }

        private void barButtonItem7_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmCariBorcAdd .Hakedis_HesapADI = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "HESAP").ToString();
            FrmCariBorcAdd.Hakedis_HesapID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            FrmCariBorcAdd.Iskonto_kontrol = "0";
            f_borc = new FrmCariBorcAdd ();
            f_borc.ShowDialog();
        }

        private void barButtonItem8_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            FrmCariBorcAdd.Hakedis_HesapADI = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "HESAP").ToString();
            FrmCariBorcAdd.Hakedis_HesapID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            FrmCariBorcAdd.Iskonto_kontrol = "1";
            f_borc = new FrmCariBorcAdd();
            f_borc.ShowDialog();
            FrmCariBorcAdd.Iskonto_kontrol = "0";
        }
    }
}