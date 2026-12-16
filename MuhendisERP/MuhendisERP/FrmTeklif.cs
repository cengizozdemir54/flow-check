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
    public partial class FrmTeklif : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmTeklif f_addteklif =null;
        public FrmTeklif()
        {
            InitializeComponent();
        }

        public void tekliflistele ()
        {
            DateTime date1, date2;
            date1 = Convert.ToDateTime(dateEdit1.EditValue);
            date2 = Convert.ToDateTime(dateEdit2.EditValue);

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT * FROM Teklif WHERE TARIH  between '" + date1.ToString("yyyy-MM-dd") + "' and  '" + date2.ToString("yyyy-MM-dd") + "' ORDER BY TARIH,ID", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Teklif");
            gridTeklifListe.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void FrmTeklif_Load(object sender, EventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmTeklif.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmTeklif.XML");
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
            tekliflistele();
        }
    
        private void gridTeklifListe_Click(object sender, EventArgs e)
        {

        }
        private void ribbonControl_Click(object sender, EventArgs e)
        {

        }

        public static DateTime listetarihi1, listeopsiyontarihi1, listeteslimtarihi1;

        private void iNewSatis_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmTeklif.TeklifIslemi = "Kaydet";
            listefistipi1 = "Satış Teklifi";
            f_addteklif = new AddFrmTeklif();
            f_addteklif.ShowDialog();
        }

        private void iNewAlis_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmTeklif.TeklifIslemi = "Kaydet";
            listefistipi1 = "Alış Teklifi";
            f_addteklif = new AddFrmTeklif();
            f_addteklif.ShowDialog();
        }

        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }

        private void iOpen_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            listefis = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            listefistipi1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TEKLIFSEKLI").ToString();
            listedurumu1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TEKLIFDURUMU").ToString();
            listeyetkili = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "FIRMA").ToString();
            listetelefon1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TELEFON").ToString();
            listeemail1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "EMAIL").ToString();
            listekonu = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KONU").ToString();
            listehazirlayan1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "HAZIRLAYAN").ToString();
            listeodemesekli1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ODEMESEKLI").ToString();
            listeteslimyeri1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TESLIMYERI").ToString();
            listetarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TARIH"));
            listeopsiyontarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "OPSIYON"));
            listeteslimtarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TESLIMTARIHI"));
            listeaciklama1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ACIKLAMA").ToString();
            listetoplamtutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TOPLAMTUTAR").ToString();
            listekdvtutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KDVTUTAR").ToString();
            listeiskontotutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ISKONTOTUTAR").ToString();
            listegeneltoplam1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "GENELTOPLAM").ToString();

            AddFrmTeklif.TeklifIslemi = "Guncelle";
            AddFrmTeklif frmteklif = new AddFrmTeklif();
            frmteklif.Show();
        }
        private void iGuncelle_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            listefis = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            listefistipi1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TEKLIFSEKLI").ToString();
            listedurumu1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TEKLIFDURUMU").ToString();
            listeyetkili = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "FIRMA").ToString();
            listetelefon1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TELEFON").ToString();
            listeemail1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "EMAIL").ToString();
            listekonu = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KONU").ToString();
            listehazirlayan1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "HAZIRLAYAN").ToString();
            listeodemesekli1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ODEMESEKLI").ToString();
            listeteslimyeri1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TESLIMYERI").ToString();
            listetarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TARIH"));
            listeopsiyontarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "OPSIYON"));
            listeteslimtarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TESLIMTARIHI"));
            listeaciklama1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ACIKLAMA").ToString();
            listetoplamtutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TOPLAMTUTAR").ToString();
            listekdvtutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KDVTUTAR").ToString();
            listeiskontotutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ISKONTOTUTAR").ToString();
            listegeneltoplam1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "GENELTOPLAM").ToString();

            AddFrmTeklif.TeklifIslemi = "Guncelle";
            AddFrmTeklif frmteklif = new AddFrmTeklif();
            frmteklif.Show();
        }

        private void iSil_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Delete Teklif  WHERE ID='" + gridView1.GetRowCellValue (gridView1.FocusedRowHandle , "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();
                tekliflistele();
                gridTeklifListe.Refresh();
            }
        }

        private void iYazdir_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            listefis = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            listefistipi1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TEKLIFSEKLI").ToString();
            listedurumu1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TEKLIFDURUMU").ToString();
            listeyetkili = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "FIRMA").ToString();
            listetelefon1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TELEFON").ToString();
            listeemail1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "EMAIL").ToString();
            listekonu = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KONU").ToString();
            listehazirlayan1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "HAZIRLAYAN").ToString();
            listeodemesekli1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ODEMESEKLI").ToString();
            listeteslimyeri1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TESLIMYERI").ToString();
            listetarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TARIH"));
            listeopsiyontarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "OPSIYON"));
            listeteslimtarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TESLIMTARIHI"));
            listeaciklama1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ACIKLAMA").ToString();
            listetoplamtutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TOPLAMTUTAR").ToString();
            listekdvtutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KDVTUTAR").ToString();
            listeiskontotutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ISKONTOTUTAR").ToString();
            listegeneltoplam1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "GENELTOPLAM").ToString();

            AddFrmTeklif.TeklifIslemi = "Yazdir";
            AddFrmTeklif frmteklif = new AddFrmTeklif();
            frmteklif.Show();
        }

        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Teklif (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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

        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            tekliflistele();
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

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmTeklif.XML");
        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmTeklif.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmTeklif.XML");
                }
            }
            catch (Exception)
            { }

        }

        public static string listefis, listefistipi1, listedurumu1, listetelefon1, listeteslimyeri1,listetoplamtutar1,listekdvtutar1,listeiskontotutar1,listegeneltoplam1, listeemail1, listecariunvani1, listehazirlayan1, listeonaylayan1, listepersonel1, listeodemesekli1, listenakliyesekli1, listeisyeri1, listeaciklama1, listekonu, listeopsiyon, listehatirlat, listeyetkili, listeambar;
        private void gridTeklifListe_DoubleClick(object sender, EventArgs e)
        {
            
            listefis = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            listefistipi1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TEKLIFSEKLI").ToString();
            listedurumu1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TEKLIFDURUMU").ToString();
            listeyetkili = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "FIRMA").ToString();
            listetelefon1  = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TELEFON").ToString();
            listeemail1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "EMAIL").ToString();
            listekonu = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KONU").ToString();
            listehazirlayan1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "HAZIRLAYAN").ToString();
            listeodemesekli1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ODEMESEKLI").ToString();
            listeteslimyeri1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TESLIMYERI").ToString();
            listetarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TARIH"));
            listeopsiyontarihi1 = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "OPSIYON"));
            listeteslimtarihi1  = Convert.ToDateTime(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TESLIMTARIHI"));
            listeaciklama1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ACIKLAMA").ToString();
            listetoplamtutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "TOPLAMTUTAR").ToString();
            listekdvtutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "KDVTUTAR").ToString();
            listeiskontotutar1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ISKONTOTUTAR").ToString();
            listegeneltoplam1 = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "GENELTOPLAM").ToString();

            AddFrmTeklif .TeklifIslemi  = "Guncelle";
            AddFrmTeklif frmteklif = new AddFrmTeklif ();
            frmteklif.Show();
        }
    }
}