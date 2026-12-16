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
    public partial class FrmCek : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmCek()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmCek  f_Cek = null;
        AddFrmCekUpdate f_cek_update = null;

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
        public void CekListele()
        {

            DateTime date1, date2;
            date1 = Convert.ToDateTime(dateEdit1.EditValue);
            date2 = Convert.ToDateTime(dateEdit2.EditValue);


            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Cek_Senet.ID,ISLEMTARIHI,FIRMAID,TUTAR,Cek_Senet.ACIKLAMA,HP.HESAP,DURUMU,VADETARIHI,Cek_Senet.VERITIP  FROM Cek_Senet LEFT OUTER JOIN Hesap HP ON HP.ID = Cek_Senet.FIRMAID AND HP.ACCOUNTTYPE IN (1,2,3)  where  Cek_Senet.DRM=1 AND VERITIP IN (13,14)  AND ISLEMTARIHI  between '" + date1.ToString("yyyy-MM-dd") + "' and  '" + date2.ToString("yyyy-MM-dd") + "' ORDER BY Cek_Senet.ISLEMTARIHI,Cek_Senet.ID", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Cek_Senet");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
        private void FrmCek_Load(object sender, EventArgs e)
        {

            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\FrmCek.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\FrmCek.XML");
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
            CekListele();
        }
        private void barButtonItem6_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            CekListele();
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

        private void barButtonItem3_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmCek.Cek_SANTIYE_ID = "0";
            AddFrmCek.Cek_Islemi = "Kaydet";
            AddFrmCek.Cek_Hareket_TIP = "Verilen Çek/Senet";
            //AddFrmCek.Cek_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_Cek = new AddFrmCek();
            f_Cek.ShowDialog();
        }
        private void barButtonItem7_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmCek.Cek_SANTIYE_ID = "0";
            AddFrmCek.Cek_Islemi = "Kaydet";
            AddFrmCek.Cek_Hareket_TIP = "Alınan Çek/Senet";
            //AddFrmCek.Cek_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_Cek = new AddFrmCek();
            f_Cek.ShowDialog();
        }
        private void barButtonItem5_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            AddFrmCek.Cek_Islemi = "Guncelle";
            
            string Vert;
            string Cek_Durumu;
            Vert = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "VERITIP").ToString();
            Cek_Durumu = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "DURUMU").ToString();

            if (Cek_Durumu=="CİROLU")
            {
                MessageBox.Show("Ciro edilmiş çek/senet düzenleme yapılamaz.");
            }
            else if (Cek_Durumu == "İADE")
            {
                MessageBox.Show("iade edilmiş çek/senet düzenleme yapılamaz.");
            }
            else if (Cek_Durumu == "ÖDENDİ")
            {
                MessageBox.Show("Ödenmiş çek/senet düzenleme yapılamaz.");
            }
            else if (Cek_Durumu == "TAHSİL EDİLDİ")
            {
                MessageBox.Show("Tahsil edilmiş çek/senet düzenleme yapılamaz.");
            }
            else
            { 
                if (Vert == "13") Vert = "Verilen Çek/Senet";
                if (Vert == "14") Vert = "Alınan Çek/Senet";

                AddFrmCek.Cek_Hareket_TIP = Vert;
                AddFrmCek.Cek_ID= gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                f_Cek = new AddFrmCek();
                f_Cek.ShowDialog();
                CekListele();
            }
        }
        private void iSil_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                string Vert;
                string Cek_Durumu;
                Vert = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "VERITIP").ToString();
                Cek_Durumu = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "DURUMU").ToString();


                if (Cek_Durumu == "BEKLEMEDE")
                {
                    CEK_SIL();
                    CekListele();
                }
                else
                {
                    MessageBox.Show("Hareket görmüş çek için silme işlemi yapılamaz.");

                }
            }
        }

        private void barButtonItem8_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

            string Vert;
            string Cek_Durumu;
            Vert = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "VERITIP").ToString();
            Cek_Durumu = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "DURUMU").ToString();

            if (Cek_Durumu == "CİROLU")
            {
                MessageBox.Show("Ciro edilmiş çek/senet düzenleme yapılamaz. Sadece çeki geri çek işlemi yapabilirsiniz.");
            }
            else if (Cek_Durumu == "ÖDENDİ")
            {
                MessageBox.Show("Ödenmiş çek/senet düzenleme yapılamaz.");
            }
            else if (Cek_Durumu == "İADE")
            {
                MessageBox.Show("iade edilmiş çek/senet düzenleme yapılamaz.");
            }
            else if (Cek_Durumu == "TAHSİL EDİLDİ")
            {
                MessageBox.Show("Tahsil edilmiş çek/senet düzenleme yapılamaz.");
            }
            else
            {
                if (Vert == "13") Vert = "Verilen Çek/Senet";
                if (Vert == "14") Vert = "Alınan Çek/Senet";

                AddFrmCekUpdate.Cek_U_hareket_TIP = Vert;
                AddFrmCekUpdate.Cek_U_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                f_cek_update = new AddFrmCekUpdate();
                f_cek_update.ShowDialog();
                CekListele();
            }
        }
        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Çek (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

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

        private void CEK_GERI1()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Cek_Senet SET DURUMU=@DURUMU,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString() + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@DURUMU", "BEKLEMEDE");
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }
        private void CEK_GERI2()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record SET DRM=@DRM,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=(SELECT TOP 1 ID FROM Record WHERE KAYITID=" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString() + " ORDER BY ID DESC) ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@DRM", "0");
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

        }
        private void CEK_SIL()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Cek_Senet SET DRM=@DRM,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString() + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@DRM", "0");
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

            bag.Open();
            SqlCommand cmd2 = new SqlCommand("Update Record Set DRM=0  WHERE KAYITID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + "'", bag);
            cmd2.ExecuteNonQuery();
            bag.Close();

           
          
        }

        private void barButtonItem9_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Çeki Geri Çekmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                string Vert;
                string Cek_Durumu;
                Vert = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "VERITIP").ToString();
                Cek_Durumu = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "DURUMU").ToString();


                if (Cek_Durumu == "İADE")
                {
                    MessageBox.Show("iade edilmiş çek/senet geri çekilemez yapılamaz.");
                }
                else
                {
                    //AddFrmCekUpdate.Cek_U_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
                    CEK_GERI1();
                    CEK_GERI2();
                    CekListele();
                }
            }
        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            gridView1.SaveLayoutToXml("C:\\MuhendisERP\\FrmCek.XML");
        }

        private void iVarsayilan_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {


            try
            {
                if (System.IO.File.Exists("C:\\MuhendisERP\\xml\\FrmCek.XML") == true)
                {
                    gridView1.RestoreLayoutFromXml("C:\\MuhendisERP\\xml\\FrmCek.XML");
                }
            }
            catch (Exception)
            { }

        }
    }
}