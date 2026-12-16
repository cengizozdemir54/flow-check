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
using DevExpress.XtraGrid;

namespace MuhendisERP
{
    public partial class AddFrmSantiye : DevExpress.XtraEditors.XtraForm
    {
        AddGider f_Gider = null;
        AddTahsilat f_Tahsilat = null;
        FrmTahsilatSekli F_T_Sekli = null;
        AddIsAnlasma f_IsAnlasma = null;
        AddSozlesmeDIsler f_Sozd = null;
        FrmKasaHareket f_kasa_hareket = null;
        FrmBankaHareket f_banka_hareket = null;
        AddFrmCek f_cek_hareket = null;
        AddFrmBarter  f_barter_hareket = null;
   


        public AddFrmSantiye()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string Santiye_Islem_ID;
        public static string Santiye_Islem_FIRMAID;

        public void SantiyeBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "  SELECT HP.HESAP,FIRMAID,SANTIYEADI,SOZLESMETARIHI,SOZLESMEBEDELI,Santiye.YETKILI,Santiye.YETKILI2,Santiye.TELEFON2,Santiye.TELEFON,Santiye.ACIKLAMA  FROM Santiye   LEFT OUTER JOIN Hesap HP ON HP.ID = Santiye.FIRMAID AND HP.ACCOUNTTYPE =1   WHERE   Santiye.DRM=1 AND Santiye.ID=" + Santiye_Islem_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                
                txtSantiyeAdi.Text = dr["SANTIYEADI"].ToString();
                txtSozlesmeBedeli.Text = dr["SOZLESMEBEDELI"].ToString();
                txtFirma.Text = dr["HESAP"].ToString();
                txtSozlesmeTarihi.Text = txtSozlesmeTarihi.Text +" "+ Convert.ToDateTime(dr["SOZLESMETARIHI"].ToString()).ToString ("dd.MM.yyyy");
                txtYetkili1.Text = txtYetkili1.Text + " " + dr["YETKILI"].ToString();
                txtTelefon1.Text = txtTelefon1.Text + " " + dr["TELEFON"].ToString();
                txtYetkili2.Text = txtYetkili2.Text + " " + dr["YETKILI2"].ToString();
                txtTelefon2.Text = txtTelefon2.Text + " " + dr["TELEFON2"].ToString();
                label15.Text = dr["FIRMAID"].ToString();
                if (dr["ACIKLAMA"].ToString()=="")
                {
                    txtAciklama.Text = "";
                }
                else
                {
                    txtAciklama.Text = txtAciklama.Text + " " + dr["ACIKLAMA"].ToString();
                }
               
            }
            bag.Close();
        }
        public void SantiyeBilgileriniGetirGider()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT  Record_GT.ID,SANTIYEID,VERITIP,HESAPID,TARIH,Record_GT.ACIKLAMA,NOTE,FIYAT,DURUM,Record_GT.DRM,Record_GT.USERID,Record_GT.LOGDATE,HP.HESAP   FROM MuhendisERP.dbo.Record_GT LEFT OUTER JOIN Hesap HP ON HP.ID = Record_GT.HESAPID AND HP.ACCOUNTTYPE IN (1,2,3)  WHERE VERITIP=11 AND Record_GT.DRM=1 AND SANTIYEID=" + Santiye_Islem_ID + " ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Record_GT");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void SantiyeBilgileriniGetirTahsilat()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT  Record_GT.ID,SANTIYEID,VERITIP,HESAPID,TARIH,Record_GT.ACIKLAMA,NOTE,FIYAT,DURUM,Record_GT.DRM,Record_GT.USERID,Record_GT.LOGDATE,HP.HESAP,VR.TANIM_TIP AS TIP   FROM MuhendisERP.dbo.Record_GT LEFT OUTER JOIN Hesap HP ON HP.ID = Record_GT.HESAPID AND HP.ACCOUNTTYPE =1 LEFT OUTER JOIN Veri_Tip VR ON VR.TIP=Record_GT.VERITIP WHERE VERITIP IN (5,12,14,19) AND Record_GT.DRM=1 AND  SANTIYEID=" + Santiye_Islem_ID + "  UNION ALL SELECT [Cek_Senet].ID,SANTIYEID,VERITIP,FIRMAID,ISLEMTARIHI,Cek_Senet.ACIKLAMA,Cek_Senet.ACIKLAMA,TUTAR,DURUMU,Cek_Senet.DRM,Cek_Senet.USERID,Cek_Senet.LOGDATE,'',VR.TANIM_TIP AS TIP  FROM Cek_Senet LEFT OUTER JOIN Veri_Tip VR ON VR.TIP=Cek_Senet.VERITIP WHERE VERITIP IN (5,12,14) AND DRM=1 AND  SANTIYEID=" + Santiye_Islem_ID + " ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Record_GT");
            gridControl2.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void SantiyeIsAnlasmalariGetir()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT  Is_Anlasma.ID,SANTIYEID,FIRMAID,TARIH,Is_Anlasma.ACIKLAMA,FIYAT,Is_Anlasma.ACIKLAMA,Is_Anlasma.DRM,Is_Anlasma.USERID,Is_Anlasma.LOGDATE,HP.HESAP   FROM MuhendisERP.dbo.Is_Anlasma LEFT OUTER JOIN Hesap HP ON HP.ID = Is_Anlasma.FIRMAID AND HP.ACCOUNTTYPE IN(1,2,3)  WHERE  Is_Anlasma.DRM=1 AND  Is_Anlasma.SANTIYEID =" + Santiye_Islem_ID + " ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Is_Anlasma");
            gridControl3.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void SantiyeSozlesmeDısıIslerGetir()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("  SELECT  Sozlesme_D_Isler.ID,SANTIYEID,FIRMAID,TARIH,Sozlesme_D_Isler.YAPILANIS,FIYAT,Sozlesme_D_Isler.DRM,Sozlesme_D_Isler.USERID,Sozlesme_D_Isler.LOGDATE,HP.HESAP    FROM MuhendisERP.dbo.Sozlesme_D_Isler   LEFT OUTER JOIN Hesap HP ON HP.ID = Sozlesme_D_Isler.FIRMAID AND HP.ACCOUNTTYPE IN(1,2,3)  WHERE Sozlesme_D_Isler.DRM=1  AND Sozlesme_D_Isler.SANTIYEID=" + Santiye_Islem_ID + " ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Sozlesme_D_Isler");
            gridControl4.DataSource = dt.Tables[0];
            bag.Close();
        }

        private void AddFrmSantiye_Load(object sender, EventArgs e)
        {
            SantiyeBilgileriniGetir();
            SantiyeBilgileriniGetirGider();
            SantiyeBilgileriniGetirTahsilat();
            SantiyeIsAnlasmalariGetir();
            SantiyeSozlesmeDısıIslerGetir();
        }
        private void simpleButton1_Click(object sender, EventArgs e)
        {
            AddGider.GIDER_ISLEM = "Kaydet";
            AddGider.GIDER_SANTIYE_ID = Santiye_Islem_ID;
            f_Gider = new AddGider();
            f_Gider.ShowDialog();
        }
        private void simpleButton3_Click(object sender, EventArgs e)
        {
            AddGider.GIDER_ISLEM = "Guncelle";
            AddGider.GIDER_SANTIYE_ID = Santiye_Islem_ID;
            AddGider.GIDER_ID = gridView1.GetRowCellValue (gridView1.FocusedRowHandle,"ID").ToString ();
            f_Gider = new AddGider();
            f_Gider.ShowDialog();
        }
        private void simpleButton10_Click(object sender, EventArgs e)
        {
            AddIsAnlasma.IsAnlasma_Islemi = "Kaydet";
            AddIsAnlasma.IsAnlasma_SANTIYE_ID = Santiye_Islem_ID;
            f_IsAnlasma = new AddIsAnlasma();
            f_IsAnlasma.ShowDialog();
        }
        private void simpleButton8_Click(object sender, EventArgs e)
        {
            AddIsAnlasma.IsAnlasma_Islemi = "Guncelle";
            AddIsAnlasma.IsAnlasma_SANTIYE_ID = Santiye_Islem_ID;
            AddIsAnlasma.IsAnlasma_ID = gridView3.GetRowCellValue(gridView3.FocusedRowHandle, "ID").ToString();
            f_IsAnlasma = new AddIsAnlasma();
            f_IsAnlasma.ShowDialog();
        }
        private void simpleButton17_Click(object sender, EventArgs e)
        {
            AddSozlesmeDIsler.SOZ_D_ISLER_ISLEM = "Kaydet";
            AddSozlesmeDIsler.SOZ_D_ISLER_SANTIYE_ID = Santiye_Islem_ID;
            f_Sozd = new AddSozlesmeDIsler();
            f_Sozd.ShowDialog();
        }
        private void simpleButton7_Click(object sender, EventArgs e)
        {
            AddSozlesmeDIsler.SOZ_D_ISLER_ISLEM = "Guncelle";
            AddSozlesmeDIsler.SOZ_D_ISLER_SANTIYE_ID = Santiye_Islem_ID;
            AddSozlesmeDIsler.SOZ_D_ISLER_ID = gridView4.GetRowCellValue(gridView4.FocusedRowHandle, "ID").ToString();
            f_Sozd = new AddSozlesmeDIsler();
            f_Sozd.ShowDialog();
        }
        private void simpleButton2_Click(object sender, EventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Update Record_GT Set DRM=0  WHERE ID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();

                bag.Open();
                cmd = new SqlCommand("Update Record Set DRM=0  WHERE KAYITID='" + gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();

                SantiyeBilgileriniGetirGider ();
                gridControl1 .Refresh();
            }
        }
        private void simpleButton9_Click(object sender, EventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Update Is_Anlasma Set DRM=0  WHERE ID='" + gridView3.GetRowCellValue(gridView3.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();

                SantiyeIsAnlasmalariGetir();
                gridControl3.Refresh();
            }
        }
        private void simpleButton16_Click(object sender, EventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Update Sozlesme_D_Isler Set DRM=0  WHERE ID='" + gridView4.GetRowCellValue(gridView4.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();

                bag.Open();
                cmd = new SqlCommand("Update Record Set DRM=0  WHERE KAYITID='" + gridView4.GetRowCellValue(gridView4.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();

                SantiyeSozlesmeDısıIslerGetir();
                gridControl4.Refresh();
            }
        }
        private void simpleButton15_Click(object sender, EventArgs e)
        {
            
            F_T_Sekli = new FrmTahsilatSekli();
            F_T_Sekli.ShowDialog();

            if (FrmTahsilatSekli.TAHSILAT_SECILEN_FORM=="BANKA" || FrmTahsilatSekli.TAHSILAT_SECILEN_FORM == "KASA")
            {
                AddTahsilat.TAHSILAT_ISLEM = "Kaydet";
                AddTahsilat.TAHSILAT_SANTIYE_ID = "";
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_X = "";
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ADI_X = "";
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_2 = "";
                AddTahsilat.TAHSILAT_SANTIYE_ID = Santiye_Islem_ID;
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_X = FrmTahsilatSekli.TAHSILAT_CARI_ID;
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ADI_X = FrmTahsilatSekli.TAHSILAT_CARI_ADI;
                AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_2 = label15.Text;
                if (AddTahsilat.TAHSILAT_SANTIYE_CARI_ID_X != "")
                {
                    f_Tahsilat = new AddTahsilat();
                    f_Tahsilat.ShowDialog();
                }
              
            }
            else if (FrmTahsilatSekli.TAHSILAT_SECILEN_FORM == "BARTER")
            {
                AddFrmBarter.BARTER_ISLEM = "Kaydet";
                AddFrmBarter.BARTER_SANTIYE_ID = Santiye_Islem_ID;
                AddFrmBarter.BARTER_SANTIYE_CARI_ID_X = "";
                AddFrmBarter.BARTER_SANTIYE_CARI_ADI_X = "";
                AddFrmBarter.BARTER_SANTIYE_CARI_ID_X = label15.Text;
                AddFrmBarter.BARTER_SANTIYE_CARI_ADI_X = txtFirma.Text;
                f_barter_hareket = new AddFrmBarter();
                f_barter_hareket.ShowDialog();
            }
            else if (FrmTahsilatSekli.TAHSILAT_SECILEN_FORM == "ÇEK/SENET")
            {
                AddFrmCek.Cek_SANTIYE_ID = "";
                AddFrmCek.Cek_SANTIYE_ID = Santiye_Islem_ID;
                AddFrmCek.Cek_Islemi = "Kaydet";
                AddFrmCek.Cek_Hareket_TIP = "Alınan Çek/Senet";
                f_cek_hareket = new AddFrmCek();
                f_cek_hareket.ShowDialog();
                AddFrmCek.Cek_SANTIYE_ID = "0";
            }


            SantiyeBilgileriniGetirTahsilat();
        }
        private void simpleButton13_Click(object sender, EventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Güncellemek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                

                string vert = gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "VERITIP").ToString();
                if ( vert == "12")
                {
                    AddTahsilat.TAHSILAT_ISLEM = "Guncelle";
                    AddTahsilat.TAHSILAT_SANTIYE_ID = Santiye_Islem_ID;
                    AddTahsilat.TAHSILAT_ID = gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "ID").ToString();
                    f_Tahsilat = new AddTahsilat();
                    f_Tahsilat.ShowDialog();
                }
                else if (vert == "5" )
                {
                    AddFrmBarter.BARTER_ISLEM = "Guncelle";
                    AddFrmBarter.BARTER_SANTIYE_ID = Santiye_Islem_ID;
                    AddFrmBarter.BARTER_ID = gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "ID").ToString();
                    AddFrmBarter.BARTER_SANTIYE_CARI_ID_X = "";
                    AddFrmBarter.BARTER_SANTIYE_CARI_ADI_X = "";
                    AddFrmBarter.BARTER_SANTIYE_CARI_ID_X = label15.Text;
                    AddFrmBarter.BARTER_SANTIYE_CARI_ADI_X = txtFirma.Text;
                    f_barter_hareket = new AddFrmBarter();
                    f_barter_hareket.ShowDialog();
                }
                else if (vert == "14")
                {
                    AddFrmCek.Cek_Islemi = "Guncelle";
                    AddFrmCek.Cek_Hareket_TIP = "Alınan Çek/Senet";
                    AddFrmCek.Cek_ID = gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "ID").ToString();
                    f_cek_hareket = new AddFrmCek();
                    f_cek_hareket.ShowDialog();
                }
                gridControl2.Refresh();
                SantiyeBilgileriniGetirTahsilat();

            }


       
        }
        private void simpleButton14_Click(object sender, EventArgs e)
        {
            DialogResult cevap;
            cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                bag.Open();
                SqlCommand cmd = new SqlCommand("Update Record Set DRM=0  WHERE KAYITID='" + gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "ID") + "'", bag);
                cmd.ExecuteNonQuery();
                bag.Close();

                string vert = gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "VERITIP").ToString();
                if (vert =="5" || vert =="12")
                {
                    bag.Open();
                    cmd = new SqlCommand("Update Record_GT Set DRM=0  WHERE ID='" + gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "ID") + "'", bag);
                    cmd.ExecuteNonQuery();
                    bag.Close();
                }
                else
                {
                    bag.Open();
                    cmd = new SqlCommand("Update Cek_Senet Set DRM=0  WHERE ID='" + gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "ID") + "'", bag);
                    cmd.ExecuteNonQuery();
                    bag.Close();
                }

                gridControl2.Refresh();
                SantiyeBilgileriniGetirTahsilat();
              
            }
        }

        private void simpleButton6_Click(object sender, EventArgs e)
        {
                Rapor_IsSonu report = new Rapor_IsSonu();

                //GridView view = gridControl1.FocusedView as GridView;
                //GridView view2 = gridControl2.FocusedView as GridView;
                GridView view3 = gridControl3.FocusedView as GridView;
                GridView view4 = gridControl4.FocusedView as GridView;

                report.xrLabel37.Text = txtSozlesmeBedeli.Text;
                report.xrLabel38.Text = txtSantiyeAdi.Text;
                report.xrLabel56.Text = txtFirma.Text;

                report.xrLabel57.Text = txtSozlesmeTarihi.Text.Replace("Sözleşme Tarihi : ", "");
                report.xrLabel58.Text = txtYetkili1.Text.Replace("Yetkili 1 : ", "");
                report.xrLabel59.Text = txtTelefon1.Text.Replace("Telefon : ", "");
                report.xrLabel33.Text = txtYetkili2.Text.Replace("Yetkili 2 : ", "");
                report.xrLabel34.Text = txtTelefon2.Text.Replace("Telefon : ", "");
                report.xrLabel35.Text = txtAciklama.Text.Replace("Açıklama : ", "");

            report.xrTableCell1.Text = summaryValue_Gider.ToString("c2");
            report.xrTableCell7.Text = summaryValue_Tahsilat.ToString("c2");
            decimal kar_zarart;
            kar_zarart = -1 * (summaryValue_Gider - summaryValue_Tahsilat);
            report.xrTableCell3.Text = kar_zarart.ToString("c2");


            for (int i = 0; i < gridView3.RowCount; i++)
            {
                DataRow dRowDetail = report.raporDataset21.IsAnlasma.NewIsAnlasmaRow();
                string abbb;
                abbb = view3.GetRowCellValue(i, "TARIH").ToString ();
                dRowDetail["TARIH"] = abbb.Substring(0, 10);
                dRowDetail["HESAP"] = view3.GetRowCellValue(i, "HESAP");
                dRowDetail["YETKILI"] = view3.GetRowCellValue(i, "YETKILI");
                dRowDetail["TELEFON"] = view3.GetRowCellValue(i, "TELEFON");
                dRowDetail["ACIKLAMA"] = view3.GetRowCellValue(i, "ACIKLAMA");
                dRowDetail["FIYAT"] = String.Format("{0:n2}", view3.GetRowCellValue(i, "FIYAT")) + " TL";
                report.raporDataset21.IsAnlasma.Rows.Add(dRowDetail);
            }

            for (int i = 0; i < gridView4.RowCount; i++)
            {
                DataRow dRowDetail = report.raporDataset21.Soz_Isler.NewSoz_IslerRow();
                dRowDetail["YAPILANIS"] = view4.GetRowCellValue(i, "YAPILANIS");
                string abbb;
                abbb = view4.GetRowCellValue(i, "TARIH").ToString();
                dRowDetail["TARIH"] = abbb.Substring(0, 10);
                dRowDetail["HESAP"] = view4.GetRowCellValue(i, "HESAP");
                dRowDetail["FIYAT"] = String.Format("{0:n2}", view4.GetRowCellValue(i, "FIYAT"))+ " TL";
                report.raporDataset21.Soz_Isler.Rows.Add(dRowDetail);
            }

            //for (int i = 0; i < gridView2.RowCount - 1; i++)
            //{
            //    DataRow dRowDetail = report.raporDataset21.Tahsilat.NewTahsilatRow();
            //    dRowDetail["ACIKLAMA"] = view2.GetRowCellValue(i, "ACIKLAMA");
            //    dRowDetail["TARIH"] = view2.GetRowCellValue(i, "TARIH");
            //    dRowDetail["NOTE"] = view2.GetRowCellValue(i, "NOTE");
            //    dRowDetail["FIYAT"] = String.Format("{0:n2}", view2.GetRowCellValue(i, "FIYAT"));
            //    report.raporDataset24.Tahsilat.Rows.Add(dRowDetail);
            //}



            //for (int i = 0; i < gridView3.RowCount - 1; i++)
            //{
            //    DataRow dRowDetail = report.raporDataset21.IsAnlasma.NewIsAnlasmaRow();
            //    dRowDetail["TARIH"] = view3.GetRowCellValue(i, "TARIH");
            //    dRowDetail["HESAP"] = view3.GetRowCellValue(i, "HESAP");
            //    dRowDetail["YETKILI"] = view3.GetRowCellValue(i, "YETKILI");
            //    dRowDetail["TELEFON"] = view3.GetRowCellValue(i, "TELEFON");
            //    dRowDetail["ACIKLAMA"] = view3.GetRowCellValue(i, "ACIKLAMA");
            //    dRowDetail["FIYAT"] = String.Format("{0:n2}", view3.GetRowCellValue(i, "FIYAT"));
            //    report.raporDataset24.IsAnlasma.Rows.Add(dRowDetail);
            //}

            //for (int i = 0; i < gridView4.RowCount - 1; i++)
            //{
            //    DataRow dRowDetail = report.raporDataset21.Soz_Isler.NewSoz_IslerRow();
            //    dRowDetail["YAPILANIS"] = view4.GetRowCellValue(i, "YAPILANIS");
            //    dRowDetail["TARIH"] = view4.GetRowCellValue(i, "TARIH");
            //    dRowDetail["HESAP"] = view4.GetRowCellValue(i, "HESAP");
            //    dRowDetail["FIYAT"] = String.Format("{0:n2}", view4.GetRowCellValue(i, "FIYAT"));
            //    report.raporDataset24.Soz_Isler.Rows.Add(dRowDetail);
            //}

            report.Name = "iş Sonu Raporu";
                PdfExportOptions pdfOptions = report.ExportOptions.Pdf;
                report.ShowPreview();
                this.Dispose();
            
        }
        decimal summaryValue_Gider;
        decimal summaryValue_Tahsilat;
        private void gridView1_CustomDrawFooterCell(object sender, FooterCellCustomDrawEventArgs e)
        {
            GridSummaryItem summary = e.Info.SummaryItem;
            // Obtain the total summary's value.
            summaryValue_Gider = Convert.ToDecimal (summary.SummaryValue);
            //string summaryText = String.Format("{0} {1} = {2:c2}", summary.SummaryType, e.Column.GetCaption(), summaryValue);
            //e.Info.DisplayText = summaryText;
        }

        private void gridView2_CustomDrawFooterCell(object sender, FooterCellCustomDrawEventArgs e)
        {
            GridSummaryItem summary = e.Info.SummaryItem;
            // Obtain the total summary's value.
            summaryValue_Tahsilat = Convert.ToDecimal(summary.SummaryValue);
        }

        private void simpleButton19_Click(object sender, EventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Sözleşme Dışı İşler (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

                gridView4.ExportToXls(saveFileDialog1.FileName, _Options);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "Excel dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }

        }

        private void simpleButton18_Click(object sender, EventArgs e)
        {

            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "PDF Dosyaları (*.pdf)|*.pdf";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.PdfExportOptions _Options = new DevExpress.XtraPrinting.PdfExportOptions();

                gridView4.ExportToPdf(saveFileDialog1.FileName);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "PDF dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }
        }

        private void simpleButton5_Click(object sender, EventArgs e)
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

        private void simpleButton4_Click(object sender, EventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Gider Listesi (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

                gridView1.ExportToXls(saveFileDialog1.FileName, _Options);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "Excel dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }
        }

        private void simpleButton11_Click(object sender, EventArgs e)
        {

            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "PDF Dosyaları (*.pdf)|*.pdf";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.PdfExportOptions _Options = new DevExpress.XtraPrinting.PdfExportOptions();

                gridView2.ExportToPdf(saveFileDialog1.FileName);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "PDF dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }
        }

        private void simpleButton12_Click(object sender, EventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "Tahsilat Listesi (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

                gridView1.ExportToXls(saveFileDialog1.FileName, _Options);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "Excel dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }
        }

        private void simpleButton21_Click(object sender, EventArgs e)
        {


            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "PDF Dosyaları (*.pdf)|*.pdf";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.PdfExportOptions _Options = new DevExpress.XtraPrinting.PdfExportOptions();

                gridView3.ExportToPdf(saveFileDialog1.FileName);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "PDF dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }
        }

        private void simpleButton20_Click(object sender, EventArgs e)
        {
            saveFileDialog1.FileName = "Report (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ")";
            saveFileDialog1.Filter = "XLS Dosyaları (*.xls)|*.xls";
            saveFileDialog1.InitialDirectory = "c:";


            if (saveFileDialog1.ShowDialog() == DialogResult.OK)
            {

                DevExpress.XtraPrinting.XlsExportOptions _Options = new DevExpress.XtraPrinting.XlsExportOptions();

                _Options.SheetName = "İş Anlaşmaları (" + DateTime.Now.Day + "." + DateTime.Now.Month + "." + DateTime.Now.Year + ").xls";

                gridView3.ExportToXls(saveFileDialog1.FileName, _Options);

                if (MessageBox.Show("Aktarılan dosyayı şimdi görmek ister misiniz?", "Excel dosyası", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
                {
                    System.Diagnostics.Process.Start(saveFileDialog1.FileName);
                }

            }
        }
    }
}