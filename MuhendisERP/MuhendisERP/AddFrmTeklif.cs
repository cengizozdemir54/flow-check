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
    public partial class AddFrmTeklif : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddFrmTeklif()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string TeklifIslemi;
        public static string AddTeklifID;
        private void listele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlDataAdapter adtr = new SqlDataAdapter("Select * From TeklifSatir Where 1=0", bag);
            DataSet dt = new DataSet();
            adtr.Fill(dt, "Musteri");
            gridTeklif.DataSource = dt.Tables[0];
            adtr.Dispose();
            bag.Close();
        }
        private void listeleSatir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlDataAdapter adtr = new SqlDataAdapter("Select * From TeklifSatir Where TEKLIFID= " + AddTeklifID  + "", bag);
            DataSet dt = new DataSet();
            adtr.Fill(dt, "Musteri");
            gridTeklif.DataSource = dt.Tables[0];
            adtr.Dispose();
            bag.Close();
        }
        private void AddFrmTeklif_Load(object sender, EventArgs e)
        {
            if (TeklifIslemi == "Kaydet")
            {
                listele();
                txtteklifsekli.Text  = FrmTeklif.listefistipi1;
            }
            else if (TeklifIslemi == "Guncelle")
            {
                AddTeklifID = FrmTeklif.listefis;
                textEdit1.Text = FrmTeklif.listefis;
                txtteklifsekli.Text=FrmTeklif.listefistipi1;
                txtteklifdurumu.Text = FrmTeklif.listedurumu1 ;
                txtfirma.Text=FrmTeklif.listeyetkili ;
                txttelefon.Text = FrmTeklif.listetelefon1;
                txtemail.Text = FrmTeklif.listeemail1;
                txtkonu.Text = FrmTeklif.listekonu;
                txthazirlayan.Text = FrmTeklif.listehazirlayan1;
                txtodemesekli.Text = FrmTeklif.listeodemesekli1;
                txtteslimyeri.Text = FrmTeklif.listeteslimyeri1;
                txtTeklifTarih.Value = FrmTeklif.listetarihi1;
                txtteslimtarihi.Value = FrmTeklif.listeteslimtarihi1;
                txtOpsiyontarihi.Value = FrmTeklif.listeopsiyontarihi1;
                txtAciklama.Text = FrmTeklif.listeaciklama1;
                listeleSatir();
                txttoplamtutar.Text = FrmTeklif.listetoplamtutar1;
                txtkdvtutar.Text = FrmTeklif.listekdvtutar1;
                txtiskontotutar.Text = FrmTeklif.listeiskontotutar1;
                txtgeneltoplam.Text = FrmTeklif.listegeneltoplam1;
            }
            else if (TeklifIslemi == "Yazdir")
            {
                AddTeklifID = FrmTeklif.listefis;
                textEdit1.Text = FrmTeklif.listefis;
                txtteklifsekli.Text = FrmTeklif.listefistipi1;
                txtteklifdurumu.Text = FrmTeklif.listedurumu1;
                txtfirma.Text = FrmTeklif.listeyetkili;
                txttelefon.Text = FrmTeklif.listetelefon1;
                txtemail.Text = FrmTeklif.listeemail1;
                txtkonu.Text = FrmTeklif.listekonu;
                txthazirlayan.Text = FrmTeklif.listehazirlayan1;
                txtodemesekli.Text = FrmTeklif.listeodemesekli1;
                txtteslimyeri.Text = FrmTeklif.listeteslimyeri1;
                txtTeklifTarih.Value = FrmTeklif.listetarihi1;
                txtteslimtarihi.Value = FrmTeklif.listeteslimtarihi1;
                txtOpsiyontarihi.Value = FrmTeklif.listeopsiyontarihi1;
                txtAciklama.Text = FrmTeklif.listeaciklama1;
                listeleSatir();
                txttoplamtutar.Text = FrmTeklif.listetoplamtutar1;
                txtkdvtutar.Text = FrmTeklif.listekdvtutar1;
                txtiskontotutar.Text = FrmTeklif.listeiskontotutar1;
                txtgeneltoplam.Text = FrmTeklif.listegeneltoplam1;
                Teklif_Yazdir_Report();
            }
          

        }
        
        private void iGuncelle_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

        }

        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }

        private void iSil_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult cevap = MessageBox.Show("Teklifi sileceksiniz. Onaylıyor musunuz ?", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                if (TeklifIslemi == "Kaydet")
                {
                    this.Close();
                }
                else if (TeklifIslemi == "Guncelle")
                {
                    Teklif_Delete();
                    Teklif_Guncelle_Satir();
                }
                this.Close();
            }
        }
        private void barButtonItem1_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult cevap = MessageBox.Show("Yazdırma işlemine geçmeden önce Teklif Kaydedilecektir. Onaylıyor musunuz ?", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (cevap == DialogResult.Yes)
            {
                if (TeklifIslemi == "Kaydet")
                {
                    Teklif_Kaydet();
                }
                else if (TeklifIslemi == "Guncelle")
                {
                    Teklif_Guncelle();
                }
                Teklif_Yazdir_Report();
                this.Close();
            }
        }

        private void Teklif_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Teklif (TEKLIFSEKLI,TEKLIFDURUMU, FIRMA, TELEFON, EMAIL , KONU, HAZIRLAYAN, ODEMESEKLI , TESLIMYERI, TARIH, TESLIMTARIHI, OPSIYON  , ACIKLAMA  , TOPLAMTUTAR  , KDVTUTAR , ISKONTOTUTAR, GENELTOPLAM,USERID,LOGDATE) values (@TEKLIFSEKLI,@TEKLIFDURUMU, @FIRMA, @TELEFON, @EMAIL , @KONU, @HAZIRLAYAN, @ODEMESEKLI , @TESLIMYERI, @TARIH, @TESLIMTARIHI, @OPSIYON  , @ACIKLAMA  , @TOPLAMTUTAR  , @KDVTUTAR , @ISKONTOTUTAR, @GENELTOPLAM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TEKLIFSEKLI",txtteklifsekli.Text );
            komut.Parameters.AddWithValue("@TEKLIFDURUMU", txtteklifdurumu .Text );
            komut.Parameters.AddWithValue("@FIRMA", txtfirma.Text);
            komut.Parameters.AddWithValue("@TELEFON",txttelefon.Text );
            komut.Parameters.AddWithValue("@EMAIL",txtemail.Text );
            komut.Parameters.AddWithValue("@KONU", txtkonu.Text );
            komut.Parameters.AddWithValue("@HAZIRLAYAN", txthazirlayan.Text );
            komut.Parameters.AddWithValue("@ODEMESEKLI", txtodemesekli.Text );
            komut.Parameters.AddWithValue("@TESLIMYERI", txtteslimyeri.Text );
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime (txtTeklifTarih.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@TESLIMTARIHI", Convert.ToDateTime(txtteslimtarihi.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@OPSIYON", Convert.ToDateTime(txtOpsiyontarihi.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@ACIKLAMA", txtAciklama.Text );
            komut.Parameters.AddWithValue("@TOPLAMTUTAR", Convert.ToDecimal  (txttoplamtutar.Text ));
            komut.Parameters.AddWithValue("@KDVTUTAR",Convert.ToDecimal(txtkdvtutar.Text));
            komut.Parameters.AddWithValue("@ISKONTOTUTAR", Convert.ToDecimal(txtiskontotutar.Text));
            komut.Parameters.AddWithValue("@GENELTOPLAM", Convert.ToDecimal(txtgeneltoplam.Text));
            komut.Parameters.AddWithValue("@USERID",0);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
           
        }

        private void TeklifIDBUL()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT TOP 1 ID FROM  [MuhendisERP].[dbo].[Teklif] ORDER BY ID DESC";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                AddTeklifID = dr["ID"].ToString();
            }
            bag.Close();
        }

        private void Teklif_Yazdir_Report()
        {
            FrmTeklif frm = (FrmTeklif)Application.OpenForms["FrmTeklif"];
            frm.tekliflistele();
            frm.gridTeklifListe.Refresh();

            TeklifRapor report = new TeklifRapor();

            GridView view = gridTeklif.FocusedView as GridView;
            DataRow dRowBaslik = report.raporDataset1.Baslik.NewBaslikRow();

            dRowBaslik["ID"] = textEdit1.Text;
            dRowBaslik["TEKLIFSEKLI"] = txtteklifsekli.Text;
            dRowBaslik["TEKLIFDURUMU"] = txtteklifdurumu.Text;
            dRowBaslik["FIRMA"] = txtfirma.Text;
            dRowBaslik["TELEFON"] = txttelefon.Text;
            dRowBaslik["EMAIL"] = txtemail.Text;
            dRowBaslik["KONU"] = txtkonu.Text;
            dRowBaslik["HAZIRLAYAN"] = txthazirlayan.Text;
            dRowBaslik["ODEMESEKLI"] = txtodemesekli.Text;
            dRowBaslik["TESLIMYERI"] = txtteslimyeri.Text;
            dRowBaslik["TARIH"] = Convert.ToDateTime(txtTeklifTarih.Value.ToShortDateString());
            dRowBaslik["TESLIMTARIHI"] = Convert.ToDateTime(txtteslimtarihi.Value.ToShortDateString());
            dRowBaslik["OPSIYON"] = Convert.ToDateTime(txtOpsiyontarihi.Value.ToShortDateString());
            dRowBaslik["ACIKLAMA"] = txtAciklama.Text;
            dRowBaslik["TOPLAMTUTAR"] = txttoplamtutar.Text;
            dRowBaslik["KDVTUTAR"] = txtkdvtutar.Text;
            dRowBaslik["ISKONTOTUTAR"] = txtiskontotutar.Text;
            dRowBaslik["GENELTOPLAM"] = txtgeneltoplam.Text;
            dRowBaslik["USERID"] = "0";
            dRowBaslik["DOVIZ"] = "TL";

            report.raporDataset1.Baslik.Rows.Add(dRowBaslik);
            for (int i = 0; i < gridView1.RowCount - 1; i++)
            {
                DataRow dRowDetail = report.raporDataset1.Detay.NewDetayRow();

                dRowDetail["SIRANO"] = (i + 1).ToString();
                dRowDetail["CINSI"] = view.GetRowCellValue(i, "CINSI");
                dRowDetail["MIKTAR"] = view.GetRowCellValue(i, "MIKTAR");
                dRowDetail["BIRIM"] = view.GetRowCellValue(i, "BIRIM");
                dRowDetail["ACIKLAMA"] = view.GetRowCellValue(i, "ACIKLAMA");
                dRowDetail["DOVIZTURU"] = view.GetRowCellValue(i, "DOVIZTURU");
                dRowDetail["FIYAT"] = String.Format("{0:n2}", view.GetRowCellValue(i, "FIYAT"));
                dRowDetail["TUTAR"] = String.Format("{0:n2}", view.GetRowCellValue(i, "TUTAR"));
                report.raporDataset1.Detay.Rows.Add(dRowDetail);
            }

            //DizaynSec = FrmYazdirKontrol.yazdirkontrol;
            //DizaynSec = DizaynSec.Replace("/", "//");
            //if (System.IO.File.Exists(DizaynSec) == true)
            //{
            //    report.LoadLayout(DizaynSec);
            //}

            report.Name = "Teklif - " + textEdit1.Text;
            PdfExportOptions pdfOptions = report.ExportOptions.Pdf;
            report.ShowPreview();
            this.Dispose();

        }
        private void Teklif_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Teklif SET TEKLIFSEKLI=@TEKLIFSEKLI,TEKLIFDURUMU=@TEKLIFDURUMU, FIRMA=@FIRMA, TELEFON=@TELEFON, EMAIL=@EMAIL , KONU=@KONU, HAZIRLAYAN=@HAZIRLAYAN, ODEMESEKLI =@ODEMESEKLI, TESLIMYERI=@TESLIMYERI, TARIH=@TARIH, TESLIMTARIHI=@TESLIMTARIHI, OPSIYON =@OPSIYON , ACIKLAMA=@ACIKLAMA  , TOPLAMTUTAR=@TOPLAMTUTAR  , KDVTUTAR =@KDVTUTAR, ISKONTOTUTAR=@ISKONTOTUTAR, GENELTOPLAM=@GENELTOPLAM,USERID=@USERID,LOGDATE=@LOGDATE WHERE ID = " + AddTeklifID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TEKLIFSEKLI", txtteklifsekli.Text);
            komut.Parameters.AddWithValue("@TEKLIFDURUMU", txtteklifdurumu.Text);
            komut.Parameters.AddWithValue("@FIRMA", txtfirma.Text);
            komut.Parameters.AddWithValue("@TELEFON", txttelefon.Text);
            komut.Parameters.AddWithValue("@EMAIL", txtemail.Text);
            komut.Parameters.AddWithValue("@KONU", txtkonu.Text);
            komut.Parameters.AddWithValue("@HAZIRLAYAN", txthazirlayan.Text);
            komut.Parameters.AddWithValue("@ODEMESEKLI", txtodemesekli.Text);
            komut.Parameters.AddWithValue("@TESLIMYERI", txtteslimyeri.Text);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(txtTeklifTarih.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@TESLIMTARIHI", Convert.ToDateTime(txtteslimtarihi.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@OPSIYON", Convert.ToDateTime(txtOpsiyontarihi.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@ACIKLAMA", txtAciklama.Text);
            komut.Parameters.AddWithValue("@TOPLAMTUTAR", Convert.ToDecimal ( txttoplamtutar.Text));
            komut.Parameters.AddWithValue("@KDVTUTAR", Convert.ToDecimal(txtkdvtutar.Text));
            komut.Parameters.AddWithValue("@ISKONTOTUTAR", Convert.ToDecimal(txtiskontotutar.Text));
            komut.Parameters.AddWithValue("@GENELTOPLAM", Convert.ToDecimal(txtgeneltoplam.Text));
            komut.Parameters.AddWithValue("@USERID", "0");
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

            Teklif_Guncelle_Satir();
            Teklif_Satir_Kaydet();
        }

        private void Teklif_Guncelle_Satir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "Delete TeklifSatir WHERE TEKLIFID = " + AddTeklifID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.ExecuteNonQuery();
            bag.Close();
        }

        private void Teklif_Delete()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "Delete TeklifSatir WHERE TEKLIFID = " + AddTeklifID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.ExecuteNonQuery();
            bag.Close();
        }

        string ts_cinsi, ts_aciklama, ts_birim, ts_dovizturu;
        decimal ts_miktar, ts_fiyat, ts_tutar;
        private void Teklif_Satir_Kaydet()
        {
          

                for (int i = 0; i < gridView1.RowCount -1 ; i++)
            {

                ts_cinsi = gridView1.GetRowCellValue(i,"CINSI").ToString ();
                ts_aciklama = gridView1.GetRowCellValue(i, "ACIKLAMA").ToString();
                ts_birim = gridView1.GetRowCellValue(i, "BIRIM").ToString();
                ts_dovizturu = gridView1.GetRowCellValue(i, "DOVIZTURU").ToString();
                try { ts_miktar = Convert.ToDecimal(gridView1.GetRowCellValue(i, "MIKTAR").ToString()); } catch (Exception ) { ts_miktar = 0; }
                try { ts_fiyat = Convert.ToDecimal(gridView1.GetRowCellValue(i, "FIYAT").ToString()); } catch (Exception) { ts_fiyat = 0; }
                try { ts_tutar = Convert.ToDecimal(gridView1.GetRowCellValue(i, "TUTAR").ToString()); } catch (Exception) { ts_tutar = 0; }


                if (bag.State == ConnectionState.Closed) bag.Open();
                string ekle = "insert into TeklifSatir (TEKLIFID      ,CINSI      ,ACIKLAMA      ,BIRIM      ,MIKTAR      ,DOVIZTURU      ,FIYAT      ,TUTAR) values (@TEKLIFID      ,@CINSI      ,@ACIKLAMA      ,@BIRIM      ,@MIKTAR      ,@DOVIZTURU      ,@FIYAT      ,@TUTAR)";
                SqlCommand komut = new SqlCommand(ekle, bag);
                if (TeklifIslemi == "Kaydet")
                {
                    komut.Parameters.AddWithValue("@TEKLIFID", AddTeklifID);
                }
                else if (TeklifIslemi == "Guncelle")
                {
                    AddTeklifID = FrmTeklif.listefis;
                    komut.Parameters.AddWithValue("@TEKLIFID", AddTeklifID);
                }
                
                komut.Parameters.AddWithValue("@CINSI",ts_cinsi);
                komut.Parameters.AddWithValue("@ACIKLAMA", ts_aciklama);
                komut.Parameters.AddWithValue("@BIRIM", ts_birim);
                komut.Parameters.AddWithValue("@MIKTAR", ts_miktar);
                komut.Parameters.AddWithValue("@DOVIZTURU", ts_dovizturu);
                komut.Parameters.AddWithValue("@FIYAT",ts_fiyat);
                komut.Parameters.AddWithValue("@TUTAR", ts_tutar);
                komut.ExecuteNonQuery();
                bag.Close();
            }
        }
        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                if (TeklifIslemi == "Kaydet")
                {
                    Teklif_Kaydet();
                    TeklifIDBUL();
                    Teklif_Satir_Kaydet();
                }
                else if (TeklifIslemi =="Guncelle")
                {
                    Teklif_Guncelle();
                }


                FrmTeklif  frm = (FrmTeklif)Application.OpenForms["FrmTeklif"];
                frm.tekliflistele();
                frm.gridTeklifListe.Refresh();
                this.Close();

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
        }

        private void txtiskontotutar_TextChanged(object sender, EventArgs e)
        {
            try
            {
                toplamlar_hesapla();
            }
            catch (Exception)
            { }
        }

        decimal Hmiktar, Hfiyat, HTutar;
        private void gridView1_CellValueChanged(object sender, DevExpress.XtraGrid.Views.Base.CellValueChangedEventArgs e)
        {
            if (e.Column.Name == "gridColumn2" || e.Column.Name == "gridColumn71")
            {
                    const int index = 0;
                    object val = repositoryItemComboBox1.Items[index];
                    if (gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "DOVIZTURU").ToString() == "") gridView1.SetRowCellValue(gridView1.FocusedRowHandle, "DOVIZTURU", val);
                    object val2 = repositoryItemComboBox2.Items[index];
                    if (gridView1.GetRowCellValue (gridView1.FocusedRowHandle,"BIRIM").ToString () =="" )  gridView1.SetRowCellValue(gridView1.FocusedRowHandle, "BIRIM", val2);
                    SendKeys.Send("{Down}");
                    SendKeys.Send("{Up}");

            }
            if (e.Column.Name == "gridColumn4" || e.Column.Name == "gridColumn5")
            {

                var rowHandle = gridView1.FocusedRowHandle;

                if (gridView1.GetRowCellValue(rowHandle, "MIKTAR").ToString() == "")
                { Hmiktar = 1; }
                else { Hmiktar = Convert.ToDecimal(gridView1.GetRowCellValue(rowHandle, "MIKTAR")); }


                if (gridView1.GetRowCellValue(rowHandle, "FIYAT").ToString() == "")
                { Hfiyat = 0; }
                else { Hfiyat = Convert.ToDecimal(gridView1.GetRowCellValue(rowHandle, "FIYAT")); }

                HTutar = Hmiktar * Hfiyat;
                gridView1.SetRowCellValue(rowHandle, "TUTAR", HTutar);
            }
            try
            {
                toplamlar_hesapla();
            }
            catch (Exception)
            { }
        }
        decimal Htoplamutar, Hkdvtutar, Hiskontotutar, Hgeneltoplam;
        decimal Htoplatutar;
        private void toplamlar_hesapla()
        {
            Htoplatutar = 0;
            for (int i = 0; i < gridView1.RowCount; i++)
            {
                if (gridView1.GetRowCellValue(i, "TUTAR") == null || gridView1.GetRowCellValue(i, "TUTAR").ToString() == "")
                {
                    Htoplatutar += 0;
                }
                else { Htoplatutar += Convert.ToDecimal(gridView1.GetRowCellValue(i, gridColumn8)); }
            }
            Htoplamutar = Htoplatutar;
            Hkdvtutar = Htoplamutar * 18 / 100;
            if (txtiskontotutar.Text != "") Hiskontotutar = Convert.ToDecimal(txtiskontotutar.Text.Replace ("TL","").Replace ("₺", ""));
            else Hiskontotutar = 0;

            Hgeneltoplam = Htoplamutar + Hkdvtutar - Hiskontotutar;

            txttoplamtutar.Text = Htoplamutar.ToString();
            txtkdvtutar.Text = Hkdvtutar.ToString();
            txtiskontotutar.Text = Hiskontotutar.ToString();
            txtgeneltoplam.Text = Hgeneltoplam.ToString();

        }
    }
}