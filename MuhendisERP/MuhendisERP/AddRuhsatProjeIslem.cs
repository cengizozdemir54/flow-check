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
    public partial class AddRuhsatProjeIslem : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddRuhsatProjeIslem()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string TeklifIslemi;
        public static string AddTeklifID;
        AddSozlesmeDIsler f_Sozd = null;
        private void listele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlDataAdapter adtr = new SqlDataAdapter("Select * From ServisSatir Where 1=0", bag);
            DataSet dt = new DataSet();
            adtr.Fill(dt, "ServisSatir");
            gridTeklif.DataSource = dt.Tables[0];
            adtr.Dispose();
            bag.Close();
        }
        private void listeleSatir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open(); 
            SqlDataAdapter adtr = new SqlDataAdapter("Select * From ServisSatir Where SERVISID= " + AddTeklifID  + " AND DRM=1", bag);
            DataSet dt = new DataSet();
            adtr.Fill(dt, "ServisSatir");
            gridTeklif.DataSource = dt.Tables[0];
            adtr.Dispose();
            bag.Close();
        }

        string Srvs_Plaka, Srvs_Model, Srvs_Marka, Srvs_Firma, Srvs_Email, Srvs_Telefon,Srvs_FirmaID;
        private void listeleServis()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT * FROM Proje LEFT OUTER JOIN Hesap HSP ON HSP.ID = FIRMAID WHERE Proje.ID=" + AddTeklifID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
              
                textEdit1.Text = dr["ID"].ToString();
                dateTimePicker1.Value = Convert.ToDateTime(dr["TESLIMALINANTARIH"].ToString());
                if (dr["TESLIMTARIHI"].ToString() !="")
                {
                    txtteslimtarihi.Value = Convert.ToDateTime(dr["TESLIMTARIHI"].ToString());
                }
                txtiskontotutar.Text = dr["ISKONTOTUTAR"].ToString();
                comboBoxEdit1.Text = dr["GARANTIDRM"].ToString();
                txtAciklama.Text = dr["SERVISNOTU"].ToString();
                Srvs_FirmaID= dr["FIRMAID"].ToString();
                Srvs_Plaka = dr["PLAKA"].ToString();
                Srvs_Model = dr["MODEL"].ToString();
                Srvs_Marka = dr["MARKA"].ToString();

                Srvs_Firma = dr["HESAP"].ToString();
                Srvs_Email = dr["TELEFON"].ToString();
                Srvs_Telefon = dr["EMAIL"].ToString();
            }
            bag.Close();
        }
        private void AddFrmTeklif_Load(object sender, EventArgs e)
        {
            AddTeklifID = FrmRuhsatProjeIslem.SERVIS_ID;

            if (TeklifIslemi == "Kaydet")
            {
                //listele();
                //txtteklifsekli.Text  = FrmTeklif.listefistipi1;
            }
            else if (TeklifIslemi == "Guncelle")
            {
                listeleServis();
                listeleSatir();
                ServisdurumListesi();
                try
                {
                    toplamlar_hesapla();
                }
                catch (Exception)
                { }
            }
            else
            {
                listeleServis();
                listeleSatir();
                ServisdurumListesi();
                try
                {
                    toplamlar_hesapla();
                }
                catch (Exception)
                { }
                Teklif_Yazdir_Report();
            }
          

        }
     

        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
        private void iSil_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            DialogResult cevap = MessageBox.Show("Servis Kaydını sileceksiniz. Onaylıyor musunuz ?", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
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
            DialogResult cevap = MessageBox.Show("Yazdırma işlemine geçmeden önce Servis Kaydedilecektir. Onaylıyor musunuz ?", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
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
            //if (bag.State == ConnectionState.Closed) bag.Open();
            //string ekle = "insert into Teklif (TEKLIFSEKLI,TEKLIFDURUMU, FIRMA, TELEFON, EMAIL , KONU, HAZIRLAYAN, ODEMESEKLI , TESLIMYERI, TARIH, TESLIMTARIHI, OPSIYON  , ACIKLAMA  , TOPLAMTUTAR  , KDVTUTAR , ISKONTOTUTAR, GENELTOPLAM,USERID,LOGDATE) values (@TEKLIFSEKLI,@TEKLIFDURUMU, @FIRMA, @TELEFON, @EMAIL , @KONU, @HAZIRLAYAN, @ODEMESEKLI , @TESLIMYERI, @TARIH, @TESLIMTARIHI, @OPSIYON  , @ACIKLAMA  , @TOPLAMTUTAR  , @KDVTUTAR , @ISKONTOTUTAR, @GENELTOPLAM,@USERID,@LOGDATE)";
            //SqlCommand komut = new SqlCommand(ekle, bag);
            //komut.Parameters.AddWithValue("@TEKLIFSEKLI",txtteklifsekli.Text );
            //komut.Parameters.AddWithValue("@TEKLIFDURUMU", txtteklifdurumu .Text );
            //komut.Parameters.AddWithValue("@FIRMA", txtfirma.Text);
            //komut.Parameters.AddWithValue("@TELEFON",txttelefon.Text );
            //komut.Parameters.AddWithValue("@EMAIL",txtemail.Text );
            //komut.Parameters.AddWithValue("@KONU", txtkonu.Text );
            //komut.Parameters.AddWithValue("@HAZIRLAYAN", txthazirlayan.Text );
            //komut.Parameters.AddWithValue("@ODEMESEKLI", txtodemesekli.Text );
            //komut.Parameters.AddWithValue("@TESLIMYERI", txtteslimyeri.Text );
            //komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime (txtTeklifTarih.Value.ToShortDateString()));
            //komut.Parameters.AddWithValue("@TESLIMTARIHI", Convert.ToDateTime(txtteslimtarihi.Value.ToShortDateString()));
            //komut.Parameters.AddWithValue("@OPSIYON", Convert.ToDateTime(txtOpsiyontarihi.Value.ToShortDateString()));
            //komut.Parameters.AddWithValue("@ACIKLAMA", txtAciklama.Text );
            //komut.Parameters.AddWithValue("@TOPLAMTUTAR", Convert.ToDecimal  (txttoplamtutar.Text ));
            //komut.Parameters.AddWithValue("@KDVTUTAR",Convert.ToDecimal(txtkdvtutar.Text));
            //komut.Parameters.AddWithValue("@ISKONTOTUTAR", Convert.ToDecimal(txtiskontotutar.Text));
            //komut.Parameters.AddWithValue("@GENELTOPLAM", Convert.ToDecimal(txtgeneltoplam.Text));
            //komut.Parameters.AddWithValue("@USERID",0);
            //komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            //komut.ExecuteNonQuery();
            //bag.Close();
           
        }

       

        private void Teklif_Yazdir_Report()
        {
            FrmRuhsatProjeIslem frm = (FrmRuhsatProjeIslem)Application.OpenForms["FrmRuhsatProjeIslem"];
            frm.RuhsatProjeListele();
            frm.gridControl1.Refresh();

            ServisRapor report = new ServisRapor();

            GridView view = gridTeklif.FocusedView as GridView;
            DataRow dRowBaslik = report.raporDataset1.Baslik.NewBaslikRow();

            dRowBaslik["ID"] = textEdit1.Text;
            dRowBaslik["FIRMA"] = Srvs_Firma;
            dRowBaslik["TELEFON"] = Srvs_Telefon;
            dRowBaslik["EMAIL"] = Srvs_Email;
            dRowBaslik["ACIKLAMA"] = txtAciklama.Text;


            dRowBaslik["HAZIRLAYAN"] = FrmLogin.Kullanıcı_ID;
            dRowBaslik["ODEMESEKLI"] = Srvs_Marka;
            dRowBaslik["TESLIMYERI"] = Srvs_Model;
            dRowBaslik["TARIH"] = dateTimePicker1.Value.ToShortDateString();
            dRowBaslik["TESLIMTARIHI"] = txtteslimtarihi.Value.ToShortDateString();
            dRowBaslik["OPSIYON"] = Srvs_Plaka;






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

            report.Name = "Servis - " + textEdit1.Text;
            PdfExportOptions pdfOptions = report.ExportOptions.Pdf;
            report.ShowPreview();
            this.Dispose();

        }
        private void Record_Kaydet()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", 1);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(Srvs_FirmaID));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", AddTeklifID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(txtgeneltoplam .Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "Servis ID:" + textEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }

        private void Record_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Record SET TARIH=@TARIH,BORC=@BORC,ALACAK=@ALACAK,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE WHERE VERITIPI=1 AND DRM=1 AND KAYITID=" + AddTeklifID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(txtgeneltoplam.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "Servis ID:" + textEdit1.Text + "";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }



        private void Teklif_Guncelle()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE  Proje SET TESLIMTARIHI=@TESLIMTARIHI,GARANTIDRM=@GARANTIDRM,SERVISNOTU=@SERVISNOTU,FIYAT=@FIYAT,TOPLAMTUTAR=@TOPLAMTUTAR,KDVTUTAR=@KDVTUTAR,ISKONTOTUTAR=@ISKONTOTUTAR,GENELTOPLAM=@GENELTOPLAM,USERID=@USERID,LOGDATE=@LOGDATE WHERE DRM=1 AND ID=" + textEdit1.Text + "";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@TESLIMTARIHI", Convert.ToDateTime(txtteslimtarihi.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@GARANTIDRM", comboBoxEdit1.Text);
            komut.Parameters.AddWithValue("@SERVISNOTU", txtAciklama.Text);
            if (txtgeneltoplam.Text !="")
            {
                komut.Parameters.AddWithValue("@FIYAT", Convert.ToDecimal (txtgeneltoplam.Text));
            }
            else
            {
                komut.Parameters.AddWithValue("@FIYAT", 0);
            }
            komut.Parameters.AddWithValue("@TOPLAMTUTAR", Convert.ToDecimal(txttoplamtutar.Text));
            komut.Parameters.AddWithValue("@KDVTUTAR", Convert.ToDecimal(txtkdvtutar.Text));
            komut.Parameters.AddWithValue("@ISKONTOTUTAR", Convert.ToDecimal(txtiskontotutar.Text));
            komut.Parameters.AddWithValue("@GENELTOPLAM", Convert.ToDecimal(txtgeneltoplam.Text));

            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

            Teklif_Guncelle_Satir();
            Teklif_Satir_Kaydet();
        }

        private void Teklif_Guncelle_Satir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE ServisSatir SET DRM=0 WHERE SERVISID = " + AddTeklifID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.ExecuteNonQuery();
            bag.Close();
        }

        public void ServisdurumListesi()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlDataAdapter adtr = new SqlDataAdapter("Select * From ServisDurum Where SERVISID= " + AddTeklifID + " AND DRM=1", bag);
            DataSet dt = new DataSet();
            adtr.Fill(dt, "ServisDurum");
            gridControl4.DataSource = dt.Tables[0];
            adtr.Dispose();
            bag.Close();
        }

        private void Teklif_Delete()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "Delete ServisSatir WHERE SERVISID = " + AddTeklifID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.ExecuteNonQuery();
            bag.Close();
        }

        string ts_cinsi, ts_aciklama, ts_birim, ts_dovizturu, ts_type;
        decimal ts_miktar, ts_fiyat, ts_tutar;
        int ts_servistnmid;
        private void Teklif_Satir_Kaydet()
        {
          

                for (int i = 0; i < gridView1.RowCount -1 ; i++)
            {
                if (gridView1.GetRowCellValue(i, "SERVISTANIMID").ToString()!="")
                {
                    ts_cinsi = gridView1.GetRowCellValue(i, "CINSI").ToString();
                    ts_aciklama = gridView1.GetRowCellValue(i, "ACIKLAMA").ToString();
                    ts_birim = gridView1.GetRowCellValue(i, "BIRIM").ToString();
                    ts_dovizturu = gridView1.GetRowCellValue(i, "DOVIZTURU").ToString();
                    try { ts_miktar = Convert.ToDecimal(gridView1.GetRowCellValue(i, "MIKTAR").ToString()); } catch (Exception) { ts_miktar = 0; }
                    try { ts_fiyat = Convert.ToDecimal(gridView1.GetRowCellValue(i, "FIYAT").ToString()); } catch (Exception) { ts_fiyat = 0; }
                    try { ts_tutar = Convert.ToDecimal(gridView1.GetRowCellValue(i, "TUTAR").ToString()); } catch (Exception) { ts_tutar = 0; }
                    try { ts_servistnmid = Convert.ToInt32(gridView1.GetRowCellValue(i, "SERVISTANIMID").ToString()); } catch (Exception) { ts_servistnmid = 0; }
                    ts_type = gridView1.GetRowCellValue(i, "TYPE").ToString(); 


                    if (bag.State == ConnectionState.Closed) bag.Open();
                    string ekle = "insert into ServisSatir (SERVISID,SERVISTANIMID,TYPE ,CINSI      ,ACIKLAMA      ,BIRIM      ,MIKTAR      ,DOVIZTURU ,FIYAT,TUTAR,DRM) values (@SERVISID,@SERVISTANIMID,@TYPE ,@CINSI      ,@ACIKLAMA      ,@BIRIM      ,@MIKTAR      ,@DOVIZTURU ,@FIYAT,@TUTAR,@DRM)";
                    SqlCommand komut = new SqlCommand(ekle, bag);
                    if (TeklifIslemi == "Kaydet")
                    {
                        komut.Parameters.AddWithValue("@SERVISID", AddTeklifID);
                    }
                    else if (TeklifIslemi == "Guncelle")
                    {
                        komut.Parameters.AddWithValue("@SERVISID", AddTeklifID);
                    }
                    komut.Parameters.AddWithValue("@SERVISTANIMID", ts_servistnmid);
                    komut.Parameters.AddWithValue("@TYPE", ts_type);

                    komut.Parameters.AddWithValue("@CINSI", ts_cinsi);
                    komut.Parameters.AddWithValue("@ACIKLAMA", ts_aciklama);
                    komut.Parameters.AddWithValue("@BIRIM", ts_birim);
                    komut.Parameters.AddWithValue("@MIKTAR", ts_miktar);
                    komut.Parameters.AddWithValue("@DOVIZTURU", ts_dovizturu);
                    komut.Parameters.AddWithValue("@FIYAT", ts_fiyat);
                    komut.Parameters.AddWithValue("@TUTAR", ts_tutar);
                    komut.Parameters.AddWithValue("@DRM", 1);
                    komut.ExecuteNonQuery();
                    bag.Close();
                }

             
            }
        }

        private void ribbonControl_Click(object sender, EventArgs e)
        {

        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            try
            {
                Teklif_Guncelle();
               
                if (bag.State == ConnectionState.Closed) bag.Open();
                kmt.Connection = bag;
                kmt.CommandText = "SELECT ID FROM Record WHERE KAYITID=" + AddTeklifID + "";
                kmt.ExecuteNonQuery();
                SqlDataReader dr = kmt.ExecuteReader();
                string RecordCheck = "YOK";
                if (dr.Read())
                {
                    RecordCheck = dr["ID"].ToString();
                }
                bag.Close();

                if (RecordCheck=="YOK")
                {
                    Record_Kaydet();
                }
                else
                {
                    Record_Guncelle();
                }

              
                FrmRuhsatProjeIslem  frm = (FrmRuhsatProjeIslem)Application.OpenForms["FrmRuhsatProjeIslem"];
                frm.RuhsatProjeListele();
                frm.gridControl1.Refresh();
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

        private void repositoryItemButtonEdit1_ButtonClick(object sender, DevExpress.XtraEditors.Controls.ButtonPressedEventArgs e)
        {
            FrmServisTnmListe frmstokliste = new FrmServisTnmListe();
            frmstokliste.ShowDialog();


            if (FrmServisTnmListe.kapat == "1")
            {
                if (FrmServisTnmListe.isyc == 0)
                {
                    GridView view = gridTeklif.FocusedView as GridView;
                    if (view.IsNewItemRow(view.FocusedRowHandle) && view.GetRow(view.FocusedRowHandle) == null)
                    {
                        try
                        {
                            view.AddNewRow();
                            view.SetFocusedRowCellValue(gridColumn1, FrmServisTnmListe.FrmStokListeLogicalref.ToString());
                            view.SetFocusedRowCellValue(gridColumn2, FrmServisTnmListe.FrmStokListecinsi.ToString());
                            view.SetFocusedRowCellValue(gridColumn5, FrmServisTnmListe.FrmStokListeFiyat);
                            view.SetFocusedRowCellValue(gridColumn7, FrmServisTnmListe.FrmStokListeTYPE);
                            

                            //view.AddNewRow();
                            //view.SetFocusedRowCellValue(gridColumn1, FrmServisTnmListe.FrmStokListecode.ToString());
                            //view.SetFocusedRowCellValue(gridColumn2, FrmServisTnmListe.FrmStokListecinsi.ToString());
                            //view.SetFocusedRowCellValue(gridColumn3, FrmServisTnmListe.FrmStokListebirim.ToString());
                            //view.SetFocusedRowCellValue(gridColumn7, FrmServisTnmListe.FrmStokListekdv.ToString());
                            //view.SetFocusedRowCellValue(gridColumn55, FrmServisTnmListe.FrmStokListeLogicalref.ToString());
                            //view.SetFocusedRowCellValue(gridColumn5, FrmServisTnmListe.FrmStokListeFiyat);
                            //FrmTeslimTarihiSec.FrmStokBirimCarpan = "1";
                        }
                        catch (Exception) { }
                    }
                    else
                    {
                        try
                        {
                            view.SetFocusedRowCellValue(gridColumn1, FrmServisTnmListe.FrmStokListeLogicalref.ToString());
                            view.SetFocusedRowCellValue(gridColumn2, FrmServisTnmListe.FrmStokListecinsi.ToString());
                            view.SetFocusedRowCellValue(gridColumn5, FrmServisTnmListe.FrmStokListeFiyat);
                            view.SetFocusedRowCellValue(gridColumn7, FrmServisTnmListe.FrmStokListeTYPE);
                        }
                        catch (Exception) { }
                    }
                }
                else
                {
                    GridView view = gridTeklif.FocusedView as GridView;
                    if (view.IsNewItemRow(view.FocusedRowHandle) && view.GetRow(view.FocusedRowHandle) == null)
                    {
                        try
                        {

                            for (int i = 0; i < FrmServisTnmListe.isyc; i++)
                            {
                                view.AddNewRow();
                                view.SetFocusedRowCellValue(gridColumn1, FrmServisTnmListe.StkRef[i].ToString());
                                view.SetFocusedRowCellValue(gridColumn2, FrmServisTnmListe.StkCinsi[i].ToString());
                                view.SetFocusedRowCellValue(gridColumn5, FrmServisTnmListe.StkListeFiyat[i]);
                                view.SetFocusedRowCellValue(gridColumn7, FrmServisTnmListe.StkCode[i]);
                            }

                        }
                        catch (Exception) { }
                    }
                    else
                    {
                        try
                        {
                            for (int i = 0; i < FrmServisTnmListe.isyc; i++)
                            {
                                view.SetFocusedRowCellValue(gridColumn1, FrmServisTnmListe.StkRef[i].ToString());
                                view.SetFocusedRowCellValue(gridColumn2, FrmServisTnmListe.StkCinsi[i].ToString());
                                view.SetFocusedRowCellValue(gridColumn5, FrmServisTnmListe.StkListeFiyat[i]);
                                view.SetFocusedRowCellValue(gridColumn7, FrmServisTnmListe.StkCode[i]);
                                view.AddNewRow();
                            }
                        }
                        catch (Exception) { }
                    }
                }

            }
            SendKeys.Send("{Down}");
            SendKeys.Send("{Up}");
        }

        private void simpleButton17_Click(object sender, EventArgs e)
        {
            AddSozlesmeDIsler.SOZ_D_ISLER_ISLEM = "Kaydet";
            AddSozlesmeDIsler.SOZ_D_ISLER_SANTIYE_ID = AddTeklifID;
            f_Sozd = new AddSozlesmeDIsler();
            f_Sozd.ShowDialog();

            FrmRuhsatProjeIslem frm = (FrmRuhsatProjeIslem)Application.OpenForms["FrmRuhsatProjeIslem"];
            frm.RuhsatProjeListele();
            frm.gridControl1.Refresh();
        }

        private void simpleButton7_Click(object sender, EventArgs e)
        {
            if (gridView4.GetRowCellValue(gridView4.FocusedRowHandle, "DURUM").ToString()=="SERVİSE KABUL EDİLDİ")
            {
                MessageBox.Show("İlk servis kabul durumunda değişiklik yapılamaz.");
            }
            else
            {
                AddSozlesmeDIsler.SOZ_D_ISLER_ISLEM = "Guncelle";
                AddSozlesmeDIsler.SOZ_D_ISLER_SANTIYE_ID = AddTeklifID;
                AddSozlesmeDIsler.SOZ_D_ISLER_ID = gridView4.GetRowCellValue(gridView4.FocusedRowHandle, "ID").ToString();
                f_Sozd = new AddSozlesmeDIsler();
                f_Sozd.ShowDialog();

                FrmRuhsatProjeIslem frm = (FrmRuhsatProjeIslem)Application.OpenForms["FrmRuhsatProjeIslem"];
                frm.RuhsatProjeListele();
                frm.gridControl1.Refresh();
            }
                    
            
        }

        private void simpleButton16_Click(object sender, EventArgs e)
        {
            if (gridView4.GetRowCellValue(gridView4.FocusedRowHandle, "DURUM").ToString() == "SERVİSE KABUL EDİLDİ")
            {
                MessageBox.Show("İlk servis kabul durumunda değişiklik yapılamaz.");
            }
            else
            {
                DialogResult cevap;
                cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (cevap == DialogResult.Yes)
                {
                    bag.Open();
                    SqlCommand cmd = new SqlCommand("Update ServisDurum Set DRM=0  WHERE ID='" + gridView4.GetRowCellValue(gridView4.FocusedRowHandle, "ID") + "'", bag);
                    cmd.ExecuteNonQuery();
                    bag.Close();
                    ServisdurumListesi();
                    gridControl4.Refresh();

                    if (bag.State == ConnectionState.Closed) bag.Open();
                    string ekle = "UPDATE  Proje SET DURUM=(SELECT TOP 1 DURUM FROM ServisDurum WHERE DRM=1 AND SERVISID=" + AddTeklifID + " ORDER BY ID DESC) WHERE  ID=" + AddTeklifID + "";
                    SqlCommand komut = new SqlCommand(ekle, bag);
                    komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                    komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                    komut.ExecuteNonQuery();
                    bag.Close();

                    FrmRuhsatProjeIslem frm = (FrmRuhsatProjeIslem)Application.OpenForms["FrmRuhsatProjeIslem"];
                    frm.RuhsatProjeListele();
                    frm.gridControl1.Refresh();
                }
            }
                
        }

        private void repositoryItemButtonEdit2_ButtonClick(object sender, DevExpress.XtraEditors.Controls.ButtonPressedEventArgs e)
        {
            try
            {
                gridView1.DeleteRow(gridView1.FocusedRowHandle);
            }
            catch (Exception)
            {

            }
        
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