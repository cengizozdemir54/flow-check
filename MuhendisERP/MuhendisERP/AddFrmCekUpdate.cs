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
    public partial class AddFrmCekUpdate : DevExpress.XtraEditors.XtraForm
    {
        public AddFrmCekUpdate()
        {
            InitializeComponent();
        }

        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();

        int FIS_ID;
        FrmCariHesap f_Cari = null;
        FrmCekUpdateCari f_cek_up = null;
        string veritip;
        public static string Cek_U_hareket_TIP;
        public static string Cek_U_ID;
        public static string Cek_U_Cari_ID;
        public static string Cek_U_Cari_TYPE;

        private void CekBilgileriniGetir()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            kmt.Connection = bag;
            kmt.CommandText = "SELECT Cek_Senet.ID,ISLEMTARIHI,FIRMAID,TUTAR,Cek_Senet.HESAPNO,Cek_Senet.BANKASUBE,Cek_Senet.BANKAADI,Cek_Senet.CEKNO,Cek_Senet.ACIKLAMA,HP.HESAP,DURUMU,VADETARIHI  FROM Cek_Senet LEFT OUTER JOIN Hesap HP ON HP.ID = Cek_Senet.FIRMAID AND HP.ACCOUNTTYPE IN (1,2,3)  where  Cek_Senet.DRM=1 AND VERITIP IN (13,14) and Cek_Senet.ID=" + Cek_U_ID + "";
            kmt.ExecuteNonQuery();
            SqlDataReader dr = kmt.ExecuteReader();
            if (dr.Read())
            {
                textEdit6 .Text  = dr["HESAP"].ToString();
                labelControl15 .Text = dr["FIRMAID"].ToString();

                dateTimePicker1.Value = Convert.ToDateTime(dr["ISLEMTARIHI"].ToString());
                dateTimePicker2.Value = Convert.ToDateTime(dr["VADETARIHI"].ToString());
                textEdit1.Text = dr["TUTAR"].ToString();
                textEdit3.Text = dr["CEKNO"].ToString();
                textEdit2.Text = dr["BANKAADI"].ToString();
                textEdit4.Text = dr["BANKASUBE"].ToString();
                textEdit5.Text = dr["HESAPNO"].ToString();
                memoEdit1.Text = dr["ACIKLAMA"].ToString();
            }
            bag.Close();
        }


        private void AddFrmCekUpdate_Load(object sender, EventArgs e)
        {
            CekBilgileriniGetir();
            if (Cek_U_hareket_TIP== "Alınan Çek/Senet")
            {
                simpleButton5.Enabled = false;
                veritip = "13";
            }
            else
            {
                veritip = "14";
                simpleButton3.Enabled = false;
                simpleButton4.Enabled = false;
                simpleButton6.Enabled = false;
            }
        }
        private void simpleButton2_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void IADE_1()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Cek_Senet SET ISLEMTARIHI=@ISLEMTARIHI,VADETARIHI=@VADETARIHI,TUTAR=@TUTAR,CEKNO=@CEKNO,BANKAADI=@BANKAADI,DURUMU=@DURUMU,BANKASUBE=@BANKASUBE,HESAPNO=@HESAPNO,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + Cek_U_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@ISLEMTARIHI", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@VADETARIHI", Convert.ToDateTime(dateTimePicker2.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@TUTAR", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@CEKNO", textEdit3.Text);
            komut.Parameters.AddWithValue("@BANKAADI", textEdit2.Text);
            komut.Parameters.AddWithValue("@BANKASUBE", textEdit4.Text);
            komut.Parameters.AddWithValue("@HESAPNO", textEdit5.Text);
            string RecordAciklama;
            RecordAciklama = "ÇEK İADE";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DURUMU", "İADE");
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            FIS_ID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();
        }
        private void IADE_2()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", veritip);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", Cek_U_ID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "ÇEK İADE";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

        }

        private void ODEME_YAP_1()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Cek_Senet SET ISLEMTARIHI=@ISLEMTARIHI,VADETARIHI=@VADETARIHI,TUTAR=@TUTAR,CEKNO=@CEKNO,BANKAADI=@BANKAADI,DURUMU=@DURUMU,BANKASUBE=@BANKASUBE,HESAPNO=@HESAPNO,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + Cek_U_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@ISLEMTARIHI", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@VADETARIHI", Convert.ToDateTime(dateTimePicker2.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@TUTAR", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@CEKNO", textEdit3.Text);
            komut.Parameters.AddWithValue("@BANKAADI", textEdit2.Text);
            komut.Parameters.AddWithValue("@BANKASUBE", textEdit4.Text);
            komut.Parameters.AddWithValue("@HESAPNO", textEdit5.Text);
            string RecordAciklama;
            RecordAciklama = "ÇEK ÖDENDİ";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DURUMU", "ÖDENDİ");
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            FIS_ID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();
        }
        private void ODEME_YAP_2()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", veritip);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15_2.Text));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", Cek_U_ID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@ALACAK", 0);
            string RecordAciklama;
            RecordAciklama = "ÇEK ÖDENDİ";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

        }

        private void TAHSILAT_1()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Cek_Senet SET ISLEMTARIHI=@ISLEMTARIHI,VADETARIHI=@VADETARIHI,TUTAR=@TUTAR,CEKNO=@CEKNO,BANKAADI=@BANKAADI,DURUMU=@DURUMU,BANKASUBE=@BANKASUBE,HESAPNO=@HESAPNO,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + Cek_U_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@ISLEMTARIHI", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@VADETARIHI", Convert.ToDateTime(dateTimePicker2.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@TUTAR", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@CEKNO", textEdit3.Text);
            komut.Parameters.AddWithValue("@BANKAADI", textEdit2.Text);
            komut.Parameters.AddWithValue("@BANKASUBE", textEdit4.Text);
            komut.Parameters.AddWithValue("@HESAPNO", textEdit5.Text);
            string RecordAciklama;
            RecordAciklama = "ÇEK TAHSİLAT";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DURUMU", "TAHSİL EDİLDİ");
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            FIS_ID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();
        }
        private void TAHSILAT_2()

        {
            //if (bag.State == ConnectionState.Closed) bag.Open();
            //string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            //SqlCommand komut = new SqlCommand(ekle, bag);
            //komut.Parameters.AddWithValue("@VERITIPI", veritip);
            //komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15.Text));
            //komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            //komut.Parameters.AddWithValue("@KAYITID", Cek_U_ID);
            //komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            //komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit1.Text));

            //komut.Parameters.AddWithValue("@ALACAK", 0);
            //string RecordAciklama;
            //RecordAciklama = "ÇEK TAHSİLAT";
            //komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            //komut.Parameters.AddWithValue("@DRM", 1);
            //komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            //komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            //komut.ExecuteNonQuery();
            //bag.Close();


            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@VERITIPI", veritip);
            komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15_2.Text));
            komut.Parameters.AddWithValue("@HESAPIDTO", 0);
            komut.Parameters.AddWithValue("@KAYITID", FIS_ID);
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@BORC", 0);
            komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit1.Text));
            string RecordAciklama;
            RecordAciklama = "ÇEK TAHSİLAT";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DRM", 1);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();

        }

        private void CIRO_1()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "UPDATE Cek_Senet SET ISLEMTARIHI=@ISLEMTARIHI,VADETARIHI=@VADETARIHI,TUTAR=@TUTAR,CEKNO=@CEKNO,BANKAADI=@BANKAADI,DURUMU=@DURUMU,BANKASUBE=@BANKASUBE,HESAPNO=@HESAPNO,ACIKLAMA=@ACIKLAMA,USERID=@USERID,LOGDATE=@LOGDATE   WHERE ID=" + Cek_U_ID + " ";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@ISLEMTARIHI", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@VADETARIHI", Convert.ToDateTime(dateTimePicker2.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@TUTAR", Convert.ToDecimal(textEdit1.Text));
            komut.Parameters.AddWithValue("@CEKNO", textEdit3.Text);
            komut.Parameters.AddWithValue("@BANKAADI", textEdit2.Text);
            komut.Parameters.AddWithValue("@BANKASUBE", textEdit4.Text);
            komut.Parameters.AddWithValue("@HESAPNO", textEdit5.Text);
            string RecordAciklama;
            RecordAciklama = "ÇEK CİRO";
            komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
            komut.Parameters.AddWithValue("@DURUMU", "CİROLU");
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            FIS_ID = Convert.ToInt32(komut.ExecuteScalar());
            bag.Close();
        }
        private void CIRO_2()

        {
            if (Cek_U_Cari_TYPE == "1")
            {
               
                if (bag.State == ConnectionState.Closed) bag.Open();
               string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                SqlCommand komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", veritip);
                komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15_2.Text));
                komut.Parameters.AddWithValue("@HESAPIDTO", Convert.ToInt32(labelControl15.Text));
                komut.Parameters.AddWithValue("@KAYITID", Cek_U_ID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC", Convert.ToDecimal(textEdit1.Text));
                komut.Parameters.AddWithValue("@ALACAK", 0);
                string RecordAciklama = "ÇEK CİRO";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();
            }
            else
            {

                if (bag.State == ConnectionState.Closed) bag.Open();
                string ekle = "insert into Record (VERITIPI,HESAPID,HESAPIDTO,KAYITID,TARIH,BORC,ALACAK,ACIKLAMA,DRM,USERID,LOGDATE) values (@VERITIPI,@HESAPID,@HESAPIDTO,@KAYITID,@TARIH,@BORC,@ALACAK,@ACIKLAMA,@DRM,@USERID,@LOGDATE)";
                SqlCommand komut = new SqlCommand(ekle, bag);
                komut.Parameters.AddWithValue("@VERITIPI", veritip);
                komut.Parameters.AddWithValue("@HESAPID", Convert.ToInt32(labelControl15_2.Text));
                komut.Parameters.AddWithValue("@HESAPIDTO", Convert.ToInt32(labelControl15.Text));
                komut.Parameters.AddWithValue("@KAYITID", FIS_ID);
                komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
                komut.Parameters.AddWithValue("@BORC",0 );
                komut.Parameters.AddWithValue("@ALACAK", Convert.ToDecimal(textEdit1.Text));
                string RecordAciklama;
                RecordAciklama = "ÇEK CİRO";
                komut.Parameters.AddWithValue("@ACIKLAMA", RecordAciklama);
                komut.Parameters.AddWithValue("@DRM", 1);
                komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
                komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
                komut.ExecuteNonQuery();
                bag.Close();
            }




        }


        private void simpleButton3_Click(object sender, EventArgs e)
        {
            IADE_1();
            IADE_2();
            this.Close();
        }
        private void simpleButton4_Click(object sender, EventArgs e)
        {
            FrmCekUpdateCari.CU2_Grup = "KASABANKA";
            f_cek_up = new FrmCekUpdateCari ();
            f_cek_up.ShowDialog();
            labelControl15_2.Text = Cek_U_Cari_ID;
            TAHSILAT_1();
            TAHSILAT_2();
            this.Close();
        }
        private void simpleButton5_Click(object sender, EventArgs e)
        {
            FrmCekUpdateCari.CU2_Grup = "KASABANKA";
           
            f_cek_up = new FrmCekUpdateCari();
            f_cek_up.ShowDialog();
            labelControl15_2.Text = Cek_U_Cari_ID;
            ODEME_YAP_1();
            ODEME_YAP_2();
            this.Close();
        }
        private void simpleButton6_Click(object sender, EventArgs e)
        {
            FrmCekUpdateCari.CU2_Grup = "HEPSİ";
         
            f_cek_up = new FrmCekUpdateCari();
            f_cek_up.ShowDialog();
            labelControl15_2.Text = Cek_U_Cari_ID;
            CIRO_1();
            CIRO_2();
            this.Close();
        }
    }
}