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
    public partial class FrmSantiyeTahsilatCariListe : DevExpress.XtraEditors.XtraForm
    {
        public FrmSantiyeTahsilatCariListe()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string CT2_Grup;
      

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
        public void Bankalistele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE IN (2) AND Hesap.DRM=1 AND GRUP <>'Personel'", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void Kasalistele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE IN (3) AND Hesap.DRM=1 AND GRUP <>'Personel'", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void BankaKasalistele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE IN (2,3) AND Hesap.DRM=1 AND GRUP <>'Personel'", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void FrmSantiyeTahsilatCariListe_Load(object sender, EventArgs e)
        {
            if (CT2_Grup == "CARİ") Carilistele();
            if (CT2_Grup == "BANKA") Bankalistele();
            if (CT2_Grup == "KASA") Kasalistele();
            if (CT2_Grup == "BANKAKASA") Kasalistele();
        }

        private void gridControl1_DoubleClick(object sender, EventArgs e)
        {
            FrmTahsilatSekli.TAHSILAT_CARI_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            FrmTahsilatSekli.TAHSILAT_CARI_ADI = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "HESAP").ToString();
            this.Close();
        }
    }
}