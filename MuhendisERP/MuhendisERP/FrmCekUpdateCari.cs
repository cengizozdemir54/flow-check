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
    public partial class FrmCekUpdateCari : DevExpress.XtraEditors.XtraForm
    {
        public FrmCekUpdateCari()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string CU2_Grup;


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
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE IN (2,3) AND Hesap.DRM=1 AND GRUP <>'Personel'", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        public void Carilistele2()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT ID,ACCOUNTTYPE,HESAP,YETKILI,GRUP,TELEFON,FAX,CEPTELEFONU,EMAIL,WEBADRESI,VERGIADRESI,VERGINUMARASI,ADRES,ACIKLAMA,B_SUBE,B_HESAPNO,B_SUBENO,B_IBAN,DRM,USERID,LOGDATE,RR.BORC,RR.ALACAK,ISNULL(RR.BAKIYETOPLAM,0) AS BAKIYE FROM Hesap  LEFT OUTER JOIN HesapToplamBakiye RR ON  RR.HESAPID= Hesap.ID WHERE  ACCOUNTTYPE IN (1,2,3) AND Hesap.DRM=1 AND GRUP <>'Personel'", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Hesap");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }


        private void FrmCekUpdateCari_Load(object sender, EventArgs e)
        {
            if (CU2_Grup == "CARİ")  Carilistele();  
            if (CU2_Grup == "KASABANKA") Bankalistele();
            if (CU2_Grup == "HEPSİ") Carilistele2();
        }
        private void gridControl1_DoubleClick(object sender, EventArgs e)
        {
            AddFrmCekUpdate.Cek_U_Cari_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString ();
            AddFrmCekUpdate.Cek_U_Cari_TYPE  = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ACCOUNTTYPE").ToString();
            FrmBarter.Barter_Cari_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            this.Close();
        }
    }
}