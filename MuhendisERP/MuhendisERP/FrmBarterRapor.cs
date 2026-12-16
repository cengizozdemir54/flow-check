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
    public partial class FrmBarterRapor : DevExpress.XtraEditors.XtraForm
    {
        public FrmBarterRapor()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string BARTER_HAREKET_ID;

        public void Barter_Listele()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Record.ID,TARIH,HESAPID, -(1 * (BORC) - (ALACAK)) AS TUTAR,Record.ACIKLAMA,VT.TANIM_TIP ,HP.HESAP  FROM Record LEFT OUTER JOIN Hesap HP ON HP.ID = Record.HESAPID AND HP.ACCOUNTTYPE IN (1) LEFT OUTER JOIN Veri_Tip VT ON VT.TIP = Record .VERITIPI   where  Record.DRM=1 and Record.KAYITID='" + BARTER_HAREKET_ID + "'  AND VT.TIP =5 ORDER BY Record.TARIH,Record.ID  ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Record");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void FrmBarterRapor_Load(object sender, EventArgs e)
        {
            Barter_Listele();
        }
    }
}