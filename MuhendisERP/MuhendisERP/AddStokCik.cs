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
    public partial class AddStokCik : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public AddStokCik()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        public static string Stok_C_Id, Stok_C_Adi;
        private void iExit_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {
            this.Close();
        }
        private void Stok_Kaydet_Old()
        {
            if (bag.State == ConnectionState.Closed) bag.Open();
            string ekle = "insert into Stok_Cik (STOKID,TARIH,STOKADI,MIKTAR,BIRIM,TESLIMEDEN,TESLIMALAN,NOTE,USERID,LOGDATE) values (@STOKID,@TARIH,@STOKADI,@MIKTAR,@BIRIM,@TESLIMEDEN,@TESLIMALAN,@NOTE,@USERID,@LOGDATE)";
            SqlCommand komut = new SqlCommand(ekle, bag);
            komut.Parameters.AddWithValue("@STOKID", Convert.ToInt32(KaydedilenSonID));
            komut.Parameters.AddWithValue("@TARIH", Convert.ToDateTime(dateTimePicker1.Value.ToShortDateString()));
            komut.Parameters.AddWithValue("@STOKADI", gridLookUpEdit1.Text);
            komut.Parameters.AddWithValue("@MIKTAR", Convert.ToDecimal(textEdit2.Text));
            komut.Parameters.AddWithValue("@BIRIM", comboBoxEdit2.Text);
            komut.Parameters.AddWithValue("@TESLIMEDEN", "");
            komut.Parameters.AddWithValue("@TESLIMALAN", "");
            komut.Parameters.AddWithValue("@NOTE", memoEdit1.Text);
            komut.Parameters.AddWithValue("@USERID", FrmLogin.Kullanıcı_ID);
            komut.Parameters.AddWithValue("@LOGDATE", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"));
            komut.ExecuteNonQuery();
            bag.Close();
        }

        //private void StokGetir()
        //{
        //    if (bag.State == ConnectionState.Closed) bag.Open();
        //    kmt.Connection = bag;
        //    kmt.CommandText = "SELECT ID,STOKADI,BIRIM FROM [MuhendisERP].[dbo].[Stok]  WHERE ID=" + Stok_C_Id  +"";
        //    kmt.ExecuteNonQuery();
        //    SqlDataReader dr = kmt.ExecuteReader();
        //    if (dr.Read())
        //    {
        //        textEdit1.Text  = dr["STOKADI"].ToString();
        //        comboBoxEdit1.Text = dr["BIRIM"].ToString();
        //    }
        //    bag.Close();
        //}

        public void Stok_Listesi()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT  ID     ,STOKADI      ,BIRIM  FROM [MuhendisERP].[dbo].[Stok] WHERE DRM=1", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Stok");
            gridLookUpEdit1.Properties.DataSource = dt.Tables[0];
            gridLookUpEdit1.Properties.DisplayMember = "STOKADI";
            bag.Close();
        }
        private void AddStokCik_Load(object sender, EventArgs e)
        {
            //StokGetir();
            Stok_Listesi();
        }

        int KaydedilenSonID;
        private void gridLookUpEdit1_EditValueChanged(object sender, EventArgs e)
        {

            DataRowView dataRow = gridLookUpEdit1.GetSelectedDataRow() as DataRowView;
            if (dataRow != null)
            {
                comboBoxEdit2.Text = dataRow["BIRIM"].ToString();
                KaydedilenSonID = Convert.ToInt32(dataRow["ID"].ToString());
            }
        }

        private void iSave_ItemClick(object sender, DevExpress.XtraBars.ItemClickEventArgs e)
        {

            Stok_Kaydet_Old();
            FrmStok frm = (FrmStok)Application.OpenForms["FrmStok"];
            frm.Stoklistele();
            frm.gridControl1.Refresh();
            this.Close();
        }
    }
}