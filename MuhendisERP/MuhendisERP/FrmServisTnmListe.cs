using DevExpress.XtraEditors;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace MuhendisERP
{
    public partial class FrmServisTnmListe : DevExpress.XtraEditors.XtraForm
    {
        public FrmServisTnmListe()
        {
            InitializeComponent();
        }
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
 

        public static string[] StkRef;
        public static string[] StkCode;
        public static string[] StkCinsi;
        public static string[] StkKdv;
        public static string[] StkBirim;
        public static decimal[] StkListeFiyat;

        public static int isyc;

        public static string FrmStokListecinsi, FrmStokListecode, FrmStokListekdv, FrmStokListebirim, FrmStokListeLogicalref, FrmStokListeDoviz, FrmStokListeTYPE, kapat;

        private void seçilenleriAktarToolStripMenuItem_Click(object sender, EventArgs e)
        {
            kapat = "1";
            gridView1.ActiveFilter.Clear();
            StkRef = new string[gridView1.RowCount];
            StkCode = new string[gridView1.RowCount];
            StkCinsi = new string[gridView1.RowCount];
            StkKdv = new string[gridView1.RowCount];
            StkBirim = new string[gridView1.RowCount];
            StkListeFiyat = new decimal[gridView1.RowCount];
            isyc = 0;

            for (int i = 0; i < gridView1.RowCount; i++)
            {
                if (gridView1.GetRowCellValue(i, gridColumn2).ToString() == "True")
                {
                    StkRef[isyc] = gridView1.GetRowCellValue(i, gridColumn8).ToString();
                    StkCinsi[isyc] = gridView1.GetRowCellValue(i, gridColumn1).ToString();
                    StkCode[isyc] = gridView1.GetRowCellValue(i, gridColumn3).ToString();
                 
                    if (gridView1.GetRowCellValue(i, gridColumn5) != null && gridView1.GetRowCellValue(i, gridColumn5).ToString() != "")
                    {
                        StkListeFiyat[isyc] = Convert.ToDecimal(gridView1.GetRowCellValue(i, gridColumn5));
                    }
                    else
                    {
                        StkListeFiyat[isyc] = 0;
                    }
                    isyc++;
                }
            }
            this.Close();
        }

        private void gridControl1_DoubleClick(object sender, EventArgs e)
        {
            kapat = "1";

            FrmStokListeLogicalref = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, gridColumn8).ToString();
            FrmStokListecinsi = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, gridColumn1).ToString();
            FrmStokListeTYPE = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, gridColumn3).ToString();

            if (gridView1.GetRowCellValue(gridView1.FocusedRowHandle, gridColumn5) != null && gridView1.GetRowCellValue(gridView1.FocusedRowHandle, gridColumn5).ToString() != "")
            {
                FrmStokListeFiyat = Convert.ToDecimal(gridView1.GetRowCellValue(gridView1.FocusedRowHandle, gridColumn5));
            }
            else
            {
                FrmStokListeFiyat = 0;
            }

            this.Close();
        }

        public static decimal FrmStokListeFiyat;
        public void UygulamaProjeListele()
        {
            kapat = "0";
            StkRef = null;
            StkCode = null;
            StkCinsi = null;
            StkKdv = null;
            StkBirim = null;
            StkListeFiyat = null;
            isyc = 0;

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT CAST(0 AS Bit)SEC,ID,TANIM ,'ADET' AS BIRIM,FIYAT,'SERVİS'  as STYPE FROM Servis_Tanim WHERE DRM=1 UNION ALL SELECT CAST(0 AS Bit)SEC,ID,STOKADI AS TANIM,BIRIM,SATISFIYAT AS FIYAT,'STOK' as STYPE FROM Stok WHERE DRM=1", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Servis_Tanim");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();
        }
        private void FrmServisTnmListe_Load(object sender, EventArgs e)
        {
            UygulamaProjeListele();
        }
    }
}