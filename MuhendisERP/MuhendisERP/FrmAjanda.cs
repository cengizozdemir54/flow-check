using DevExpress.XtraBars;
using DevExpress.XtraScheduler;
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
    public partial class FrmAjanda : DevExpress.XtraBars.Ribbon.RibbonForm
    {
        public FrmAjanda()
        {
            InitializeComponent();
        }
       
        SqlConnection bag = new SqlConnection(@"Data Source=" + AnaMenu.Baglanti.ini_servername + ";Initial Catalog=" + AnaMenu.Baglanti.ini_databasename + "; User Id=" + AnaMenu.Baglanti.ini_username + "; password=" + AnaMenu.Baglanti.ini_password + ";Connect Timeout=10000; pooling='True'; Max Pool Size=10000");
        private SqlCommand kmt = new SqlCommand();
        private SqlDataAdapter adtr = new SqlDataAdapter();
        private DataSet dtst = new DataSet();
        AddFrmRuhsatProje f_AddRuhsatProje = null;
        AddFrmRuhsatProjeAjanda f_AddRuhsatProjeAjanda = null;


        public void ServisListele()
        {
          

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Proje.ID,PROJETIP,FIRMAID,HP.HESAP,PLAKA,TESLIMALINANTARIH,MARKA,MODEL,DURUM,Proje.ACIKLAMA,Proje.DRM  FROM Proje LEFT OUTER JOIN Hesap HP ON HP.ID = Proje.FIRMAID AND HP.ACCOUNTTYPE =1  where PROJETIP=1 AND Proje.DRM=1  ORDER BY ID  DESC", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Proje");
            gridControl1.DataSource = dt.Tables[0];
            bag.Close();

        }

        public void ServisListele_R()
        {

            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Proje_R.ID,PROJETIP,FIRMAID,HP.HESAP,PLAKA,HATIRLATMATARIHI,MARKA,MODEL,DURUM,Proje_R.ACIKLAMA,Proje_R.DRM  FROM Proje_R LEFT OUTER JOIN Hesap HP ON HP.ID = Proje_R.FIRMAID AND HP.ACCOUNTTYPE =1  where PROJETIP=10 AND Proje_R.DRM=1  ORDER BY ID  DESC", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Proje_R");
            gridControl2.DataSource = dt.Tables[0];
            bag.Close();
      
        }


        public void ServisListele_R_Single()
        {


            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Proje_R.ID,PROJETIP,FIRMAID,HP.HESAP,PLAKA,HATIRLATMATARIHI,MARKA,MODEL,DURUM,Proje_R.ACIKLAMA,Proje_R.DRM  FROM Proje_R LEFT OUTER JOIN Hesap HP ON HP.ID = Proje_R.FIRMAID AND HP.ACCOUNTTYPE =1  where PROJETIP=10 AND Proje_R.DRM=1 AND SERVISID="+ gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID") + " ORDER BY ID  DESC", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Proje_R");

            gridControl2.DataSource = dt.Tables[0];
            bag.Close();

        }

        public void ServisListele_SCHR()
        {


            if (bag.State == ConnectionState.Closed) bag.Open();
            SqlCommand cmd = new SqlCommand("SELECT Proje.ID,PROJETIP,FIRMAID,HP.HESAP,PLAKA,TESLIMALINANTARIH,MARKA,MODEL,DURUM,Proje.ACIKLAMA,Proje.DRM,'True' AS TYPE,1 AS TYPE2    FROM Proje LEFT OUTER JOIN Hesap HP ON HP.ID = Proje.FIRMAID AND HP.ACCOUNTTYPE =1  UNION ALL SELECT Proje_R.ID,PROJETIP,FIRMAID,HP.HESAP,PLAKA,HATIRLATMATARIHI,MARKA,MODEL,DURUM,Proje_R.ACIKLAMA,Proje_R.DRM,'True' AS TYPE,1 AS TYPE2    FROM Proje_R LEFT OUTER JOIN Hesap HP ON HP.ID = Proje_R.FIRMAID AND HP.ACCOUNTTYPE =1  where PROJETIP IN (1,10) AND Proje_R.DRM=1   ", bag);
            SqlDataAdapter adp = new SqlDataAdapter(cmd);
            DataSet dt = new DataSet();
            adp.Fill(dt, "Proje");
            schedulerDataStorage1.Appointments.Mappings.AppointmentId = "ID";
            schedulerDataStorage1.Appointments.Mappings.Description = "ACIKLAMA";
            schedulerDataStorage1.Appointments.Mappings.Subject = "HESAP";
            schedulerDataStorage1.Appointments.Mappings.Location = "PLAKA";
            schedulerDataStorage1.Appointments.Mappings.Start = "TESLIMALINANTARIH";
            schedulerDataStorage1.Appointments.Mappings.End = "TESLIMALINANTARIH";
            schedulerDataStorage1.Appointments.Mappings.Status = "DURUM";
            schedulerDataStorage1.Appointments.Mappings.Label = "TYPE2";
            schedulerDataStorage1.Appointments.Mappings.AllDay = "TYPE";
            //schedulerDataStorage1.Appointments.Mappings.TimeZoneId = "TYPE2";

            schedulerDataStorage1.Appointments.DataSource = dt.Tables[0];
         
            bag.Close();

        }

        private void FrmAjanda_Load(object sender, EventArgs e)
        {
            schedulerControl1.ActiveViewType = SchedulerViewType.Month;
            // schedulerControl1.Start = System.DateTime.Now;
           
        }

        private void barButtonItem1_ItemClick(object sender, ItemClickEventArgs e)
        {
            ServisListele();
            ServisListele_R();
            ServisListele_SCHR();
        }

        private void barButtonItem2_ItemClick(object sender, ItemClickEventArgs e)
        {
            AddFrmRuhsatProjeAjanda.RuhsatProje_ID = gridView1.GetRowCellValue(gridView1.FocusedRowHandle, "ID").ToString();
            f_AddRuhsatProjeAjanda = new AddFrmRuhsatProjeAjanda();
            f_AddRuhsatProjeAjanda.ShowDialog();
            ServisListele_R();
            ServisListele_SCHR();
        }

        private void gridControl1_DoubleClick(object sender, EventArgs e)
        {
            try
            {
                ServisListele_R_Single();
            }
            catch (Exception)
            {
            }
        }

        private void simpleButton7_Click(object sender, EventArgs e)
        {
            ServisListele_R();
        }

        private void simpleButton16_Click(object sender, EventArgs e)
        {
            
                DialogResult cevap;
                cevap = MessageBox.Show("Kaydı Silmek İstediğinizden Emin misiniz", "Uyarı", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (cevap == DialogResult.Yes)
                {
                    bag.Open();
                    SqlCommand cmd = new SqlCommand("Update Proje_R Set DRM=0  WHERE ID='" + gridView2.GetRowCellValue(gridView2.FocusedRowHandle, "ID") + "'", bag);
                    cmd.ExecuteNonQuery();
                    bag.Close();
                    ServisListele_R();
                    gridControl2.Refresh();

                }
        }
    }
}