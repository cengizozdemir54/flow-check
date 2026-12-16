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

namespace MuhendisERP
{
    public partial class FrmTahsilatSekli : DevExpress.XtraEditors.XtraForm
    {
        public FrmTahsilatSekli()
        {
            InitializeComponent();
        }
        
       
        public static string TAHSILAT_CARI_ID;
        public static string TAHSILAT_CARI_ADI;
        public static string TAHSILAT_SECILEN_FORM;

        FrmKasaHareket f_kasa_hareket = null;
        FrmBankaHareket f_banka_hareket = null;
        AddFrmCek f_cek_hareket = null;
        AddFrmBarter f_barter_hareket = null;
        FrmSantiyeTahsilatCariListe f_santiye_cari = null;

        private void FrmTahsilatSekli_Load(object sender, EventArgs e)
        {

        }
        private void btnbanka_Click(object sender, EventArgs e)
        {
            FrmSantiyeTahsilatCariListe.CT2_Grup = "BANKA";
            TAHSILAT_SECILEN_FORM = "BANKA";
            f_santiye_cari = new FrmSantiyeTahsilatCariListe();
            f_santiye_cari.ShowDialog();
            this.Close();
        }
        private void btnkasa_Click(object sender, EventArgs e)
        {
            FrmSantiyeTahsilatCariListe.CT2_Grup = "KASA";
            TAHSILAT_SECILEN_FORM = "KASA";
            f_santiye_cari = new FrmSantiyeTahsilatCariListe();
            f_santiye_cari.ShowDialog();
            this.Close();
        }

        private void btnceksenet_Click(object sender, EventArgs e)
        {
            FrmSantiyeTahsilatCariListe.CT2_Grup = "BANKAKASA";
            TAHSILAT_SECILEN_FORM = "ÇEK/SENET";
           // f_santiye_cari = new FrmSantiyeTahsilatCariListe();
           // f_santiye_cari.ShowDialog();
            this.Close();
        }
        private void btnbarter_Click(object sender, EventArgs e)
        {
            FrmSantiyeTahsilatCariListe.CT2_Grup = "CARİ";
            TAHSILAT_SECILEN_FORM = "BARTER";
          //  f_santiye_cari = new FrmSantiyeTahsilatCariListe();
           // f_santiye_cari.ShowDialog();
            this.Close();
        }
     
       
    }
}