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
    public partial class FrmMuhasebe : DevExpress.XtraEditors.XtraForm
    {
        FrmCariHesap f_carihesap = null;
        FrmCek f_cek= null;
        FrmBarter f_barter= null;
        FrmBanka f_banka = null;
        FrmKasa f_kasa=null;
        FrmFatura f_fatura = null;
        public FrmMuhasebe()
        {
            InitializeComponent();
        }

        private void btncari_Click(object sender, EventArgs e)
        {
            FrmCariHesap.Cari_Grup_SEC = "CARİ";
            f_carihesap = new FrmCariHesap();
            f_carihesap.ShowDialog();
        }

        private void btnceksenet_Click(object sender, EventArgs e)
        {
            f_cek = new FrmCek();
            f_cek.ShowDialog();
        }

        private void btnbanka_Click(object sender, EventArgs e)
        {
            f_banka = new FrmBanka();
            f_banka.ShowDialog();
        }

        private void btnkasa_Click(object sender, EventArgs e)
        {
            f_kasa= new FrmKasa();
            f_kasa.ShowDialog();
        }

        private void btnfatura_Click(object sender, EventArgs e)
        {
            f_fatura = new FrmFatura();
            f_fatura.ShowDialog();
        }

        private void btnbarter_Click(object sender, EventArgs e)
        {
            f_barter = new FrmBarter();
            f_barter.ShowDialog();
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            FrmCariHesap.Cari_Grup_SEC = "PERSONEL";
            f_carihesap = new FrmCariHesap();
            f_carihesap.ShowDialog();
        }

        private void simpleButton2_Click(object sender, EventArgs e)
        {
            FrmCariHesap.Cari_Grup_SEC = "USTA";
            f_carihesap = new FrmCariHesap();
            f_carihesap.ShowDialog();
        }
    }
}