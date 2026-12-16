namespace MuhendisERP
{
    partial class FrmTahsilatSekli
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTahsilatSekli));
            this.btnbarter = new DevExpress.XtraEditors.SimpleButton();
            this.btnceksenet = new DevExpress.XtraEditors.SimpleButton();
            this.btnbanka = new DevExpress.XtraEditors.SimpleButton();
            this.btnkasa = new DevExpress.XtraEditors.SimpleButton();
            this.SuspendLayout();
            // 
            // btnbarter
            // 
            this.btnbarter.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("btnbarter.ImageOptions.Image")));
            this.btnbarter.ImageOptions.ImageToTextAlignment = DevExpress.XtraEditors.ImageAlignToText.TopCenter;
            this.btnbarter.Location = new System.Drawing.Point(201, 118);
            this.btnbarter.Name = "btnbarter";
            this.btnbarter.Size = new System.Drawing.Size(29, 20);
            this.btnbarter.TabIndex = 16;
            this.btnbarter.Text = "BARTER";
            this.btnbarter.Visible = false;
            this.btnbarter.Click += new System.EventHandler(this.btnbarter_Click);
            // 
            // btnceksenet
            // 
            this.btnceksenet.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("btnceksenet.ImageOptions.Image")));
            this.btnceksenet.ImageOptions.ImageToTextAlignment = DevExpress.XtraEditors.ImageAlignToText.TopCenter;
            this.btnceksenet.Location = new System.Drawing.Point(12, 78);
            this.btnceksenet.Name = "btnceksenet";
            this.btnceksenet.Size = new System.Drawing.Size(218, 60);
            this.btnceksenet.TabIndex = 15;
            this.btnceksenet.Text = "ÇEK SENET";
            this.btnceksenet.Click += new System.EventHandler(this.btnceksenet_Click);
            // 
            // btnbanka
            // 
            this.btnbanka.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("btnbanka.ImageOptions.Image")));
            this.btnbanka.ImageOptions.ImageToTextAlignment = DevExpress.XtraEditors.ImageAlignToText.TopCenter;
            this.btnbanka.Location = new System.Drawing.Point(12, 12);
            this.btnbanka.Name = "btnbanka";
            this.btnbanka.Size = new System.Drawing.Size(106, 60);
            this.btnbanka.TabIndex = 18;
            this.btnbanka.Text = "BANKA";
            this.btnbanka.Click += new System.EventHandler(this.btnbanka_Click);
            // 
            // btnkasa
            // 
            this.btnkasa.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("btnkasa.ImageOptions.Image")));
            this.btnkasa.ImageOptions.ImageToTextAlignment = DevExpress.XtraEditors.ImageAlignToText.TopCenter;
            this.btnkasa.Location = new System.Drawing.Point(124, 12);
            this.btnkasa.Name = "btnkasa";
            this.btnkasa.Size = new System.Drawing.Size(106, 60);
            this.btnkasa.TabIndex = 17;
            this.btnkasa.Text = "KASA";
            this.btnkasa.Click += new System.EventHandler(this.btnkasa_Click);
            // 
            // FrmTahsilatSekli
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(245, 151);
            this.Controls.Add(this.btnbanka);
            this.Controls.Add(this.btnkasa);
            this.Controls.Add(this.btnbarter);
            this.Controls.Add(this.btnceksenet);
            this.Name = "FrmTahsilatSekli";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Tahsilat Şekli";
            this.Load += new System.EventHandler(this.FrmTahsilatSekli_Load);
            this.ResumeLayout(false);

        }

        #endregion

        private DevExpress.XtraEditors.SimpleButton btnbarter;
        private DevExpress.XtraEditors.SimpleButton btnceksenet;
        private DevExpress.XtraEditors.SimpleButton btnbanka;
        private DevExpress.XtraEditors.SimpleButton btnkasa;
    }
}