namespace MuhendisERP
{
    partial class YedekFrmAdd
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
            this.components = new System.ComponentModel.Container();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(YedekFrmAdd));
            this.ribbonControl = new DevExpress.XtraBars.Ribbon.RibbonControl();
            this.ımageCollection1 = new DevExpress.Utils.ImageCollection(this.components);
            this.iSave = new DevExpress.XtraBars.BarButtonItem();
            this.iExit = new DevExpress.XtraBars.BarButtonItem();
            this.iHelp = new DevExpress.XtraBars.BarButtonItem();
            this.iSil = new DevExpress.XtraBars.BarButtonItem();
            this.iGuncelle = new DevExpress.XtraBars.BarButtonItem();
            this.ımageCollection2 = new DevExpress.Utils.ImageCollection(this.components);
            this.homeRibbonPage = new DevExpress.XtraBars.Ribbon.RibbonPage();
            this.islemRibbonPageGroup = new DevExpress.XtraBars.Ribbon.RibbonPageGroup();
            ((System.ComponentModel.ISupportInitialize)(this.ribbonControl)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.ımageCollection1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.ımageCollection2)).BeginInit();
            this.SuspendLayout();
            // 
            // ribbonControl
            // 
            this.ribbonControl.ApplicationButtonText = null;
            this.ribbonControl.ExpandCollapseItem.Id = 0;
            this.ribbonControl.Images = this.ımageCollection1;
            this.ribbonControl.Items.AddRange(new DevExpress.XtraBars.BarItem[] {
            this.ribbonControl.ExpandCollapseItem,
            this.iSave,
            this.iExit,
            this.iHelp,
            this.iSil,
            this.iGuncelle});
            this.ribbonControl.LargeImages = this.ımageCollection2;
            this.ribbonControl.Location = new System.Drawing.Point(0, 0);
            this.ribbonControl.MaxItemId = 1;
            this.ribbonControl.Name = "ribbonControl";
            this.ribbonControl.Pages.AddRange(new DevExpress.XtraBars.Ribbon.RibbonPage[] {
            this.homeRibbonPage});
            this.ribbonControl.QuickToolbarItemLinks.Add(this.iSave);
            this.ribbonControl.QuickToolbarItemLinks.Add(this.iHelp);
            this.ribbonControl.QuickToolbarItemLinks.Add(this.iExit);
            this.ribbonControl.RibbonStyle = DevExpress.XtraBars.Ribbon.RibbonControlStyle.Office2019;
            this.ribbonControl.ShowApplicationButton = DevExpress.Utils.DefaultBoolean.False;
            this.ribbonControl.ShowPageHeadersMode = DevExpress.XtraBars.Ribbon.ShowPageHeadersMode.Hide;
            this.ribbonControl.Size = new System.Drawing.Size(997, 120);
            // 
            // ımageCollection1
            // 
            this.ımageCollection1.ImageStream = ((DevExpress.Utils.ImageCollectionStreamer)(resources.GetObject("ımageCollection1.ImageStream")));
            this.ımageCollection1.Images.SetKeyName(0, "Ribbon_New_16x16.png");
            this.ımageCollection1.Images.SetKeyName(1, "Ribbon_Open_16x16.png");
            this.ımageCollection1.Images.SetKeyName(2, "Ribbon_Close_16x16.png");
            this.ımageCollection1.Images.SetKeyName(3, "Ribbon_Find_16x16.png");
            this.ımageCollection1.Images.SetKeyName(4, "Ribbon_Save_16x16.png");
            this.ımageCollection1.Images.SetKeyName(5, "Ribbon_SaveAs_16x16.png");
            this.ımageCollection1.Images.SetKeyName(6, "Ribbon_Exit_16x16.png");
            this.ımageCollection1.Images.SetKeyName(7, "Ribbon_Content_16x16.png");
            this.ımageCollection1.Images.SetKeyName(8, "Ribbon_Info_16x16.png");
            this.ımageCollection1.Images.SetKeyName(9, "Open_16.png");
            this.ımageCollection1.Images.SetKeyName(10, "Ribbon_Bold_16x16.png");
            this.ımageCollection1.Images.SetKeyName(11, "Ribbon_Italic_16x16.png");
            this.ımageCollection1.Images.SetKeyName(12, "Ribbon_Underline_16x16.png");
            this.ımageCollection1.Images.SetKeyName(13, "Ribbon_AlignLeft_16x16.png");
            this.ımageCollection1.Images.SetKeyName(14, "Ribbon_AlignCenter_16x16.png");
            this.ımageCollection1.Images.SetKeyName(15, "Ribbon_AlignRight_16x16.png");
            this.ımageCollection1.Images.SetKeyName(16, "Delete_16.png");
            this.ımageCollection1.Images.SetKeyName(17, "Refresh_16.png");
            this.ımageCollection1.Images.SetKeyName(18, "select16.png");
            this.ımageCollection1.Images.SetKeyName(19, "cancel16.png");
            this.ımageCollection1.Images.SetKeyName(20, "aktif16.png");
            this.ımageCollection1.Images.SetKeyName(21, "SilinmisKayit16.png");
            this.ımageCollection1.Images.SetKeyName(22, "TumKayitlar16.png");
            this.ımageCollection1.Images.SetKeyName(23, "Varsayilann_16.png");
            this.ımageCollection1.Images.SetKeyName(24, "alis-16.png");
            this.ımageCollection1.Images.SetKeyName(25, "satis-16.png");
            this.ımageCollection1.Images.SetKeyName(26, "16-today.png");
            // 
            // iSave
            // 
            this.iSave.Caption = "&Kaydet";
            this.iSave.Description = "Saves the active document.";
            this.iSave.Hint = "Saves the active document";
            this.iSave.Id = 16;
            this.iSave.ImageOptions.Image = ((System.Drawing.Image)(resources.GetObject("iSave.ImageOptions.Image")));
            this.iSave.ImageOptions.ImageIndex = 4;
            this.iSave.ImageOptions.LargeImage = ((System.Drawing.Image)(resources.GetObject("iSave.ImageOptions.LargeImage")));
            this.iSave.Name = "iSave";
            // 
            // iExit
            // 
            this.iExit.Caption = "Çıkış";
            this.iExit.Description = "Closes this program after prompting you to save unsaved data.";
            this.iExit.Hint = "Closes this program after prompting you to save unsaved data";
            this.iExit.Id = 20;
            this.iExit.ImageOptions.ImageIndex = 6;
            this.iExit.ImageOptions.LargeImageIndex = 6;
            this.iExit.Name = "iExit";
            // 
            // iHelp
            // 
            this.iHelp.Caption = "Yardım";
            this.iHelp.Description = "Start the program help system.";
            this.iHelp.Hint = "Start the program help system";
            this.iHelp.Id = 22;
            this.iHelp.ImageOptions.ImageIndex = 7;
            this.iHelp.ImageOptions.LargeImageIndex = 7;
            this.iHelp.Name = "iHelp";
            // 
            // iSil
            // 
            this.iSil.Caption = "Sil";
            this.iSil.Id = 63;
            this.iSil.ImageOptions.ImageIndex = 16;
            this.iSil.ImageOptions.LargeImageIndex = 10;
            this.iSil.Name = "iSil";
            // 
            // iGuncelle
            // 
            this.iGuncelle.Caption = "Güncelle";
            this.iGuncelle.Id = 64;
            this.iGuncelle.ImageOptions.ImageIndex = 17;
            this.iGuncelle.ImageOptions.LargeImageIndex = 11;
            this.iGuncelle.Name = "iGuncelle";
            // 
            // ımageCollection2
            // 
            this.ımageCollection2.ImageSize = new System.Drawing.Size(32, 32);
            this.ımageCollection2.ImageStream = ((DevExpress.Utils.ImageCollectionStreamer)(resources.GetObject("ımageCollection2.ImageStream")));
            this.ımageCollection2.Images.SetKeyName(0, "Ribbon_New_32x32.png");
            this.ımageCollection2.Images.SetKeyName(1, "Ribbon_Open_32x32.png");
            this.ımageCollection2.Images.SetKeyName(2, "Ribbon_Close_32x32.png");
            this.ımageCollection2.Images.SetKeyName(3, "Ribbon_Find_32x32.png");
            this.ımageCollection2.Images.SetKeyName(4, "Ribbon_Save_32x32.png");
            this.ımageCollection2.Images.SetKeyName(5, "Ribbon_SaveAs_32x32.png");
            this.ımageCollection2.Images.SetKeyName(6, "Ribbon_Exit_32x32.png");
            this.ımageCollection2.Images.SetKeyName(7, "Ribbon_Content_32x32.png");
            this.ımageCollection2.Images.SetKeyName(8, "Ribbon_Info_32x32.png");
            this.ımageCollection2.Images.SetKeyName(9, "Open_32.png");
            this.ımageCollection2.Images.SetKeyName(10, "Delete_32.png");
            this.ımageCollection2.Images.SetKeyName(11, "Refresh_32.png");
            this.ımageCollection2.Images.SetKeyName(12, "cancel32.png");
            this.ımageCollection2.Images.SetKeyName(13, "select32.png");
            this.ımageCollection2.Images.SetKeyName(14, "GeriDon32.png");
            this.ımageCollection2.Images.SetKeyName(15, "Print_32.png");
            this.ımageCollection2.Images.SetKeyName(16, "rapor32x32.png");
            this.ımageCollection2.Images.SetKeyName(17, "1404742297_undo.png");
            this.ımageCollection2.Images.SetKeyName(18, "alis-32.png");
            this.ımageCollection2.Images.SetKeyName(19, "satis-32.png");
            this.ımageCollection2.Images.SetKeyName(20, "1416677917_calendar-today.png");
            // 
            // homeRibbonPage
            // 
            this.homeRibbonPage.Groups.AddRange(new DevExpress.XtraBars.Ribbon.RibbonPageGroup[] {
            this.islemRibbonPageGroup});
            this.homeRibbonPage.Name = "homeRibbonPage";
            this.homeRibbonPage.Text = "Teklif Yönetimi";
            // 
            // islemRibbonPageGroup
            // 
            this.islemRibbonPageGroup.ItemLinks.Add(this.iSave);
            this.islemRibbonPageGroup.ItemLinks.Add(this.iHelp);
            this.islemRibbonPageGroup.ItemLinks.Add(this.iExit);
            this.islemRibbonPageGroup.Name = "islemRibbonPageGroup";
            this.islemRibbonPageGroup.Text = "İşlem";
            // 
            // YedekFrmAdd
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(997, 604);
            this.Controls.Add(this.ribbonControl);
            this.Name = "YedekFrmAdd";
            this.Text = "YedekFrmAdd";
            ((System.ComponentModel.ISupportInitialize)(this.ribbonControl)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.ımageCollection1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.ımageCollection2)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        public DevExpress.XtraBars.Ribbon.RibbonControl ribbonControl;
        private DevExpress.Utils.ImageCollection ımageCollection1;
        private DevExpress.XtraBars.BarButtonItem iSave;
        private DevExpress.XtraBars.BarButtonItem iExit;
        private DevExpress.XtraBars.BarButtonItem iHelp;
        private DevExpress.XtraBars.BarButtonItem iSil;
        private DevExpress.XtraBars.BarButtonItem iGuncelle;
        private DevExpress.Utils.ImageCollection ımageCollection2;
        private DevExpress.XtraBars.Ribbon.RibbonPage homeRibbonPage;
        private DevExpress.XtraBars.Ribbon.RibbonPageGroup islemRibbonPageGroup;
    }
}