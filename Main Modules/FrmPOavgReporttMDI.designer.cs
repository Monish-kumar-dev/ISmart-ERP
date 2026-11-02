namespace SWOT_MFG
{
    partial class FrmPurchaseCutomizeReportMDI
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPurchaseCutomizeReportMDI));
            this.statusStrip = new System.Windows.Forms.StatusStrip();
            this.toolStripStatusLabel = new System.Windows.Forms.ToolStripStatusLabel();
            this.toolStripStatusLabel1 = new System.Windows.Forms.ToolStripStatusLabel();
            this.toolStripStatusLabel2 = new System.Windows.Forms.ToolStripStatusLabel();
            this.toolStripStatusLabel3 = new System.Windows.Forms.ToolStripStatusLabel();
            this.LblDate = new System.Windows.Forms.ToolStripStatusLabel();
            this.toolStripStatusLabel4 = new System.Windows.Forms.ToolStripStatusLabel();
            this.LblRev = new System.Windows.Forms.ToolStripStatusLabel();
            this.toolTip = new System.Windows.Forms.ToolTip(this.components);
            this.splitContainer1 = new System.Windows.Forms.SplitContainer();
            this.RbnAvg = new C1.Win.C1Ribbon.C1Ribbon();
            this.ribbonApplicationMenu1 = new C1.Win.C1Ribbon.RibbonApplicationMenu();
            this.RHBtnPurchase = new C1.Win.C1Ribbon.RibbonButton();
            this.ribbonSeparator14 = new C1.Win.C1Ribbon.RibbonSeparator();
            this.RHBtnStores = new C1.Win.C1Ribbon.RibbonButton();
            this.ribbonConfigToolBar1 = new C1.Win.C1Ribbon.RibbonConfigToolBar();
            this.ribbonQat1 = new C1.Win.C1Ribbon.RibbonQat();
            this.ribbonTab3 = new C1.Win.C1Ribbon.RibbonTab();
            this.POAverageReport = new C1.Win.C1Ribbon.RibbonGroup();
            this.RbtnAverage = new C1.Win.C1Ribbon.RibbonButton();
            this.statusStrip.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).BeginInit();
            this.splitContainer1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.RbnAvg)).BeginInit();
            this.SuspendLayout();
            // 
            // statusStrip
            // 
            this.statusStrip.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.toolStripStatusLabel,
            this.toolStripStatusLabel1,
            this.toolStripStatusLabel2,
            this.toolStripStatusLabel3,
            this.LblDate,
            this.toolStripStatusLabel4,
            this.LblRev});
            this.statusStrip.Location = new System.Drawing.Point(0, 505);
            this.statusStrip.Name = "statusStrip";
            this.statusStrip.Padding = new System.Windows.Forms.Padding(1, 0, 16, 0);
            this.statusStrip.Size = new System.Drawing.Size(1094, 22);
            this.statusStrip.TabIndex = 2;
            this.statusStrip.Text = "StatusStrip";
            // 
            // toolStripStatusLabel
            // 
            this.toolStripStatusLabel.Name = "toolStripStatusLabel";
            this.toolStripStatusLabel.Size = new System.Drawing.Size(164, 17);
            this.toolStripStatusLabel.Text = "© SWOT Technologies Pvt.Ltd";
            // 
            // toolStripStatusLabel1
            // 
            this.toolStripStatusLabel1.Name = "toolStripStatusLabel1";
            this.toolStripStatusLabel1.Size = new System.Drawing.Size(10, 17);
            this.toolStripStatusLabel1.Text = "|";
            // 
            // toolStripStatusLabel2
            // 
            this.toolStripStatusLabel2.ForeColor = System.Drawing.Color.Blue;
            this.toolStripStatusLabel2.Name = "toolStripStatusLabel2";
            this.toolStripStatusLabel2.Size = new System.Drawing.Size(47, 17);
            this.toolStripStatusLabel2.Text = "iSMART";
            // 
            // toolStripStatusLabel3
            // 
            this.toolStripStatusLabel3.Name = "toolStripStatusLabel3";
            this.toolStripStatusLabel3.Size = new System.Drawing.Size(10, 17);
            this.toolStripStatusLabel3.Text = "|";
            // 
            // LblDate
            // 
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(118, 17);
            this.LblDate.Text = "toolStripStatusLabel4";
            // 
            // toolStripStatusLabel4
            // 
            this.toolStripStatusLabel4.Name = "toolStripStatusLabel4";
            this.toolStripStatusLabel4.Size = new System.Drawing.Size(703, 17);
            this.toolStripStatusLabel4.Text = resources.GetString("toolStripStatusLabel4.Text");
            // 
            // LblRev
            // 
            this.LblRev.Name = "LblRev";
            this.LblRev.Size = new System.Drawing.Size(118, 15);
            this.LblRev.Text = "toolStripStatusLabel5";
            // 
            // splitContainer1
            // 
            this.splitContainer1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.splitContainer1.IsSplitterFixed = true;
            this.splitContainer1.Location = new System.Drawing.Point(0, 0);
            this.splitContainer1.Name = "splitContainer1";
            this.splitContainer1.Orientation = System.Windows.Forms.Orientation.Horizontal;
            // 
            // splitContainer1.Panel2
            // 
            this.splitContainer1.Panel2.BackColor = System.Drawing.SystemColors.ActiveCaption;
            this.splitContainer1.Size = new System.Drawing.Size(1094, 505);
            this.splitContainer1.SplitterDistance = 110;
            this.splitContainer1.SplitterWidth = 5;
            this.splitContainer1.TabIndex = 5;
            // 
            // RbnAvg
            // 
            this.RbnAvg.ApplicationMenuHolder = this.ribbonApplicationMenu1;
            this.RbnAvg.ConfigToolBarHolder = this.ribbonConfigToolBar1;
            this.RbnAvg.Location = new System.Drawing.Point(0, 0);
            this.RbnAvg.Name = "RbnAvg";
            this.RbnAvg.QatHolder = this.ribbonQat1;
            this.RbnAvg.Size = new System.Drawing.Size(1094, 129);
            this.RbnAvg.Tabs.Add(this.ribbonTab3);
            this.RbnAvg.VisualStyle = C1.Win.C1Ribbon.VisualStyle.Office2010Blue;
            // 
            // ribbonApplicationMenu1
            // 
            this.ribbonApplicationMenu1.LeftPaneItems.Add(this.RHBtnPurchase);
            this.ribbonApplicationMenu1.LeftPaneItems.Add(this.ribbonSeparator14);
            this.ribbonApplicationMenu1.LeftPaneItems.Add(this.RHBtnStores);
            this.ribbonApplicationMenu1.Name = "ribbonApplicationMenu1";
            this.ribbonApplicationMenu1.Text = " Home ";
            this.ribbonApplicationMenu1.Visible = false;
            this.ribbonApplicationMenu1.Win7Look = true;
            // 
            // RHBtnPurchase
            // 
            this.RHBtnPurchase.LargeImage = ((System.Drawing.Image)(resources.GetObject("RHBtnPurchase.LargeImage")));
            this.RHBtnPurchase.Name = "RHBtnPurchase";
            this.RHBtnPurchase.Text = "Purchase";
            this.RHBtnPurchase.TextImageRelation = C1.Win.C1Ribbon.TextImageRelation.ImageBeforeText;
            // 
            // ribbonSeparator14
            // 
            this.ribbonSeparator14.Name = "ribbonSeparator14";
            // 
            // RHBtnStores
            // 
            this.RHBtnStores.LargeImage = ((System.Drawing.Image)(resources.GetObject("RHBtnStores.LargeImage")));
            this.RHBtnStores.Name = "RHBtnStores";
            this.RHBtnStores.Text = "Stores";
            this.RHBtnStores.TextImageRelation = C1.Win.C1Ribbon.TextImageRelation.ImageBeforeText;
            // 
            // ribbonConfigToolBar1
            // 
            this.ribbonConfigToolBar1.Name = "ribbonConfigToolBar1";
            // 
            // ribbonQat1
            // 
            this.ribbonQat1.Name = "ribbonQat1";
            this.ribbonQat1.Visible = false;
            // 
            // ribbonTab3
            // 
            this.ribbonTab3.Groups.Add(this.POAverageReport);
            this.ribbonTab3.Name = "ribbonTab3";
            this.ribbonTab3.Text = "Reports";
            // 
            // POAverageReport
            // 
            this.POAverageReport.Items.Add(this.RbtnAverage);
            this.POAverageReport.Name = "POAverageReport";
            // 
            // RbtnAverage
            // 
            this.RbtnAverage.LargeImage = ((System.Drawing.Image)(resources.GetObject("RbtnAverage.LargeImage")));
            this.RbtnAverage.Name = "RbtnAverage";
            this.RbtnAverage.Tag = "PO AverageRate";
            this.RbtnAverage.Text = "Purchase Order Average Rate";
            this.RbtnAverage.Click += new System.EventHandler(this.RbtnAverage_Click);
            // 
            // FrmPurchaseCutomizeReportMDI
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1094, 527);
            this.Controls.Add(this.RbnAvg);
            this.Controls.Add(this.splitContainer1);
            this.Controls.Add(this.statusStrip);
            this.Font = new System.Drawing.Font("Segoe UI", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.IsMdiContainer = true;
            this.MaximizeBox = false;
            this.Name = "FrmPurchaseCutomizeReportMDI";
            this.Text = "Customized Report";
            this.WindowState = System.Windows.Forms.FormWindowState.Maximized;
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmAdminMDInew_FormClosing);
            this.Load += new System.EventHandler(this.FrmAdminMDInew_Load);
            this.statusStrip.ResumeLayout(false);
            this.statusStrip.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).EndInit();
            this.splitContainer1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.RbnAvg)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }
        #endregion

        private System.Windows.Forms.StatusStrip statusStrip;
        private System.Windows.Forms.ToolStripStatusLabel toolStripStatusLabel;
        private System.Windows.Forms.ToolTip toolTip;
        private System.Windows.Forms.SplitContainer splitContainer1;
        private C1.Win.C1Ribbon.C1Ribbon RbnAvg;
        private C1.Win.C1Ribbon.RibbonApplicationMenu ribbonApplicationMenu1;
        private C1.Win.C1Ribbon.RibbonButton RHBtnPurchase;
        private C1.Win.C1Ribbon.RibbonSeparator ribbonSeparator14;
        private C1.Win.C1Ribbon.RibbonButton RHBtnStores;
        private C1.Win.C1Ribbon.RibbonConfigToolBar ribbonConfigToolBar1;
        private C1.Win.C1Ribbon.RibbonQat ribbonQat1;
        private System.Windows.Forms.ToolStripStatusLabel toolStripStatusLabel1;
        private System.Windows.Forms.ToolStripStatusLabel toolStripStatusLabel2;
        private System.Windows.Forms.ToolStripStatusLabel toolStripStatusLabel3;
        private System.Windows.Forms.ToolStripStatusLabel LblDate;
        private System.Windows.Forms.ToolStripStatusLabel toolStripStatusLabel4;
        private System.Windows.Forms.ToolStripStatusLabel LblRev;
        private C1.Win.C1Ribbon.RibbonTab ribbonTab3;
        private C1.Win.C1Ribbon.RibbonGroup POAverageReport;
        private C1.Win.C1Ribbon.RibbonButton RbtnAverage;
    }
}



