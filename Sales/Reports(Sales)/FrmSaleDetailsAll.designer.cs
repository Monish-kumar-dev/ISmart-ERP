namespace SWOT_MFG
{
    partial class FrmSaleDetailsAll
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSaleDetailsAll));
            this.grpOpt = new System.Windows.Forms.GroupBox();
            this.btnExport = new System.Windows.Forms.Button();
            this.btnShow = new System.Windows.Forms.Button();
            this.rdoSecondary = new System.Windows.Forms.RadioButton();
            this.rdoPrimary = new System.Windows.Forms.RadioButton();
            this.label1 = new System.Windows.Forms.Label();
            this.lblFromDate = new System.Windows.Forms.Label();
            this.dtpToDate = new System.Windows.Forms.DateTimePicker();
            this.dtpFromDate = new System.Windows.Forms.DateTimePicker();
            this.grpMain = new System.Windows.Forms.GroupBox();
            this.FlexSalesReport = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.grpOpt.SuspendLayout();
            this.grpMain.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexSalesReport)).BeginInit();
            this.SuspendLayout();
            // 
            // grpOpt
            // 
            this.grpOpt.Controls.Add(this.btnExport);
            this.grpOpt.Controls.Add(this.btnShow);
            this.grpOpt.Controls.Add(this.rdoSecondary);
            this.grpOpt.Controls.Add(this.rdoPrimary);
            this.grpOpt.Controls.Add(this.label1);
            this.grpOpt.Controls.Add(this.lblFromDate);
            this.grpOpt.Controls.Add(this.dtpToDate);
            this.grpOpt.Controls.Add(this.dtpFromDate);
            this.grpOpt.Dock = System.Windows.Forms.DockStyle.Top;
            this.grpOpt.Location = new System.Drawing.Point(0, 0);
            this.grpOpt.Name = "grpOpt";
            this.grpOpt.Size = new System.Drawing.Size(1064, 53);
            this.grpOpt.TabIndex = 0;
            this.grpOpt.TabStop = false;
            // 
            // btnExport
            // 
            this.btnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnExport.Image = ((System.Drawing.Image)(resources.GetObject("btnExport.Image")));
            this.btnExport.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.btnExport.Location = new System.Drawing.Point(859, 15);
            this.btnExport.Name = "btnExport";
            this.btnExport.Size = new System.Drawing.Size(92, 29);
            this.btnExport.TabIndex = 7;
            this.btnExport.Text = "Export";
            this.btnExport.UseVisualStyleBackColor = true;
            this.btnExport.Click += new System.EventHandler(this.btnExport_Click);
            // 
            // btnShow
            // 
            this.btnShow.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnShow.Image = ((System.Drawing.Image)(resources.GetObject("btnShow.Image")));
            this.btnShow.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.btnShow.Location = new System.Drawing.Point(754, 15);
            this.btnShow.Name = "btnShow";
            this.btnShow.Size = new System.Drawing.Size(93, 29);
            this.btnShow.TabIndex = 6;
            this.btnShow.Text = "Show";
            this.btnShow.UseVisualStyleBackColor = true;
            this.btnShow.Click += new System.EventHandler(this.btnShow_Click);
            // 
            // rdoSecondary
            // 
            this.rdoSecondary.AutoSize = true;
            this.rdoSecondary.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.rdoSecondary.Location = new System.Drawing.Point(160, 21);
            this.rdoSecondary.Name = "rdoSecondary";
            this.rdoSecondary.Size = new System.Drawing.Size(110, 19);
            this.rdoSecondary.TabIndex = 5;
            this.rdoSecondary.TabStop = true;
            this.rdoSecondary.Text = "Secondary Sale";
            this.rdoSecondary.UseVisualStyleBackColor = true;
            // 
            // rdoPrimary
            // 
            this.rdoPrimary.AutoSize = true;
            this.rdoPrimary.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.rdoPrimary.Location = new System.Drawing.Point(38, 21);
            this.rdoPrimary.Name = "rdoPrimary";
            this.rdoPrimary.Size = new System.Drawing.Size(94, 19);
            this.rdoPrimary.TabIndex = 4;
            this.rdoPrimary.TabStop = true;
            this.rdoPrimary.Text = "Primary Sale";
            this.rdoPrimary.UseVisualStyleBackColor = true;
            this.rdoPrimary.CheckedChanged += new System.EventHandler(this.rdoPrimary_CheckedChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(525, 24);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(50, 15);
            this.label1.TabIndex = 3;
            this.label1.Text = "To Date";
            // 
            // lblFromDate
            // 
            this.lblFromDate.AutoSize = true;
            this.lblFromDate.Location = new System.Drawing.Point(309, 24);
            this.lblFromDate.Name = "lblFromDate";
            this.lblFromDate.Size = new System.Drawing.Size(65, 15);
            this.lblFromDate.TabIndex = 2;
            this.lblFromDate.Text = "From Date";
            // 
            // dtpToDate
            // 
            this.dtpToDate.CustomFormat = "dd-MMM-yyyy";
            this.dtpToDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpToDate.Location = new System.Drawing.Point(585, 21);
            this.dtpToDate.Name = "dtpToDate";
            this.dtpToDate.Size = new System.Drawing.Size(118, 21);
            this.dtpToDate.TabIndex = 1;
            // 
            // dtpFromDate
            // 
            this.dtpFromDate.CustomFormat = "dd-MMM-yyyy";
            this.dtpFromDate.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.dtpFromDate.Location = new System.Drawing.Point(381, 21);
            this.dtpFromDate.Name = "dtpFromDate";
            this.dtpFromDate.Size = new System.Drawing.Size(118, 21);
            this.dtpFromDate.TabIndex = 0;
            // 
            // grpMain
            // 
            this.grpMain.Controls.Add(this.FlexSalesReport);
            this.grpMain.Dock = System.Windows.Forms.DockStyle.Fill;
            this.grpMain.Location = new System.Drawing.Point(0, 53);
            this.grpMain.Name = "grpMain";
            this.grpMain.Size = new System.Drawing.Size(1064, 444);
            this.grpMain.TabIndex = 1;
            this.grpMain.TabStop = false;
            // 
            // FlexSalesReport
            // 
            this.FlexSalesReport.AllowFiltering = true;
            this.FlexSalesReport.BackColorBkg = System.Drawing.Color.WhiteSmoke;
            this.FlexSalesReport.BackColorFixed = System.Drawing.Color.Lavender;
            this.FlexSalesReport.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlexSalesReport.Cols = 1;
            this.FlexSalesReport.ColumnInfo = "1,0,0,0,0,100,Columns:";
            this.FlexSalesReport.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlexSalesReport.ExtendLastCol = true;
            this.FlexSalesReport.FixedCols = 0;
            this.FlexSalesReport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlexSalesReport.GridColor = System.Drawing.Color.Silver;
            this.FlexSalesReport.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlexSalesReport.Location = new System.Drawing.Point(3, 17);
            this.FlexSalesReport.Name = "FlexSalesReport";
            this.FlexSalesReport.NodeClosedPicture = null;
            this.FlexSalesReport.NodeOpenPicture = null;
            this.FlexSalesReport.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.FlexSalesReport.OutlineCol = -1;
            this.FlexSalesReport.RowHeightMin = 20;
            this.FlexSalesReport.Rows = 1;
            this.FlexSalesReport.ShowCellLabels = true;
            this.FlexSalesReport.Size = new System.Drawing.Size(1058, 424);
            this.FlexSalesReport.StyleInfo = resources.GetString("FlexSalesReport.StyleInfo");
            this.FlexSalesReport.TabIndex = 5;
            this.FlexSalesReport.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.FlexSalesReport.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmSaleDetailsAll
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1064, 497);
            this.Controls.Add(this.grpMain);
            this.Controls.Add(this.grpOpt);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSaleDetailsAll";
            this.Text = "Sale Details";
            this.Activated += new System.EventHandler(this.FrmSaleDetailsAll_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmSaleDetailsAll_FormClosing);
            this.Load += new System.EventHandler(this.FrmSaleDetailsAll_Load);
            this.grpOpt.ResumeLayout(false);
            this.grpOpt.PerformLayout();
            this.grpMain.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlexSalesReport)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox grpOpt;
        private System.Windows.Forms.Button btnShow;
        private System.Windows.Forms.RadioButton rdoSecondary;
        private System.Windows.Forms.RadioButton rdoPrimary;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label lblFromDate;
        private System.Windows.Forms.DateTimePicker dtpToDate;
        private System.Windows.Forms.DateTimePicker dtpFromDate;
        private System.Windows.Forms.GroupBox grpMain;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlexSalesReport;
        private System.Windows.Forms.Button btnExport;
    }
}