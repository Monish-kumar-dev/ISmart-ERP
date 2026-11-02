namespace SWOT_MFG
{
    partial class FrmGSTR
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGSTR));
            this.panel1 = new System.Windows.Forms.Panel();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbRptType = new System.Windows.Forms.ComboBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.DtpToDt = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.DtpFromDt = new System.Windows.Forms.DateTimePicker();
            this.lblStockDate = new System.Windows.Forms.Label();
            this.panel2 = new System.Windows.Forms.Panel();
            this.GrdGST = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.panel1.SuspendLayout();
            this.panel2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGST)).BeginInit();
            this.SuspendLayout();
            // 
            // panel1
            // 
            this.panel1.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.panel1.Controls.Add(this.label2);
            this.panel1.Controls.Add(this.CmbRptType);
            this.panel1.Controls.Add(this.BtnPrint);
            this.panel1.Controls.Add(this.BtnExcelExport);
            this.panel1.Controls.Add(this.BtnRefresh);
            this.panel1.Controls.Add(this.BtnShow);
            this.panel1.Controls.Add(this.DtpToDt);
            this.panel1.Controls.Add(this.label1);
            this.panel1.Controls.Add(this.DtpFromDt);
            this.panel1.Controls.Add(this.lblStockDate);
            this.panel1.Dock = System.Windows.Forms.DockStyle.Top;
            this.panel1.Location = new System.Drawing.Point(0, 0);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(1188, 44);
            this.panel1.TabIndex = 0;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(434, 17);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(66, 13);
            this.label2.TabIndex = 451;
            this.label2.Text = "Report Type";
            // 
            // CmbRptType
            // 
            this.CmbRptType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbRptType.FormattingEnabled = true;
            this.CmbRptType.Items.AddRange(new object[] {
            "Summary",
            "Percentage Wise"});
            this.CmbRptType.Location = new System.Drawing.Point(508, 13);
            this.CmbRptType.Name = "CmbRptType";
            this.CmbRptType.Size = new System.Drawing.Size(193, 21);
            this.CmbRptType.TabIndex = 450;
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(968, 7);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 448;
            this.BtnPrint.Visible = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(930, 7);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 449;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.Black;
            this.BtnRefresh.Location = new System.Drawing.Point(887, 7);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(38, 28);
            this.BtnRefresh.TabIndex = 447;
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnShow
            // 
            this.BtnShow.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnShow.Image = ((System.Drawing.Image)(resources.GetObject("BtnShow.Image")));
            this.BtnShow.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnShow.Location = new System.Drawing.Point(788, 8);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(96, 27);
            this.BtnShow.TabIndex = 6;
            this.BtnShow.Text = "Show";
            this.BtnShow.UseVisualStyleBackColor = true;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // DtpToDt
            // 
            this.DtpToDt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DtpToDt.Location = new System.Drawing.Point(299, 12);
            this.DtpToDt.MinDate = new System.DateTime(2017, 7, 1, 0, 0, 0, 0);
            this.DtpToDt.Name = "DtpToDt";
            this.DtpToDt.Size = new System.Drawing.Size(107, 20);
            this.DtpToDt.TabIndex = 5;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(249, 15);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(46, 13);
            this.label1.TabIndex = 4;
            this.label1.Text = "To Date";
            // 
            // DtpFromDt
            // 
            this.DtpFromDt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DtpFromDt.Location = new System.Drawing.Point(128, 12);
            this.DtpFromDt.MinDate = new System.DateTime(2017, 7, 1, 0, 0, 0, 0);
            this.DtpFromDt.Name = "DtpFromDt";
            this.DtpFromDt.Size = new System.Drawing.Size(107, 20);
            this.DtpFromDt.TabIndex = 3;
            // 
            // lblStockDate
            // 
            this.lblStockDate.AutoSize = true;
            this.lblStockDate.Location = new System.Drawing.Point(63, 15);
            this.lblStockDate.Name = "lblStockDate";
            this.lblStockDate.Size = new System.Drawing.Size(56, 13);
            this.lblStockDate.TabIndex = 2;
            this.lblStockDate.Text = "From Date";
            // 
            // panel2
            // 
            this.panel2.Controls.Add(this.GrdGST);
            this.panel2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.panel2.Location = new System.Drawing.Point(0, 44);
            this.panel2.Name = "panel2";
            this.panel2.Size = new System.Drawing.Size(1188, 428);
            this.panel2.TabIndex = 1;
            // 
            // GrdGST
            // 
            this.GrdGST.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdGST.AutoResize = true;
            this.GrdGST.BackColorAlternate = System.Drawing.Color.Azure;
            this.GrdGST.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdGST.Cols = 1;
            this.GrdGST.ColumnInfo = "1,0,0,0,0,95,Columns:0{AllowSorting:False;AllowDragging:False;AllowEditing:False;" +
    "}\t";
            this.GrdGST.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdGST.ExtendLastCol = true;
            this.GrdGST.FixedCols = 0;
            this.GrdGST.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdGST.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdGST.Location = new System.Drawing.Point(0, 0);
            this.GrdGST.Name = "GrdGST";
            this.GrdGST.NodeClosedPicture = null;
            this.GrdGST.NodeOpenPicture = null;
            this.GrdGST.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdGST.OutlineCol = -1;
            this.GrdGST.RowHeightMin = 22;
            this.GrdGST.Rows = 1;
            this.GrdGST.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.GrdGST.ShowCellLabels = true;
            this.GrdGST.Size = new System.Drawing.Size(1188, 428);
            this.GrdGST.StyleInfo = resources.GetString("GrdGST.StyleInfo");
            this.GrdGST.TabIndex = 6;
            this.GrdGST.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.GrdGST.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmGSTR
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.ClientSize = new System.Drawing.Size(1188, 472);
            this.Controls.Add(this.panel2);
            this.Controls.Add(this.panel1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmGSTR";
            this.Text = "GSTR-3B";
            this.Load += new System.EventHandler(this.FrmGSTR_Load);
            this.panel1.ResumeLayout(false);
            this.panel1.PerformLayout();
            this.panel2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdGST)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.DateTimePicker DtpFromDt;
        private System.Windows.Forms.Label lblStockDate;
        private System.Windows.Forms.DateTimePicker DtpToDt;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Button BtnShow;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Panel panel2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdGST;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbRptType;
    }
}