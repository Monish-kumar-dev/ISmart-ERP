namespace SWOT_MFG
{
    partial class FrmGSTRRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmGSTRRpt));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.ChkGSTR = new System.Windows.Forms.CheckBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnShow = new System.Windows.Forms.Button();
            this.DtpToDt = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.DtpFromDt = new System.Windows.Forms.DateTimePicker();
            this.lblStockDate = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbRptType = new System.Windows.Forms.ComboBox();
            this.RadMonth = new System.Windows.Forms.RadioButton();
            this.RadDate = new System.Windows.Forms.RadioButton();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdGST = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdGST)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.ChkGSTR);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnShow);
            this.groupBox1.Controls.Add(this.DtpToDt);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.DtpFromDt);
            this.groupBox1.Controls.Add(this.lblStockDate);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.CmbRptType);
            this.groupBox1.Controls.Add(this.RadMonth);
            this.groupBox1.Controls.Add(this.RadDate);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1257, 83);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // ChkGSTR
            // 
            this.ChkGSTR.AutoSize = true;
            this.ChkGSTR.Location = new System.Drawing.Point(336, 53);
            this.ChkGSTR.Name = "ChkGSTR";
            this.ChkGSTR.Size = new System.Drawing.Size(56, 17);
            this.ChkGSTR.TabIndex = 461;
            this.ChkGSTR.Text = "GSTR";
            this.ChkGSTR.UseVisualStyleBackColor = true;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(929, 21);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 460;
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
            this.BtnRefresh.Location = new System.Drawing.Point(886, 21);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(38, 28);
            this.BtnRefresh.TabIndex = 459;
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnShow
            // 
            this.BtnShow.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnShow.Image = ((System.Drawing.Image)(resources.GetObject("BtnShow.Image")));
            this.BtnShow.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnShow.Location = new System.Drawing.Point(787, 22);
            this.BtnShow.Name = "BtnShow";
            this.BtnShow.Size = new System.Drawing.Size(96, 27);
            this.BtnShow.TabIndex = 458;
            this.BtnShow.Text = "Show";
            this.BtnShow.UseVisualStyleBackColor = true;
            this.BtnShow.Click += new System.EventHandler(this.BtnShow_Click);
            // 
            // DtpToDt
            // 
            this.DtpToDt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DtpToDt.Location = new System.Drawing.Point(601, 19);
            this.DtpToDt.MinDate = new System.DateTime(2017, 7, 1, 0, 0, 0, 0);
            this.DtpToDt.Name = "DtpToDt";
            this.DtpToDt.Size = new System.Drawing.Size(107, 20);
            this.DtpToDt.TabIndex = 457;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(551, 22);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(46, 13);
            this.label1.TabIndex = 456;
            this.label1.Text = "To Date";
            // 
            // DtpFromDt
            // 
            this.DtpFromDt.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DtpFromDt.Location = new System.Drawing.Point(430, 19);
            this.DtpFromDt.MinDate = new System.DateTime(2017, 7, 1, 0, 0, 0, 0);
            this.DtpFromDt.Name = "DtpFromDt";
            this.DtpFromDt.Size = new System.Drawing.Size(107, 20);
            this.DtpFromDt.TabIndex = 455;
            // 
            // lblStockDate
            // 
            this.lblStockDate.AutoSize = true;
            this.lblStockDate.Location = new System.Drawing.Point(365, 22);
            this.lblStockDate.Name = "lblStockDate";
            this.lblStockDate.Size = new System.Drawing.Size(56, 13);
            this.lblStockDate.TabIndex = 454;
            this.lblStockDate.Text = "From Date";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(21, 55);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(39, 13);
            this.label2.TabIndex = 453;
            this.label2.Text = "Report";
            // 
            // CmbRptType
            // 
            this.CmbRptType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbRptType.FormattingEnabled = true;
            this.CmbRptType.Items.AddRange(new object[] {
            "",
            "B2B",
            "B2C",
            "exp",
            "hsn",
            "docs"});
            this.CmbRptType.Location = new System.Drawing.Point(66, 52);
            this.CmbRptType.Name = "CmbRptType";
            this.CmbRptType.Size = new System.Drawing.Size(193, 21);
            this.CmbRptType.TabIndex = 452;
            // 
            // RadMonth
            // 
            this.RadMonth.AutoSize = true;
            this.RadMonth.Location = new System.Drawing.Point(54, 19);
            this.RadMonth.Name = "RadMonth";
            this.RadMonth.Size = new System.Drawing.Size(55, 17);
            this.RadMonth.TabIndex = 1;
            this.RadMonth.TabStop = true;
            this.RadMonth.Text = "Month";
            this.RadMonth.UseVisualStyleBackColor = true;
            // 
            // RadDate
            // 
            this.RadDate.AutoSize = true;
            this.RadDate.Location = new System.Drawing.Point(160, 19);
            this.RadDate.Name = "RadDate";
            this.RadDate.Size = new System.Drawing.Size(48, 17);
            this.RadDate.TabIndex = 0;
            this.RadDate.TabStop = true;
            this.RadDate.Text = "Date";
            this.RadDate.UseVisualStyleBackColor = true;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdGST);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 83);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1257, 397);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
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
            this.GrdGST.ExtendLastCol = true;
            this.GrdGST.FixedCols = 0;
            this.GrdGST.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdGST.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdGST.Location = new System.Drawing.Point(3, 16);
            this.GrdGST.Name = "GrdGST";
            this.GrdGST.NodeClosedPicture = null;
            this.GrdGST.NodeOpenPicture = null;
            this.GrdGST.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdGST.OutlineCol = -1;
            this.GrdGST.RowHeightMin = 22;
            this.GrdGST.Rows = 1;
            this.GrdGST.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.GrdGST.ShowCellLabels = true;
            this.GrdGST.Size = new System.Drawing.Size(1254, 378);
            this.GrdGST.StyleInfo = resources.GetString("GrdGST.StyleInfo");
            this.GrdGST.TabIndex = 7;
            this.GrdGST.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.GrdGST.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmGSTRRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1257, 480);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmGSTRRpt";
            this.Text = "GSTR";
            this.Load += new System.EventHandler(this.FrmGSTRRpt_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdGST)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.RadioButton RadMonth;
        private System.Windows.Forms.RadioButton RadDate;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbRptType;
        private System.Windows.Forms.DateTimePicker DtpToDt;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DtpFromDt;
        private System.Windows.Forms.Label lblStockDate;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnShow;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdGST;
        private System.Windows.Forms.CheckBox ChkGSTR;
    }
}