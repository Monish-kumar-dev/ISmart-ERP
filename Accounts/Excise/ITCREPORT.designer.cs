namespace SWOT_MFG
{
    partial class ITCREPORT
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ITCREPORT));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.tabPage1 = new System.Windows.Forms.TabPage();
            this.GrdTable4 = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.tabPage2 = new System.Windows.Forms.TabPage();
            this.GrdTable5 = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.tabPage3 = new System.Windows.Forms.TabPage();
            this.GrdTableA = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.tabPage4 = new System.Windows.Forms.TabPage();
            this.GrdTable5C = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.BtnPrnt = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrm = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtGrnNo = new System.Windows.Forms.TextBox();
            this.cachedSlNoTTG1 = new ISmart.bin.Debug.Reports.CachedSlNoTTG();
            this.tabControl1.SuspendLayout();
            this.tabPage1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTable4)).BeginInit();
            this.tabPage2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTable5)).BeginInit();
            this.tabPage3.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTableA)).BeginInit();
            this.tabPage4.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTable5C)).BeginInit();
            this.groupBox3.SuspendLayout();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.tabPage1);
            this.tabControl1.Controls.Add(this.tabPage2);
            this.tabControl1.Controls.Add(this.tabPage3);
            this.tabControl1.Controls.Add(this.tabPage4);
            this.tabControl1.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.tabControl1.Location = new System.Drawing.Point(0, 72);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(1081, 417);
            this.tabControl1.TabIndex = 0;
            // 
            // tabPage1
            // 
            this.tabPage1.Controls.Add(this.GrdTable4);
            this.tabPage1.Location = new System.Drawing.Point(4, 22);
            this.tabPage1.Name = "tabPage1";
            this.tabPage1.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage1.Size = new System.Drawing.Size(1073, 391);
            this.tabPage1.TabIndex = 0;
            this.tabPage1.Text = "Table 4";
            this.tabPage1.UseVisualStyleBackColor = true;
            // 
            // GrdTable4
            // 
            this.GrdTable4.AllowFiltering = true;
            this.GrdTable4.BackColor = System.Drawing.Color.White;
            this.GrdTable4.BackColorAlternate = System.Drawing.Color.White;
            this.GrdTable4.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdTable4.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdTable4.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdTable4.Cols = 17;
            this.GrdTable4.ColumnInfo = resources.GetString("GrdTable4.ColumnInfo");
            this.GrdTable4.FixedCols = 0;
            this.GrdTable4.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdTable4.ForeColor = System.Drawing.Color.Black;
            this.GrdTable4.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdTable4.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdTable4.GridColor = System.Drawing.Color.LightGray;
            this.GrdTable4.GridColorFixed = System.Drawing.Color.Black;
            this.GrdTable4.Location = new System.Drawing.Point(6, 6);
            this.GrdTable4.Name = "GrdTable4";
            this.GrdTable4.NodeClosedPicture = null;
            this.GrdTable4.NodeOpenPicture = null;
            this.GrdTable4.OutlineCol = -1;
            this.GrdTable4.Rows = 2;
            this.GrdTable4.Size = new System.Drawing.Size(1061, 377);
            this.GrdTable4.StyleInfo = resources.GetString("GrdTable4.StyleInfo");
            this.GrdTable4.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdTable4.TabIndex = 429;
            this.GrdTable4.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdTable4.Click += new System.EventHandler(this.GrdInv_Click);
            // 
            // tabPage2
            // 
            this.tabPage2.Controls.Add(this.GrdTable5);
            this.tabPage2.Location = new System.Drawing.Point(4, 22);
            this.tabPage2.Name = "tabPage2";
            this.tabPage2.Padding = new System.Windows.Forms.Padding(3);
            this.tabPage2.Size = new System.Drawing.Size(1073, 391);
            this.tabPage2.TabIndex = 1;
            this.tabPage2.Text = "Table 5 A";
            this.tabPage2.UseVisualStyleBackColor = true;
            // 
            // GrdTable5
            // 
            this.GrdTable5.AllowFiltering = true;
            this.GrdTable5.BackColor = System.Drawing.Color.White;
            this.GrdTable5.BackColorAlternate = System.Drawing.Color.White;
            this.GrdTable5.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdTable5.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdTable5.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdTable5.Cols = 15;
            this.GrdTable5.ColumnInfo = resources.GetString("GrdTable5.ColumnInfo");
            this.GrdTable5.FixedCols = 0;
            this.GrdTable5.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdTable5.ForeColor = System.Drawing.Color.Black;
            this.GrdTable5.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdTable5.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdTable5.GridColor = System.Drawing.Color.LightGray;
            this.GrdTable5.GridColorFixed = System.Drawing.Color.Black;
            this.GrdTable5.Location = new System.Drawing.Point(6, 12);
            this.GrdTable5.Name = "GrdTable5";
            this.GrdTable5.NodeClosedPicture = null;
            this.GrdTable5.NodeOpenPicture = null;
            this.GrdTable5.OutlineCol = -1;
            this.GrdTable5.Rows = 2;
            this.GrdTable5.Size = new System.Drawing.Size(1059, 371);
            this.GrdTable5.StyleInfo = resources.GetString("GrdTable5.StyleInfo");
            this.GrdTable5.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdTable5.TabIndex = 430;
            this.GrdTable5.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // tabPage3
            // 
            this.tabPage3.Controls.Add(this.GrdTableA);
            this.tabPage3.Location = new System.Drawing.Point(4, 22);
            this.tabPage3.Name = "tabPage3";
            this.tabPage3.Size = new System.Drawing.Size(1073, 391);
            this.tabPage3.TabIndex = 2;
            this.tabPage3.Text = "Table 5 B";
            this.tabPage3.UseVisualStyleBackColor = true;
            // 
            // GrdTableA
            // 
            this.GrdTableA.AllowFiltering = true;
            this.GrdTableA.BackColor = System.Drawing.Color.White;
            this.GrdTableA.BackColorAlternate = System.Drawing.Color.White;
            this.GrdTableA.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdTableA.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdTableA.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdTableA.Cols = 15;
            this.GrdTableA.ColumnInfo = resources.GetString("GrdTableA.ColumnInfo");
            this.GrdTableA.FixedCols = 0;
            this.GrdTableA.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdTableA.ForeColor = System.Drawing.Color.Black;
            this.GrdTableA.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdTableA.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdTableA.GridColor = System.Drawing.Color.LightGray;
            this.GrdTableA.GridColorFixed = System.Drawing.Color.Black;
            this.GrdTableA.Location = new System.Drawing.Point(6, 12);
            this.GrdTableA.Name = "GrdTableA";
            this.GrdTableA.NodeClosedPicture = null;
            this.GrdTableA.NodeOpenPicture = null;
            this.GrdTableA.OutlineCol = -1;
            this.GrdTableA.Rows = 2;
            this.GrdTableA.Size = new System.Drawing.Size(1059, 371);
            this.GrdTableA.StyleInfo = resources.GetString("GrdTableA.StyleInfo");
            this.GrdTableA.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdTableA.TabIndex = 431;
            this.GrdTableA.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // tabPage4
            // 
            this.tabPage4.Controls.Add(this.GrdTable5C);
            this.tabPage4.Location = new System.Drawing.Point(4, 22);
            this.tabPage4.Name = "tabPage4";
            this.tabPage4.Size = new System.Drawing.Size(1073, 391);
            this.tabPage4.TabIndex = 3;
            this.tabPage4.Text = "Table 5 C";
            this.tabPage4.UseVisualStyleBackColor = true;
            // 
            // GrdTable5C
            // 
            this.GrdTable5C.AllowFiltering = true;
            this.GrdTable5C.BackColor = System.Drawing.Color.White;
            this.GrdTable5C.BackColorAlternate = System.Drawing.Color.White;
            this.GrdTable5C.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdTable5C.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdTable5C.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdTable5C.Cols = 15;
            this.GrdTable5C.ColumnInfo = resources.GetString("GrdTable5C.ColumnInfo");
            this.GrdTable5C.FixedCols = 0;
            this.GrdTable5C.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdTable5C.ForeColor = System.Drawing.Color.Black;
            this.GrdTable5C.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdTable5C.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdTable5C.GridColor = System.Drawing.Color.LightGray;
            this.GrdTable5C.GridColorFixed = System.Drawing.Color.Black;
            this.GrdTable5C.Location = new System.Drawing.Point(6, 12);
            this.GrdTable5C.Name = "GrdTable5C";
            this.GrdTable5C.NodeClosedPicture = null;
            this.GrdTable5C.NodeOpenPicture = null;
            this.GrdTable5C.OutlineCol = -1;
            this.GrdTable5C.Rows = 2;
            this.GrdTable5C.Size = new System.Drawing.Size(1059, 371);
            this.GrdTable5C.StyleInfo = resources.GetString("GrdTable5C.StyleInfo");
            this.GrdTable5C.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdTable5C.TabIndex = 432;
            this.GrdTable5C.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.BtnPrnt);
            this.groupBox3.Controls.Add(this.BtnExport);
            this.groupBox3.Controls.Add(this.BtnRefresh);
            this.groupBox3.Controls.Add(this.BtnProcess);
            this.groupBox3.Controls.Add(this.LblTo);
            this.groupBox3.Controls.Add(this.LblFrm);
            this.groupBox3.Controls.Add(this.DTP2);
            this.groupBox3.Controls.Add(this.DTP1);
            this.groupBox3.Controls.Add(this.TxtTo);
            this.groupBox3.Controls.Add(this.TxtFrom);
            this.groupBox3.Controls.Add(this.label2);
            this.groupBox3.Controls.Add(this.TxtGrnNo);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox3.Location = new System.Drawing.Point(0, 0);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(1081, 67);
            this.groupBox3.TabIndex = 433;
            this.groupBox3.TabStop = false;
            // 
            // BtnPrnt
            // 
            this.BtnPrnt.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrnt.Location = new System.Drawing.Point(976, 21);
            this.BtnPrnt.Name = "BtnPrnt";
            this.BtnPrnt.Size = new System.Drawing.Size(75, 23);
            this.BtnPrnt.TabIndex = 31;
            this.BtnPrnt.Text = "&Print";
            this.BtnPrnt.UseVisualStyleBackColor = true;
            this.BtnPrnt.Click += new System.EventHandler(this.BtnPrnt_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.Location = new System.Drawing.Point(890, 21);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 23);
            this.BtnExport.TabIndex = 30;
            this.BtnExport.Text = "&Export To ";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Location = new System.Drawing.Point(804, 21);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 23);
            this.BtnRefresh.TabIndex = 29;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(716, 21);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 23);
            this.BtnProcess.TabIndex = 28;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Location = new System.Drawing.Point(524, 24);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(55, 13);
            this.LblTo.TabIndex = 27;
            this.LblTo.Text = "To Date  :";
            // 
            // LblFrm
            // 
            this.LblFrm.AutoSize = true;
            this.LblFrm.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblFrm.Location = new System.Drawing.Point(342, 25);
            this.LblFrm.Name = "LblFrm";
            this.LblFrm.Size = new System.Drawing.Size(62, 13);
            this.LblFrm.TabIndex = 26;
            this.LblFrm.Text = "From Date :";
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(662, 22);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 20);
            this.DTP2.TabIndex = 25;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(495, 23);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 24;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Location = new System.Drawing.Point(583, 22);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(96, 20);
            this.TxtTo.TabIndex = 23;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Location = new System.Drawing.Point(408, 23);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(105, 20);
            this.TxtFrom.TabIndex = 22;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(39, 28);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(54, 13);
            this.label2.TabIndex = 21;
            this.label2.Text = "GRN No :";
            this.label2.Click += new System.EventHandler(this.label2_Click);
            // 
            // TxtGrnNo
            // 
            this.TxtGrnNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrnNo.Location = new System.Drawing.Point(99, 25);
            this.TxtGrnNo.Name = "TxtGrnNo";
            this.TxtGrnNo.Size = new System.Drawing.Size(201, 20);
            this.TxtGrnNo.TabIndex = 20;
            this.TxtGrnNo.TextChanged += new System.EventHandler(this.TxtGrnNo_TextChanged);
            this.TxtGrnNo.DoubleClick += new System.EventHandler(this.TxtGrnNo_DoubleClick);
            this.TxtGrnNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGrnNo_KeyDown);
            this.TxtGrnNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGrnNo_KeyPress);
            // 
            // ITCREPORT
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1081, 489);
            this.Controls.Add(this.groupBox3);
            this.Controls.Add(this.tabControl1);
            this.Name = "ITCREPORT";
            this.Text = "ITCREPORT";
            this.Load += new System.EventHandler(this.ITCREPORT_Load);
            this.tabControl1.ResumeLayout(false);
            this.tabPage1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdTable4)).EndInit();
            this.tabPage2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdTable5)).EndInit();
            this.tabPage3.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdTableA)).EndInit();
            this.tabPage4.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdTable5C)).EndInit();
            this.groupBox3.ResumeLayout(false);
            this.groupBox3.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage tabPage1;
        private System.Windows.Forms.TabPage tabPage2;
        private System.Windows.Forms.TabPage tabPage3;
        private System.Windows.Forms.TabPage tabPage4;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdTable4;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdTable5;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdTableA;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdTable5C;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtGrnNo;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrm;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Button BtnPrnt;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private ISmart.bin.Debug.Reports.CachedSlNoTTG cachedSlNoTTG1;
    }
}