namespace SWOT_MFG
{
    partial class FrmSupplierGrnSummary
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSupplierGrnSummary));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.cmbType = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.CmpReportType = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.BtnPrnt = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrm = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtCode = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.FlxGrdSupGrn = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtGrnNo = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtLocation = new System.Windows.Forms.TextBox();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSupGrn)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtLocation);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtGrnNo);
            this.groupBox1.Controls.Add(this.cmbType);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.CmpReportType);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.BtnPrnt);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.LblTo);
            this.groupBox1.Controls.Add(this.LblFrm);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtCode);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1131, 119);
            this.groupBox1.TabIndex = 1;
            this.groupBox1.TabStop = false;
            // 
            // cmbType
            // 
            this.cmbType.FormattingEnabled = true;
            this.cmbType.Items.AddRange(new object[] {
            "Item-Wise",
            "Bill-Wise"});
            this.cmbType.Location = new System.Drawing.Point(429, 51);
            this.cmbType.Name = "cmbType";
            this.cmbType.Size = new System.Drawing.Size(105, 21);
            this.cmbType.TabIndex = 27;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(388, 54);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(37, 13);
            this.label2.TabIndex = 26;
            this.label2.Text = "Type :";
            // 
            // CmpReportType
            // 
            this.CmpReportType.FormattingEnabled = true;
            this.CmpReportType.Items.AddRange(new object[] {
            "Supplier",
            "SubContractor"});
            this.CmpReportType.Location = new System.Drawing.Point(134, 48);
            this.CmpReportType.Name = "CmpReportType";
            this.CmpReportType.Size = new System.Drawing.Size(205, 21);
            this.CmpReportType.TabIndex = 25;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(62, 52);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(64, 13);
            this.label3.TabIndex = 24;
            this.label3.Text = "Party Type :";
            // 
            // BtnPrnt
            // 
            this.BtnPrnt.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrnt.Location = new System.Drawing.Point(1004, 19);
            this.BtnPrnt.Name = "BtnPrnt";
            this.BtnPrnt.Size = new System.Drawing.Size(75, 23);
            this.BtnPrnt.TabIndex = 18;
            this.BtnPrnt.Text = "&Print";
            this.BtnPrnt.UseVisualStyleBackColor = true;
            this.BtnPrnt.Click += new System.EventHandler(this.BtnPrnt_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.Location = new System.Drawing.Point(918, 19);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 23);
            this.BtnExport.TabIndex = 17;
            this.BtnExport.Text = "&Export To ";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Location = new System.Drawing.Point(832, 19);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 23);
            this.BtnRefresh.TabIndex = 16;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(744, 19);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 23);
            this.BtnProcess.TabIndex = 15;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(61, 85);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(65, 13);
            this.label1.TabIndex = 9;
            this.label1.Text = "Party Code :";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Location = new System.Drawing.Point(545, 20);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(55, 13);
            this.LblTo.TabIndex = 8;
            this.LblTo.Text = "To Date  :";
            // 
            // LblFrm
            // 
            this.LblFrm.AutoSize = true;
            this.LblFrm.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblFrm.Location = new System.Drawing.Point(363, 21);
            this.LblFrm.Name = "LblFrm";
            this.LblFrm.Size = new System.Drawing.Size(62, 13);
            this.LblFrm.TabIndex = 7;
            this.LblFrm.Text = "From Date :";
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(683, 18);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 20);
            this.DTP2.TabIndex = 6;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(516, 19);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 5;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtCode
            // 
            this.TxtCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCode.Location = new System.Drawing.Point(134, 83);
            this.TxtCode.Name = "TxtCode";
            this.TxtCode.Size = new System.Drawing.Size(205, 20);
            this.TxtCode.TabIndex = 2;
            this.TxtCode.DoubleClick += new System.EventHandler(this.TxtCode_DoubleClick);
            this.TxtCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCode_KeyDown);
            this.TxtCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCode_KeyPress);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Location = new System.Drawing.Point(604, 18);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(96, 20);
            this.TxtTo.TabIndex = 1;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Location = new System.Drawing.Point(429, 19);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(105, 20);
            this.TxtFrom.TabIndex = 0;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            // 
            // FlxGrdSupGrn
            // 
            this.FlxGrdSupGrn.AllowFiltering = true;
            this.FlxGrdSupGrn.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.FlxGrdSupGrn.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.FlxGrdSupGrn.BackColorBkg = System.Drawing.SystemColors.Window;
            this.FlxGrdSupGrn.BackColorFixed = System.Drawing.Color.LemonChiffon;
            this.FlxGrdSupGrn.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdSupGrn.Cols = 1;
            this.FlxGrdSupGrn.ColumnInfo = "1,0,0,0,0,95,Columns:0{AllowSorting:False;}\t";
            this.FlxGrdSupGrn.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxGrdSupGrn.FixedCols = 0;
            this.FlxGrdSupGrn.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlxGrdSupGrn.GridColor = System.Drawing.Color.Silver;
            this.FlxGrdSupGrn.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxGrdSupGrn.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdSupGrn.Location = new System.Drawing.Point(0, 119);
            this.FlxGrdSupGrn.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeFree;
            this.FlxGrdSupGrn.Name = "FlxGrdSupGrn";
            this.FlxGrdSupGrn.NodeClosedPicture = null;
            this.FlxGrdSupGrn.NodeOpenPicture = null;
            this.FlxGrdSupGrn.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlxGrdSupGrn.OutlineCol = -1;
            this.FlxGrdSupGrn.RowHeightMin = 23;
            this.FlxGrdSupGrn.Rows = 1;
            this.FlxGrdSupGrn.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.FlxGrdSupGrn.ShowCellLabels = true;
            this.FlxGrdSupGrn.Size = new System.Drawing.Size(1131, 370);
            this.FlxGrdSupGrn.StyleInfo = resources.GetString("FlxGrdSupGrn.StyleInfo");
            this.FlxGrdSupGrn.TabIndex = 432;
            this.FlxGrdSupGrn.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlxGrdSupGrn.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(562, 56);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(47, 13);
            this.label4.TabIndex = 29;
            this.label4.Text = "Grn No :";
            // 
            // TxtGrnNo
            // 
            this.TxtGrnNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGrnNo.Location = new System.Drawing.Point(614, 54);
            this.TxtGrnNo.Name = "TxtGrnNo";
            this.TxtGrnNo.Size = new System.Drawing.Size(205, 20);
            this.TxtGrnNo.TabIndex = 28;
            this.TxtGrnNo.DoubleClick += new System.EventHandler(this.TxtGrnNo_DoubleClick);
            this.TxtGrnNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGrnNo_KeyDown);
            this.TxtGrnNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGrnNo_KeyPress);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(49, 20);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(82, 13);
            this.label5.TabIndex = 31;
            this.label5.Text = "Location Code :";
            // 
            // TxtLocation
            // 
            this.TxtLocation.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocation.Location = new System.Drawing.Point(134, 18);
            this.TxtLocation.Name = "TxtLocation";
            this.TxtLocation.Size = new System.Drawing.Size(205, 20);
            this.TxtLocation.TabIndex = 30;
            this.TxtLocation.DoubleClick += new System.EventHandler(this.TxtLocation_DoubleClick);
            this.TxtLocation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocation_KeyDown);
            this.TxtLocation.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocation_KeyPress);
            // 
            // FrmSupplierGrnSummary
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1131, 489);
            this.Controls.Add(this.FlxGrdSupGrn);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSupplierGrnSummary";
            this.Text = "GRN Summary With Bill Date";
            this.Load += new System.EventHandler(this.FrmSupplierGrnSummary_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSupGrn)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button BtnPrnt;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrm;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtCode;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxGrdSupGrn;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox cmbType;
        private System.Windows.Forms.ComboBox CmpReportType;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtGrnNo;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtLocation;
    }
}