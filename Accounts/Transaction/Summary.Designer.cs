namespace SWOT_MFG
{
    partial class Summary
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
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtCustcde = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtCustomerName = new System.Windows.Forms.TextBox();
            this.CmpReportType = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtCustomerCode = new System.Windows.Forms.TextBox();
            this.BtnPrnt = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrm = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtReceipt = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.FlxGrdIn = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdIn)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.TxtCustcde);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtCustomerName);
            this.groupBox1.Controls.Add(this.CmpReportType);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtCustomerCode);
            this.groupBox1.Controls.Add(this.BtnPrnt);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.LblTo);
            this.groupBox1.Controls.Add(this.LblFrm);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtReceipt);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(986, 84);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // TxtCustcde
            // 
            this.TxtCustcde.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustcde.Location = new System.Drawing.Point(465, 56);
            this.TxtCustcde.Name = "TxtCustcde";
            this.TxtCustcde.Size = new System.Drawing.Size(77, 20);
            this.TxtCustcde.TabIndex = 26;
            this.TxtCustcde.DoubleClick += new System.EventHandler(this.TxtCustcde_DoubleClick);
            this.TxtCustcde.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustcde_KeyDown);
            this.TxtCustcde.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustcde_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(399, 60);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(60, 13);
            this.label4.TabIndex = 25;
            this.label4.Text = "Customer  :";
            // 
            // TxtCustomerName
            // 
            this.TxtCustomerName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerName.Location = new System.Drawing.Point(541, 56);
            this.TxtCustomerName.Name = "TxtCustomerName";
            this.TxtCustomerName.Size = new System.Drawing.Size(209, 20);
            this.TxtCustomerName.TabIndex = 24;
            // 
            // CmpReportType
            // 
            this.CmpReportType.FormattingEnabled = true;
            this.CmpReportType.Items.AddRange(new object[] {
            "Summary",
            "Detailed"});
            this.CmpReportType.Location = new System.Drawing.Point(933, 56);
            this.CmpReportType.Name = "CmpReportType";
            this.CmpReportType.Size = new System.Drawing.Size(205, 21);
            this.CmpReportType.TabIndex = 23;
            this.CmpReportType.Visible = false;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(986, 61);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(72, 13);
            this.label3.TabIndex = 22;
            this.label3.Text = "Report Type :";
            this.label3.Visible = false;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(91, 56);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(52, 13);
            this.label2.TabIndex = 20;
            this.label2.Text = "Part No  :";
            // 
            // TxtCustomerCode
            // 
            this.TxtCustomerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerCode.Location = new System.Drawing.Point(149, 54);
            this.TxtCustomerCode.Name = "TxtCustomerCode";
            this.TxtCustomerCode.Size = new System.Drawing.Size(209, 20);
            this.TxtCustomerCode.TabIndex = 19;
            this.TxtCustomerCode.DoubleClick += new System.EventHandler(this.TxtCustomerCode_DoubleClick);
            this.TxtCustomerCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustomerCode_KeyDown);
            this.TxtCustomerCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustomerCode_KeyPress);
            // 
            // BtnPrnt
            // 
            this.BtnPrnt.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrnt.Location = new System.Drawing.Point(905, 24);
            this.BtnPrnt.Name = "BtnPrnt";
            this.BtnPrnt.Size = new System.Drawing.Size(75, 23);
            this.BtnPrnt.TabIndex = 18;
            this.BtnPrnt.Text = "&Print";
            this.BtnPrnt.UseVisualStyleBackColor = false;
            this.BtnPrnt.Click += new System.EventHandler(this.BtnPrnt_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.Location = new System.Drawing.Point(819, 24);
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
            this.BtnRefresh.Location = new System.Drawing.Point(733, 24);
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
            this.BtnProcess.Location = new System.Drawing.Point(645, 24);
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
            this.label1.Location = new System.Drawing.Point(100, 26);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(43, 13);
            this.label1.TabIndex = 9;
            this.label1.Text = "Bill No :";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Location = new System.Drawing.Point(987, 56);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(55, 13);
            this.LblTo.TabIndex = 8;
            this.LblTo.Text = "To Date  :";
            this.LblTo.Visible = false;
            // 
            // LblFrm
            // 
            this.LblFrm.AutoSize = true;
            this.LblFrm.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblFrm.Location = new System.Drawing.Point(391, 26);
            this.LblFrm.Name = "LblFrm";
            this.LblFrm.Size = new System.Drawing.Size(68, 13);
            this.LblFrm.TabIndex = 7;
            this.LblFrm.Text = "As On Date :";
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(1040, 61);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(18, 20);
            this.DTP2.TabIndex = 6;
            this.DTP2.Visible = false;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(548, 24);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 20);
            this.DTP1.TabIndex = 5;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtReceipt
            // 
            this.TxtReceipt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtReceipt.Location = new System.Drawing.Point(149, 23);
            this.TxtReceipt.Name = "TxtReceipt";
            this.TxtReceipt.Size = new System.Drawing.Size(209, 20);
            this.TxtReceipt.TabIndex = 2;
            this.TxtReceipt.DoubleClick += new System.EventHandler(this.TxtReceipt_DoubleClick);
            this.TxtReceipt.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtReceipt_KeyDown);
            this.TxtReceipt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtReceipt_KeyPress);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Location = new System.Drawing.Point(962, 54);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(96, 20);
            this.TxtTo.TabIndex = 1;
            this.TxtTo.Visible = false;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Location = new System.Drawing.Point(461, 24);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(105, 20);
            this.TxtFrom.TabIndex = 0;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.FlxGrdIn);
            this.groupBox2.Location = new System.Drawing.Point(0, 84);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(986, 474);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // FlxGrdIn
            // 
            this.FlxGrdIn.AllowFiltering = true;
            this.FlxGrdIn.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.FlxGrdIn.AutoSearch = C1.Win.C1FlexGrid.AutoSearchEnum.FromTop;
            this.FlxGrdIn.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.FlxGrdIn.Cols = 1;
            this.FlxGrdIn.ColumnInfo = "1,0,0,0,0,95,Columns:0{AllowSorting:False;}\t";
            this.FlxGrdIn.Dock = System.Windows.Forms.DockStyle.Fill;
            this.FlxGrdIn.FixedCols = 0;
            this.FlxGrdIn.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxGrdIn.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.FlxGrdIn.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxGrdIn.Location = new System.Drawing.Point(3, 16);
            this.FlxGrdIn.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeFree;
            this.FlxGrdIn.Name = "FlxGrdIn";
            this.FlxGrdIn.NodeClosedPicture = null;
            this.FlxGrdIn.NodeOpenPicture = null;
            this.FlxGrdIn.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.FlxGrdIn.OutlineCol = -1;
            this.FlxGrdIn.RowHeightMin = 23;
            this.FlxGrdIn.Rows = 1;
            this.FlxGrdIn.SelectionMode = C1.Win.C1FlexGrid.Classic.SelModeSettings.flexSelectionByRow;
            this.FlxGrdIn.ShowCellLabels = true;
            this.FlxGrdIn.Size = new System.Drawing.Size(980, 455);
            this.FlxGrdIn.TabIndex = 431;
            this.FlxGrdIn.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.FlxGrdIn.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // Summary
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(991, 558);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "Summary";
            this.Tag = "OutStanding Over Dues ";
            this.Text = "OutStanding Over-Dues ";
            this.Load += new System.EventHandler(this.SC_IncomingGST_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdIn)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Button BtnPrnt;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrm;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtReceipt;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic FlxGrdIn;
        private System.Windows.Forms.ComboBox CmpReportType;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtCustomerCode;
        private System.Windows.Forms.TextBox TxtCustcde;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtCustomerName;
    }
}