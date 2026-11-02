namespace SWOT_MFG
{
    partial class FrmOEEReportNew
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOEEReportNew));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblToDt = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFromDt = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.txtYr = new System.Windows.Forms.TextBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.LblMonth = new System.Windows.Forms.Label();
            this.Cmbmonth = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtMachineName = new System.Windows.Forms.TextBox();
            this.TxtMachineCode = new System.Windows.Forms.TextBox();
            this.LblMachineCode = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.ProdOEE = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.ProdOEE)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.LblToDt);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblFromDt);
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.txtYr);
            this.groupBox1.Controls.Add(this.LblYear);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.LblMonth);
            this.groupBox1.Controls.Add(this.Cmbmonth);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtMachineName);
            this.groupBox1.Controls.Add(this.TxtMachineCode);
            this.groupBox1.Controls.Add(this.LblMachineCode);
            this.groupBox1.Location = new System.Drawing.Point(-1, 1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(872, 102);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(200, 69);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(79, 20);
            this.DTP2.TabIndex = 6825;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // LblToDt
            // 
            this.LblToDt.AutoSize = true;
            this.LblToDt.Location = new System.Drawing.Point(157, 72);
            this.LblToDt.Name = "LblToDt";
            this.LblToDt.Size = new System.Drawing.Size(37, 13);
            this.LblToDt.TabIndex = 6824;
            this.LblToDt.Text = "ToDt :";
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(57, 69);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(79, 20);
            this.DTP1.TabIndex = 6823;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // LblFromDt
            // 
            this.LblFromDt.AutoSize = true;
            this.LblFromDt.Location = new System.Drawing.Point(4, 72);
            this.LblFromDt.Name = "LblFromDt";
            this.LblFromDt.Size = new System.Drawing.Size(47, 13);
            this.LblFromDt.TabIndex = 6822;
            this.LblFromDt.Text = "FromDt :";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Month Wise",
            "Day Wise"});
            this.CmbType.Location = new System.Drawing.Point(57, 13);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(138, 21);
            this.CmbType.TabIndex = 6821;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(14, 13);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(37, 13);
            this.label2.TabIndex = 6820;
            this.label2.Text = "Type :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(672, 13);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(89, 30);
            this.BtnProcess.TabIndex = 6819;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(770, 47);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(85, 30);
            this.BtnExport.TabIndex = 6818;
            this.BtnExport.Text = "Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(767, 13);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(88, 30);
            this.BtnRefresh.TabIndex = 6817;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // txtYr
            // 
            this.txtYr.Location = new System.Drawing.Point(699, 54);
            this.txtYr.Name = "txtYr";
            this.txtYr.Size = new System.Drawing.Size(39, 20);
            this.txtYr.TabIndex = 6816;
            this.txtYr.Visible = false;
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Location = new System.Drawing.Point(260, 42);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(35, 13);
            this.LblYear.TabIndex = 6815;
            this.LblYear.Text = "Year :";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Location = new System.Drawing.Point(301, 40);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(92, 20);
            this.TxtAccYear.TabIndex = 6814;
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Location = new System.Drawing.Point(8, 42);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(43, 13);
            this.LblMonth.TabIndex = 6813;
            this.LblMonth.Text = "Month :";
            // 
            // Cmbmonth
            // 
            this.Cmbmonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.Cmbmonth.FormattingEnabled = true;
            this.Cmbmonth.Items.AddRange(new object[] {
            "January",
            "February",
            "March",
            "April",
            "May",
            "June",
            "July",
            "August",
            "September",
            "October",
            "November",
            "December"});
            this.Cmbmonth.Location = new System.Drawing.Point(57, 40);
            this.Cmbmonth.Name = "Cmbmonth";
            this.Cmbmonth.Size = new System.Drawing.Size(138, 21);
            this.Cmbmonth.TabIndex = 6812;
            this.Cmbmonth.SelectedIndexChanged += new System.EventHandler(this.Cmbmonth_SelectedIndexChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(602, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(55, 13);
            this.label1.TabIndex = 6811;
            this.label1.Text = "* Press F1";
            // 
            // TxtMachineName
            // 
            this.TxtMachineName.Location = new System.Drawing.Point(397, 13);
            this.TxtMachineName.Name = "TxtMachineName";
            this.TxtMachineName.ReadOnly = true;
            this.TxtMachineName.Size = new System.Drawing.Size(199, 20);
            this.TxtMachineName.TabIndex = 6810;
            // 
            // TxtMachineCode
            // 
            this.TxtMachineCode.Location = new System.Drawing.Point(301, 13);
            this.TxtMachineCode.Name = "TxtMachineCode";
            this.TxtMachineCode.Size = new System.Drawing.Size(99, 20);
            this.TxtMachineCode.TabIndex = 6809;
            this.TxtMachineCode.DoubleClick += new System.EventHandler(this.TxtMachineCode_DoubleClick);
            this.TxtMachineCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMachineCode_KeyDown);
            this.TxtMachineCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMachineCode_KeyPress);
            // 
            // LblMachineCode
            // 
            this.LblMachineCode.AutoSize = true;
            this.LblMachineCode.Location = new System.Drawing.Point(216, 16);
            this.LblMachineCode.Name = "LblMachineCode";
            this.LblMachineCode.Size = new System.Drawing.Size(79, 13);
            this.LblMachineCode.TabIndex = 6808;
            this.LblMachineCode.Text = "Machine Code:";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.ProdOEE);
            this.groupBox2.Location = new System.Drawing.Point(-1, 102);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(872, 412);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // ProdOEE
            // 
            this.ProdOEE.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.ProdOEE.BackColor = System.Drawing.Color.White;
            this.ProdOEE.BackColorAlternate = System.Drawing.Color.Transparent;
            this.ProdOEE.BackColorFixed = System.Drawing.Color.LightBlue;
            this.ProdOEE.BackColorSel = System.Drawing.Color.OliveDrab;
            this.ProdOEE.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.ProdOEE.Cols = 13;
            this.ProdOEE.ColumnInfo = resources.GetString("ProdOEE.ColumnInfo");
            this.ProdOEE.FixedCols = 0;
            this.ProdOEE.FixedRows = 2;
            this.ProdOEE.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ProdOEE.ForeColor = System.Drawing.Color.Black;
            this.ProdOEE.ForeColorFixed = System.Drawing.Color.Black;
            this.ProdOEE.ForeColorSel = System.Drawing.Color.White;
            this.ProdOEE.GridColor = System.Drawing.Color.Silver;
            this.ProdOEE.GridColorFixed = System.Drawing.Color.Black;
            this.ProdOEE.Location = new System.Drawing.Point(0, 19);
            this.ProdOEE.Name = "ProdOEE";
            this.ProdOEE.NodeClosedPicture = null;
            this.ProdOEE.NodeOpenPicture = null;
            this.ProdOEE.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.ProdOEE.OutlineCol = 0;
            this.ProdOEE.Rows = 2;
            this.ProdOEE.Size = new System.Drawing.Size(872, 393);
            this.ProdOEE.StyleInfo = resources.GetString("ProdOEE.StyleInfo");
            this.ProdOEE.TabIndex = 4;
            this.ProdOEE.Tree.Column = 0;
            this.ProdOEE.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.ProdOEE.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmOEEReportNew
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(878, 514);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOEEReportNew";
            this.Text = "OEE Report";
            this.Load += new System.EventHandler(this.FrmOEEReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.ProdOEE)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtMachineName;
        private System.Windows.Forms.TextBox TxtMachineCode;
        private System.Windows.Forms.Label LblMachineCode;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.ComboBox Cmbmonth;
        private System.Windows.Forms.TextBox txtYr;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic ProdOEE;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblToDt;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFromDt;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label2;
    }
}