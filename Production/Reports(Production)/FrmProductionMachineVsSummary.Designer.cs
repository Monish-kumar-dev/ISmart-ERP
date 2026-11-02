namespace SWOT_MFG
{
    partial class FrmProductionMachineVsSummary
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductionMachineVsSummary));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.CmbType1 = new System.Windows.Forms.ComboBox();
            this.CmbType = new System.Windows.Forms.Label();
            this.ChkIdleSummary = new System.Windows.Forms.CheckBox();
            this.LblIdleSummary = new System.Windows.Forms.Label();
            this.ChlIdleHours = new System.Windows.Forms.CheckBox();
            this.LblIdleHours = new System.Windows.Forms.Label();
            this.txtYr = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.LblYear = new System.Windows.Forms.Label();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.LblMonth = new System.Windows.Forms.Label();
            this.Cmbmonth = new System.Windows.Forms.ComboBox();
            this.TxtMachineName = new System.Windows.Forms.TextBox();
            this.TxtMachineCode = new System.Windows.Forms.TextBox();
            this.LblMachineCode = new System.Windows.Forms.Label();
            this.ProdMacVsSum = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.ProdMacVsSum)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.CmbType1);
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Controls.Add(this.ChkIdleSummary);
            this.groupBox1.Controls.Add(this.LblIdleSummary);
            this.groupBox1.Controls.Add(this.ChlIdleHours);
            this.groupBox1.Controls.Add(this.LblIdleHours);
            this.groupBox1.Controls.Add(this.txtYr);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.LblYear);
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.LblMonth);
            this.groupBox1.Controls.Add(this.Cmbmonth);
            this.groupBox1.Controls.Add(this.TxtMachineName);
            this.groupBox1.Controls.Add(this.TxtMachineCode);
            this.groupBox1.Controls.Add(this.LblMachineCode);
            this.groupBox1.Location = new System.Drawing.Point(1, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(817, 88);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // CmbType1
            // 
            this.CmbType1.FormattingEnabled = true;
            this.CmbType1.Items.AddRange(new object[] {
            "Production Machine Vs Summary",
            "Idle Hours",
            "Idle Hours Summary"});
            this.CmbType1.Location = new System.Drawing.Point(443, 54);
            this.CmbType1.Name = "CmbType1";
            this.CmbType1.Size = new System.Drawing.Size(121, 21);
            this.CmbType1.TabIndex = 6814;
            // 
            // CmbType
            // 
            this.CmbType.AutoSize = true;
            this.CmbType.Location = new System.Drawing.Point(397, 57);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(40, 13);
            this.CmbType.TabIndex = 6813;
            this.CmbType.Text = "Type  :";
            // 
            // ChkIdleSummary
            // 
            this.ChkIdleSummary.AutoSize = true;
            this.ChkIdleSummary.Location = new System.Drawing.Point(742, 41);
            this.ChkIdleSummary.Name = "ChkIdleSummary";
            this.ChkIdleSummary.Size = new System.Drawing.Size(15, 14);
            this.ChkIdleSummary.TabIndex = 6812;
            this.ChkIdleSummary.UseVisualStyleBackColor = true;
            this.ChkIdleSummary.Visible = false;
            this.ChkIdleSummary.CheckedChanged += new System.EventHandler(this.ChkIdleSummary_CheckedChanged);
            // 
            // LblIdleSummary
            // 
            this.LblIdleSummary.AutoSize = true;
            this.LblIdleSummary.Location = new System.Drawing.Point(629, 42);
            this.LblIdleSummary.Name = "LblIdleSummary";
            this.LblIdleSummary.Size = new System.Drawing.Size(107, 13);
            this.LblIdleSummary.TabIndex = 6811;
            this.LblIdleSummary.Text = "Idle Hours Summary :";
            this.LblIdleSummary.Visible = false;
            // 
            // ChlIdleHours
            // 
            this.ChlIdleHours.AutoSize = true;
            this.ChlIdleHours.Location = new System.Drawing.Point(679, 61);
            this.ChlIdleHours.Name = "ChlIdleHours";
            this.ChlIdleHours.Size = new System.Drawing.Size(15, 14);
            this.ChlIdleHours.TabIndex = 6810;
            this.ChlIdleHours.UseVisualStyleBackColor = true;
            this.ChlIdleHours.Visible = false;
            this.ChlIdleHours.CheckedChanged += new System.EventHandler(this.ChlIdleHours_CheckedChanged);
            // 
            // LblIdleHours
            // 
            this.LblIdleHours.AutoSize = true;
            this.LblIdleHours.Location = new System.Drawing.Point(612, 61);
            this.LblIdleHours.Name = "LblIdleHours";
            this.LblIdleHours.Size = new System.Drawing.Size(61, 13);
            this.LblIdleHours.TabIndex = 6809;
            this.LblIdleHours.Text = "IdleHours  :";
            this.LblIdleHours.Visible = false;
            // 
            // txtYr
            // 
            this.txtYr.Location = new System.Drawing.Point(742, 54);
            this.txtYr.Name = "txtYr";
            this.txtYr.Size = new System.Drawing.Size(39, 20);
            this.txtYr.TabIndex = 6808;
            this.txtYr.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(397, 21);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(55, 13);
            this.label1.TabIndex = 6807;
            this.label1.Text = "* Press F1";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(507, 11);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(89, 30);
            this.BtnProcess.TabIndex = 6806;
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
            this.BtnExport.Location = new System.Drawing.Point(696, 11);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(85, 30);
            this.BtnExport.TabIndex = 6805;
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
            this.BtnRefresh.Location = new System.Drawing.Point(602, 11);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(88, 30);
            this.BtnRefresh.TabIndex = 6804;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Location = new System.Drawing.Point(258, 56);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(35, 13);
            this.LblYear.TabIndex = 6803;
            this.LblYear.Text = "Year :";
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Location = new System.Drawing.Point(299, 54);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.Size = new System.Drawing.Size(92, 20);
            this.TxtAccYear.TabIndex = 6802;
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Location = new System.Drawing.Point(47, 56);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(43, 13);
            this.LblMonth.TabIndex = 6801;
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
            this.Cmbmonth.Location = new System.Drawing.Point(96, 53);
            this.Cmbmonth.Name = "Cmbmonth";
            this.Cmbmonth.Size = new System.Drawing.Size(138, 21);
            this.Cmbmonth.TabIndex = 6800;
            this.Cmbmonth.SelectedIndexChanged += new System.EventHandler(this.Cmbmonth_SelectedIndexChanged);
            // 
            // TxtMachineName
            // 
            this.TxtMachineName.Location = new System.Drawing.Point(192, 18);
            this.TxtMachineName.Name = "TxtMachineName";
            this.TxtMachineName.ReadOnly = true;
            this.TxtMachineName.Size = new System.Drawing.Size(199, 20);
            this.TxtMachineName.TabIndex = 2;
            // 
            // TxtMachineCode
            // 
            this.TxtMachineCode.Location = new System.Drawing.Point(96, 18);
            this.TxtMachineCode.Name = "TxtMachineCode";
            this.TxtMachineCode.Size = new System.Drawing.Size(99, 20);
            this.TxtMachineCode.TabIndex = 1;
            this.TxtMachineCode.DoubleClick += new System.EventHandler(this.TxtMachineCode_DoubleClick);
            this.TxtMachineCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMachineCode_KeyDown);
            this.TxtMachineCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMachineCode_KeyPress);
            // 
            // LblMachineCode
            // 
            this.LblMachineCode.AutoSize = true;
            this.LblMachineCode.Location = new System.Drawing.Point(11, 21);
            this.LblMachineCode.Name = "LblMachineCode";
            this.LblMachineCode.Size = new System.Drawing.Size(79, 13);
            this.LblMachineCode.TabIndex = 0;
            this.LblMachineCode.Text = "Machine Code:";
            // 
            // ProdMacVsSum
            // 
            this.ProdMacVsSum.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.ProdMacVsSum.BackColor = System.Drawing.Color.White;
            this.ProdMacVsSum.BackColorAlternate = System.Drawing.Color.Transparent;
            this.ProdMacVsSum.BackColorFixed = System.Drawing.Color.LightBlue;
            this.ProdMacVsSum.BackColorSel = System.Drawing.Color.OliveDrab;
            this.ProdMacVsSum.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.ProdMacVsSum.Cols = 14;
            this.ProdMacVsSum.ColumnInfo = resources.GetString("ProdMacVsSum.ColumnInfo");
            this.ProdMacVsSum.FixedCols = 0;
            this.ProdMacVsSum.FixedRows = 2;
            this.ProdMacVsSum.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ProdMacVsSum.ForeColor = System.Drawing.Color.Black;
            this.ProdMacVsSum.ForeColorFixed = System.Drawing.Color.Black;
            this.ProdMacVsSum.ForeColorSel = System.Drawing.Color.White;
            this.ProdMacVsSum.GridColor = System.Drawing.Color.Silver;
            this.ProdMacVsSum.GridColorFixed = System.Drawing.Color.Black;
            this.ProdMacVsSum.Location = new System.Drawing.Point(1, 97);
            this.ProdMacVsSum.Name = "ProdMacVsSum";
            this.ProdMacVsSum.NodeClosedPicture = null;
            this.ProdMacVsSum.NodeOpenPicture = null;
            this.ProdMacVsSum.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.ProdMacVsSum.OutlineCol = 0;
            this.ProdMacVsSum.Rows = 2;
            this.ProdMacVsSum.Size = new System.Drawing.Size(817, 392);
            this.ProdMacVsSum.StyleInfo = resources.GetString("ProdMacVsSum.StyleInfo");
            this.ProdMacVsSum.TabIndex = 3;
            this.ProdMacVsSum.Tree.Column = 0;
            this.ProdMacVsSum.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.ProdMacVsSum.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmProductionMachineVsSummary
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(823, 488);
            this.Controls.Add(this.ProdMacVsSum);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductionMachineVsSummary";
            this.Tag = "Machine Vs Summary ";
            this.Text = "Machine Vs Summary ";
            this.Load += new System.EventHandler(this.FrmProductionMachineVsSummary_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.ProdMacVsSum)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label LblMachineCode;
        private System.Windows.Forms.TextBox TxtMachineName;
        private System.Windows.Forms.TextBox TxtMachineCode;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.ComboBox Cmbmonth;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Label label1;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic ProdMacVsSum;
        private System.Windows.Forms.TextBox txtYr;
        private System.Windows.Forms.CheckBox ChlIdleHours;
        private System.Windows.Forms.Label LblIdleHours;
        private System.Windows.Forms.CheckBox ChkIdleSummary;
        private System.Windows.Forms.Label LblIdleSummary;
        private System.Windows.Forms.ComboBox CmbType1;
        private System.Windows.Forms.Label CmbType;
    }
}