namespace SWOT_MFG
{
    partial class FrmProductionProcessCostReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmProductionProcessCostReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.LblToDt = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblFromDt = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.CmbShift = new System.Windows.Forms.ComboBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtMachineName = new System.Windows.Forms.TextBox();
            this.TxtMachineCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtWorkOrderNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtProcessCostDate = new System.Windows.Forms.TextBox();
            this.TxtProcessCost = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblMachineCode = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.ProdProcessCostReport = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.ProdProcessCostReport)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.TxtAccYear);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.LblToDt);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.LblFromDt);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.CmbShift);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtMachineName);
            this.groupBox1.Controls.Add(this.TxtMachineCode);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.TxtWorkOrderNo);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.TxtProcessCostDate);
            this.groupBox1.Controls.Add(this.TxtProcessCost);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.LblMachineCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1115, 92);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.Location = new System.Drawing.Point(912, 61);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(72, 20);
            this.TxtAccYear.TabIndex = 6840;
            this.TxtAccYear.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP2.Location = new System.Drawing.Point(795, 65);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(79, 20);
            this.DTP2.TabIndex = 6839;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            // 
            // LblToDt
            // 
            this.LblToDt.AutoSize = true;
            this.LblToDt.Location = new System.Drawing.Point(752, 68);
            this.LblToDt.Name = "LblToDt";
            this.LblToDt.Size = new System.Drawing.Size(37, 13);
            this.LblToDt.TabIndex = 6838;
            this.LblToDt.Text = "ToDt :";
            // 
            // DTP1
            // 
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTP1.Location = new System.Drawing.Point(795, 39);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(79, 20);
            this.DTP1.TabIndex = 6837;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // LblFromDt
            // 
            this.LblFromDt.AutoSize = true;
            this.LblFromDt.Location = new System.Drawing.Point(742, 42);
            this.LblFromDt.Name = "LblFromDt";
            this.LblFromDt.Size = new System.Drawing.Size(47, 13);
            this.LblFromDt.TabIndex = 6836;
            this.LblFromDt.Text = "FromDt :";
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(991, 50);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(85, 30);
            this.BtnExport.TabIndex = 6835;
            this.BtnExport.Text = "Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(895, 16);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(89, 30);
            this.BtnProcess.TabIndex = 6834;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackColor = System.Drawing.Color.White;
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(990, 16);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(88, 30);
            this.BtnRefresh.TabIndex = 6833;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // CmbShift
            // 
            this.CmbShift.FormattingEnabled = true;
            this.CmbShift.Location = new System.Drawing.Point(546, 65);
            this.CmbShift.Name = "CmbShift";
            this.CmbShift.Size = new System.Drawing.Size(99, 21);
            this.CmbShift.TabIndex = 6832;
            this.CmbShift.Visible = false;
            this.CmbShift.Enter += new System.EventHandler(this.CmbShift_Enter);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(506, 68);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(34, 13);
            this.label5.TabIndex = 6831;
            this.label5.Text = "Shift :";
            this.label5.Visible = false;
            // 
            // TxtMachineName
            // 
            this.TxtMachineName.Location = new System.Drawing.Point(193, 66);
            this.TxtMachineName.Name = "TxtMachineName";
            this.TxtMachineName.ReadOnly = true;
            this.TxtMachineName.Size = new System.Drawing.Size(199, 20);
            this.TxtMachineName.TabIndex = 6830;
            this.TxtMachineName.Visible = false;
            // 
            // TxtMachineCode
            // 
            this.TxtMachineCode.Location = new System.Drawing.Point(97, 66);
            this.TxtMachineCode.Name = "TxtMachineCode";
            this.TxtMachineCode.Size = new System.Drawing.Size(99, 20);
            this.TxtMachineCode.TabIndex = 6829;
            this.TxtMachineCode.Visible = false;
            this.TxtMachineCode.DoubleClick += new System.EventHandler(this.TxtMachineCode_DoubleClick);
            this.TxtMachineCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMachineCode_KeyDown);
            this.TxtMachineCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMachineCode_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(10, 69);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(79, 13);
            this.label4.TabIndex = 6828;
            this.label4.Text = "Machine Code:";
            this.label4.Visible = false;
            // 
            // TxtWorkOrderNo
            // 
            this.TxtWorkOrderNo.Location = new System.Drawing.Point(546, 40);
            this.TxtWorkOrderNo.Name = "TxtWorkOrderNo";
            this.TxtWorkOrderNo.Size = new System.Drawing.Size(187, 20);
            this.TxtWorkOrderNo.TabIndex = 6827;
            this.TxtWorkOrderNo.DoubleClick += new System.EventHandler(this.TxtWorkOrderNo_DoubleClick);
            this.TxtWorkOrderNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtWorkOrderNo_KeyDown);
            this.TxtWorkOrderNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtWorkOrderNo_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(458, 43);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(82, 13);
            this.label3.TabIndex = 6826;
            this.label3.Text = "WorkOrder No :";
            // 
            // TxtProcessCostDate
            // 
            this.TxtProcessCostDate.Location = new System.Drawing.Point(730, 13);
            this.TxtProcessCostDate.Name = "TxtProcessCostDate";
            this.TxtProcessCostDate.ReadOnly = true;
            this.TxtProcessCostDate.Size = new System.Drawing.Size(111, 20);
            this.TxtProcessCostDate.TabIndex = 6825;
            // 
            // TxtProcessCost
            // 
            this.TxtProcessCost.Location = new System.Drawing.Point(546, 13);
            this.TxtProcessCost.Name = "TxtProcessCost";
            this.TxtProcessCost.Size = new System.Drawing.Size(187, 20);
            this.TxtProcessCost.TabIndex = 6824;
            this.TxtProcessCost.DoubleClick += new System.EventHandler(this.TxtProcessCost_DoubleClick);
            this.TxtProcessCost.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProcessCost_KeyDown);
            this.TxtProcessCost.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProcessCost_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(418, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(122, 13);
            this.label1.TabIndex = 6823;
            this.label1.Text = "Production Process No :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.Location = new System.Drawing.Point(193, 40);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(199, 20);
            this.TxtItemName.TabIndex = 6822;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.Location = new System.Drawing.Point(97, 40);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.Size = new System.Drawing.Size(99, 20);
            this.TxtItemCode.TabIndex = 6821;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(28, 43);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(61, 13);
            this.label2.TabIndex = 6820;
            this.label2.Text = "Item Code :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.Location = new System.Drawing.Point(193, 13);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(199, 20);
            this.TxtLocationName.TabIndex = 6816;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.Location = new System.Drawing.Point(97, 13);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(99, 20);
            this.TxtLocationCode.TabIndex = 6815;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblMachineCode
            // 
            this.LblMachineCode.AutoSize = true;
            this.LblMachineCode.Location = new System.Drawing.Point(12, 16);
            this.LblMachineCode.Name = "LblMachineCode";
            this.LblMachineCode.Size = new System.Drawing.Size(82, 13);
            this.LblMachineCode.TabIndex = 6814;
            this.LblMachineCode.Text = "Location Code :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.ProdProcessCostReport);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.groupBox2.Location = new System.Drawing.Point(0, 96);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1115, 394);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // ProdProcessCostReport
            // 
            this.ProdProcessCostReport.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.ProdProcessCostReport.BackColor = System.Drawing.Color.White;
            this.ProdProcessCostReport.BackColorAlternate = System.Drawing.Color.Transparent;
            this.ProdProcessCostReport.BackColorFixed = System.Drawing.Color.LightBlue;
            this.ProdProcessCostReport.BackColorSel = System.Drawing.Color.OliveDrab;
            this.ProdProcessCostReport.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.ProdProcessCostReport.Cols = 13;
            this.ProdProcessCostReport.ColumnInfo = resources.GetString("ProdProcessCostReport.ColumnInfo");
            this.ProdProcessCostReport.FixedCols = 0;
            this.ProdProcessCostReport.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ProdProcessCostReport.ForeColor = System.Drawing.Color.Black;
            this.ProdProcessCostReport.ForeColorFixed = System.Drawing.Color.Black;
            this.ProdProcessCostReport.ForeColorSel = System.Drawing.Color.White;
            this.ProdProcessCostReport.GridColor = System.Drawing.Color.Silver;
            this.ProdProcessCostReport.GridColorFixed = System.Drawing.Color.Black;
            this.ProdProcessCostReport.Location = new System.Drawing.Point(6, 11);
            this.ProdProcessCostReport.Name = "ProdProcessCostReport";
            this.ProdProcessCostReport.NodeClosedPicture = null;
            this.ProdProcessCostReport.NodeOpenPicture = null;
            this.ProdProcessCostReport.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.ProdProcessCostReport.OutlineCol = 0;
            this.ProdProcessCostReport.Rows = 2;
            this.ProdProcessCostReport.Size = new System.Drawing.Size(1109, 383);
            this.ProdProcessCostReport.StyleInfo = resources.GetString("ProdProcessCostReport.StyleInfo");
            this.ProdProcessCostReport.TabIndex = 5;
            this.ProdProcessCostReport.Tree.Column = 0;
            this.ProdProcessCostReport.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.ProdProcessCostReport.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmProductionProcessCostReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1115, 490);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmProductionProcessCostReport";
            this.Text = "Production Process Cost ";
            this.Load += new System.EventHandler(this.FrmProductionProcessCostReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.ProdProcessCostReport)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblMachineCode;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtProcessCostDate;
        private System.Windows.Forms.TextBox TxtProcessCost;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtWorkOrderNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtMachineName;
        private System.Windows.Forms.TextBox TxtMachineCode;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox CmbShift;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic ProdProcessCostReport;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.Label LblToDt;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblFromDt;
        private System.Windows.Forms.TextBox TxtAccYear;

    }
}