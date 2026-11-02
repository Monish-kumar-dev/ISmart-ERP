namespace SWOT_MFG
{
    partial class OTAllocationRpt 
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(OTAllocationRpt));
            this.FlxGrdSalaryProcess = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.CmbCategory = new System.Windows.Forms.ComboBox();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblCategory = new System.Windows.Forms.Label();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.comboBox1 = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.LblSJobOrdNo = new System.Windows.Forms.Label();
            this.TxtsEmpCode = new System.Windows.Forms.TextBox();
            this.GrpBox1 = new System.Windows.Forms.GroupBox();
            this.TxtSempname = new System.Windows.Forms.TextBox();
            this.TxtsDeptName = new System.Windows.Forms.TextBox();
            this.label16 = new System.Windows.Forms.Label();
            this.TxtsDeptCode = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).BeginInit();
            this.GrpBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // FlxGrdSalaryProcess
            // 
            this.FlxGrdSalaryProcess.ColumnInfo = resources.GetString("FlxGrdSalaryProcess.ColumnInfo");
            this.FlxGrdSalaryProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdSalaryProcess.Location = new System.Drawing.Point(12, 104);
            this.FlxGrdSalaryProcess.Name = "FlxGrdSalaryProcess";
            this.FlxGrdSalaryProcess.Rows.DefaultSize = 20;
            this.FlxGrdSalaryProcess.Size = new System.Drawing.Size(1214, 399);
            this.FlxGrdSalaryProcess.StyleInfo = resources.GetString("FlxGrdSalaryProcess.StyleInfo");
            this.FlxGrdSalaryProcess.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdSalaryProcess.TabIndex = 4;
            this.FlxGrdSalaryProcess.Tag = "";
            this.FlxGrdSalaryProcess.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.ControlText;
            this.BtnProcess.Location = new System.Drawing.Point(789, 20);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 30);
            this.BtnProcess.TabIndex = 2;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // CmbCategory
            // 
            this.CmbCategory.BackColor = System.Drawing.SystemColors.Window;
            this.CmbCategory.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbCategory.FormattingEnabled = true;
            this.CmbCategory.Location = new System.Drawing.Point(105, 53);
            this.CmbCategory.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.CmbCategory.Name = "CmbCategory";
            this.CmbCategory.Size = new System.Drawing.Size(138, 23);
            this.CmbCategory.TabIndex = 70;
            this.CmbCategory.Tag = "S Location";
            this.CmbCategory.SelectedIndexChanged += new System.EventHandler(this.CmbCategory_SelectedIndexChanged);
            this.CmbCategory.Enter += new System.EventHandler(this.CmbCategory_Enter);
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(247, 55);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 71;
            this.LblS1.Text = "*";
            // 
            // LblCategory
            // 
            this.LblCategory.AutoSize = true;
            this.LblCategory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCategory.Location = new System.Drawing.Point(3, 57);
            this.LblCategory.Name = "LblCategory";
            this.LblCategory.Size = new System.Drawing.Size(97, 15);
            this.LblCategory.TabIndex = 40;
            this.LblCategory.Text = "Location Name :";
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(789, 56);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(93, 30);
            this.btnRefresh.TabIndex = 126;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(911, 19);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(140, 26);
            this.CmbPrint.TabIndex = 430;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1059, 17);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(93, 30);
            this.BtnExport.TabIndex = 431;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Location = new System.Drawing.Point(1059, 53);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(93, 29);
            this.button1.TabIndex = 432;
            this.button1.Text = "&Print";
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // comboBox1
            // 
            this.comboBox1.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.comboBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.comboBox1.FormattingEnabled = true;
            this.comboBox1.Items.AddRange(new object[] {
            "Detailed",
            "Cumulative"});
            this.comboBox1.Location = new System.Drawing.Point(105, 17);
            this.comboBox1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.comboBox1.Name = "comboBox1";
            this.comboBox1.Size = new System.Drawing.Size(138, 23);
            this.comboBox1.TabIndex = 436;
            this.comboBox1.Tag = "S Type";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(43, 21);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(58, 15);
            this.label2.TabIndex = 437;
            this.label2.Text = "OT Type :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(265, 20);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 438;
            this.LblFrom.Text = "From :";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(425, 20);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 439;
            this.LblTo.Text = "To :";
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(311, 18);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 440;
            this.TxtFrom.Tag = "D FromDate";
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(454, 18);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(85, 21);
            this.TxtTo.TabIndex = 441;
            this.TxtTo.Tag = "D ToDate";
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(382, 18);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 442;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(523, 18);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 443;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(549, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(15, 18);
            this.label1.TabIndex = 444;
            this.label1.Text = "*";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(405, 19);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(15, 18);
            this.label3.TabIndex = 445;
            this.label3.Text = "*";
            // 
            // LblSJobOrdNo
            // 
            this.LblSJobOrdNo.AutoSize = true;
            this.LblSJobOrdNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblSJobOrdNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSJobOrdNo.Location = new System.Drawing.Point(272, 59);
            this.LblSJobOrdNo.Name = "LblSJobOrdNo";
            this.LblSJobOrdNo.Size = new System.Drawing.Size(105, 15);
            this.LblSJobOrdNo.TabIndex = 447;
            this.LblSJobOrdNo.Text = "Employee Name :";
            // 
            // TxtsEmpCode
            // 
            this.TxtsEmpCode.AcceptsReturn = true;
            this.TxtsEmpCode.BackColor = System.Drawing.Color.White;
            this.TxtsEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsEmpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsEmpCode.Location = new System.Drawing.Point(381, 58);
            this.TxtsEmpCode.Name = "TxtsEmpCode";
            this.TxtsEmpCode.ReadOnly = true;
            this.TxtsEmpCode.Size = new System.Drawing.Size(121, 21);
            this.TxtsEmpCode.TabIndex = 446;
            this.TxtsEmpCode.Tag = "";
            // 
            // GrpBox1
            // 
            this.GrpBox1.Controls.Add(this.TxtSempname);
            this.GrpBox1.Controls.Add(this.TxtsDeptName);
            this.GrpBox1.Controls.Add(this.label16);
            this.GrpBox1.Controls.Add(this.TxtsEmpCode);
            this.GrpBox1.Controls.Add(this.LblSJobOrdNo);
            this.GrpBox1.Controls.Add(this.label3);
            this.GrpBox1.Controls.Add(this.label1);
            this.GrpBox1.Controls.Add(this.DTP6);
            this.GrpBox1.Controls.Add(this.DTP5);
            this.GrpBox1.Controls.Add(this.TxtTo);
            this.GrpBox1.Controls.Add(this.TxtFrom);
            this.GrpBox1.Controls.Add(this.LblTo);
            this.GrpBox1.Controls.Add(this.LblFrom);
            this.GrpBox1.Controls.Add(this.label2);
            this.GrpBox1.Controls.Add(this.comboBox1);
            this.GrpBox1.Controls.Add(this.button1);
            this.GrpBox1.Controls.Add(this.BtnExport);
            this.GrpBox1.Controls.Add(this.CmbPrint);
            this.GrpBox1.Controls.Add(this.btnRefresh);
            this.GrpBox1.Controls.Add(this.LblCategory);
            this.GrpBox1.Controls.Add(this.LblS1);
            this.GrpBox1.Controls.Add(this.CmbCategory);
            this.GrpBox1.Controls.Add(this.BtnProcess);
            this.GrpBox1.Controls.Add(this.TxtsDeptCode);
            this.GrpBox1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpBox1.Location = new System.Drawing.Point(12, 0);
            this.GrpBox1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpBox1.Name = "GrpBox1";
            this.GrpBox1.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpBox1.Size = new System.Drawing.Size(1214, 99);
            this.GrpBox1.TabIndex = 75;
            this.GrpBox1.TabStop = false;
            // 
            // TxtSempname
            // 
            this.TxtSempname.AcceptsReturn = true;
            this.TxtSempname.BackColor = System.Drawing.Color.White;
            this.TxtSempname.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSempname.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSempname.Location = new System.Drawing.Point(381, 58);
            this.TxtSempname.Name = "TxtSempname";
            this.TxtSempname.ReadOnly = true;
            this.TxtSempname.Size = new System.Drawing.Size(140, 21);
            this.TxtSempname.TabIndex = 451;
            this.TxtSempname.Tag = "";
            this.TxtSempname.DragDrop += new System.Windows.Forms.DragEventHandler(this.TxtSempname_DragDrop);
            this.TxtSempname.DoubleClick += new System.EventHandler(this.TxtSempname_DoubleClick);
            this.TxtSempname.Enter += new System.EventHandler(this.TxtSempname_Enter);
            this.TxtSempname.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSempname_KeyDown);
            this.TxtSempname.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSempname_KeyPress);
            this.TxtSempname.Leave += new System.EventHandler(this.TxtSempname_Leave);
            // 
            // TxtsDeptName
            // 
            this.TxtsDeptName.AcceptsReturn = true;
            this.TxtsDeptName.BackColor = System.Drawing.Color.White;
            this.TxtsDeptName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsDeptName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsDeptName.Location = new System.Drawing.Point(612, 58);
            this.TxtsDeptName.Name = "TxtsDeptName";
            this.TxtsDeptName.ReadOnly = true;
            this.TxtsDeptName.Size = new System.Drawing.Size(156, 21);
            this.TxtsDeptName.TabIndex = 448;
            this.TxtsDeptName.Tag = "";
            this.TxtsDeptName.DoubleClick += new System.EventHandler(this.TxtsDeptName_DoubleClick);
            this.TxtsDeptName.Enter += new System.EventHandler(this.TxtsDeptName_Enter);
            this.TxtsDeptName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtsDeptName_KeyDown);
            this.TxtsDeptName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtsDeptName_KeyPress);
            this.TxtsDeptName.Leave += new System.EventHandler(this.TxtsDeptName_Leave);
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label16.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label16.Location = new System.Drawing.Point(527, 60);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(81, 15);
            this.label16.TabIndex = 449;
            this.label16.Text = "Department  :";
            // 
            // TxtsDeptCode
            // 
            this.TxtsDeptCode.AcceptsReturn = true;
            this.TxtsDeptCode.BackColor = System.Drawing.Color.White;
            this.TxtsDeptCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsDeptCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsDeptCode.Location = new System.Drawing.Point(612, 58);
            this.TxtsDeptCode.Name = "TxtsDeptCode";
            this.TxtsDeptCode.ReadOnly = true;
            this.TxtsDeptCode.Size = new System.Drawing.Size(135, 21);
            this.TxtsDeptCode.TabIndex = 450;
            this.TxtsDeptCode.Tag = "";
            // 
            // OTAllocationRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1226, 504);
            this.Controls.Add(this.GrpBox1);
            this.Controls.Add(this.FlxGrdSalaryProcess);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "OTAllocationRpt";
            this.Text = "OT AllocationRpt";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.OTAllocationRpt_FormClosing);
            this.Load += new System.EventHandler(this.SalaryProcessRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdSalaryProcess)).EndInit();
            this.GrpBox1.ResumeLayout(false);
            this.GrpBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdSalaryProcess;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.ComboBox CmbCategory;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblCategory;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.ComboBox comboBox1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label LblSJobOrdNo;
        private System.Windows.Forms.TextBox TxtsEmpCode;
        private System.Windows.Forms.GroupBox GrpBox1;
        private System.Windows.Forms.TextBox TxtsDeptName;
        private System.Windows.Forms.Label label16;
        private System.Windows.Forms.TextBox TxtSempname;
        private System.Windows.Forms.TextBox TxtsDeptCode;
    }
}