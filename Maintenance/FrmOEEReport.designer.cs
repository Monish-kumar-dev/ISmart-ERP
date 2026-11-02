namespace SWOT_MFG
{
    partial class FrmOEEReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOEEReport));
            this.GrdSummary = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.CmbFromMonth = new System.Windows.Forms.ComboBox();
            this.TxtFromYear = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.button2 = new System.Windows.Forms.Button();
            this.TxtMachineCode = new System.Windows.Forms.TextBox();
            this.TxtMachineName = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrdSummary
            // 
            this.GrdSummary.AllowEditing = false;
            this.GrdSummary.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdSummary.BackColor = System.Drawing.Color.White;
            this.GrdSummary.ColumnInfo = resources.GetString("GrdSummary.ColumnInfo");
            this.GrdSummary.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSummary.Location = new System.Drawing.Point(3, 16);
            this.GrdSummary.Name = "GrdSummary";
            this.GrdSummary.Rows.Count = 1;
            this.GrdSummary.Rows.DefaultSize = 20;
            this.GrdSummary.Size = new System.Drawing.Size(1064, 392);
            this.GrdSummary.StyleInfo = resources.GetString("GrdSummary.StyleInfo");
            this.GrdSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSummary.TabIndex = 445;
            // 
            // CmbFromMonth
            // 
            this.CmbFromMonth.BackColor = System.Drawing.SystemColors.Window;
            this.CmbFromMonth.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbFromMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbFromMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbFromMonth.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbFromMonth.Items.AddRange(new object[] {
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun",
            "Jul",
            "Aug",
            "Sep",
            "Oct",
            "Nov",
            "Dec"});
            this.CmbFromMonth.Location = new System.Drawing.Point(127, 14);
            this.CmbFromMonth.Margin = new System.Windows.Forms.Padding(4);
            this.CmbFromMonth.Name = "CmbFromMonth";
            this.CmbFromMonth.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbFromMonth.Size = new System.Drawing.Size(79, 23);
            this.CmbFromMonth.TabIndex = 6842;
            this.CmbFromMonth.Tag = "S Month";
            this.CmbFromMonth.SelectedIndexChanged += new System.EventHandler(this.CmbFromMonth_SelectedIndexChanged);
            // 
            // TxtFromYear
            // 
            this.TxtFromYear.BackColor = System.Drawing.Color.White;
            this.TxtFromYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromYear.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtFromYear.Location = new System.Drawing.Point(210, 14);
            this.TxtFromYear.MaxLength = 4;
            this.TxtFromYear.Name = "TxtFromYear";
            this.TxtFromYear.Size = new System.Drawing.Size(72, 21);
            this.TxtFromYear.TabIndex = 6841;
            this.TxtFromYear.Tag = "S Year";
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(39, 16);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(87, 15);
            this.label7.TabIndex = 6840;
            this.label7.Text = "Month && Year :";
            // 
            // button2
            // 
            this.button2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.button2.Location = new System.Drawing.Point(819, 14);
            this.button2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(93, 28);
            this.button2.TabIndex = 6843;
            this.button2.Text = "P&rocess";
            this.button2.UseVisualStyleBackColor = true;
            this.button2.Click += new System.EventHandler(this.button2_Click);
            // 
            // TxtMachineCode
            // 
            this.TxtMachineCode.BackColor = System.Drawing.Color.White;
            this.TxtMachineCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMachineCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMachineCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtMachineCode.Location = new System.Drawing.Point(360, 14);
            this.TxtMachineCode.MaxLength = 4;
            this.TxtMachineCode.Name = "TxtMachineCode";
            this.TxtMachineCode.ReadOnly = true;
            this.TxtMachineCode.Size = new System.Drawing.Size(117, 21);
            this.TxtMachineCode.TabIndex = 6846;
            this.TxtMachineCode.Tag = "S Machine Code";
            this.TxtMachineCode.DoubleClick += new System.EventHandler(this.TxtMachineCode_DoubleClick);
            this.TxtMachineCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMachineCode_KeyDown);
            this.TxtMachineCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMachineCode_KeyPress);
            // 
            // TxtMachineName
            // 
            this.TxtMachineName.BackColor = System.Drawing.Color.White;
            this.TxtMachineName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMachineName.Enabled = false;
            this.TxtMachineName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtMachineName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtMachineName.Location = new System.Drawing.Point(476, 14);
            this.TxtMachineName.MaxLength = 4;
            this.TxtMachineName.Name = "TxtMachineName";
            this.TxtMachineName.ReadOnly = true;
            this.TxtMachineName.Size = new System.Drawing.Size(293, 21);
            this.TxtMachineName.TabIndex = 6847;
            this.TxtMachineName.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(298, 15);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(61, 15);
            this.label1.TabIndex = 6848;
            this.label1.Text = "Machine :";
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(958, 14);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 6845;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(916, 14);
            this.button1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(38, 28);
            this.button1.TabIndex = 6844;
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtFromYear);
            this.groupBox1.Controls.Add(this.TxtMachineName);
            this.groupBox1.Controls.Add(this.CmbFromMonth);
            this.groupBox1.Controls.Add(this.TxtMachineCode);
            this.groupBox1.Controls.Add(this.button2);
            this.groupBox1.Controls.Add(this.BtnExcelExport);
            this.groupBox1.Controls.Add(this.button1);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1070, 52);
            this.groupBox1.TabIndex = 6849;
            this.groupBox1.TabStop = false;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdSummary);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 52);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1070, 411);
            this.groupBox2.TabIndex = 6850;
            this.groupBox2.TabStop = false;
            // 
            // FrmOEEReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1070, 463);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmOEEReport";
            this.Tag = "OEE Report";
            this.Text = "Overall Equipment Efficiency ";
            this.Load += new System.EventHandler(this.FrmOEEReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSummary)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdSummary;
        public System.Windows.Forms.ComboBox CmbFromMonth;
        private System.Windows.Forms.TextBox TxtFromYear;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button button2;
        private System.Windows.Forms.TextBox TxtMachineCode;
        private System.Windows.Forms.TextBox TxtMachineName;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
    }
}