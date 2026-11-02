namespace SWOT_MFG
{
    partial class FrmRFQReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmRFQReport));
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GridRFQReport = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.TxtPartCode = new System.Windows.Forms.TextBox();
            this.TxtPartName = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnRfs = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnPrnt = new System.Windows.Forms.Button();
            this.TxtLocCode = new System.Windows.Forms.TextBox();
            this.TxtLocName = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbSelect = new System.Windows.Forms.ComboBox();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GridRFQReport)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox2
            // 
            this.groupBox2.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox2.Controls.Add(this.GridRFQReport);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox2.Location = new System.Drawing.Point(0, 82);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(944, 391);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GridRFQReport
            // 
            this.GridRFQReport.AllowEditing = false;
            this.GridRFQReport.BackColor = System.Drawing.Color.White;
            this.GridRFQReport.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.Light3D;
            this.GridRFQReport.ColumnInfo = resources.GetString("GridRFQReport.ColumnInfo");
            this.GridRFQReport.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GridRFQReport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GridRFQReport.ForeColor = System.Drawing.Color.Black;
            this.GridRFQReport.Location = new System.Drawing.Point(3, 16);
            this.GridRFQReport.Name = "GridRFQReport";
            this.GridRFQReport.Rows.Count = 1;
            this.GridRFQReport.Rows.DefaultSize = 20;
            this.GridRFQReport.Size = new System.Drawing.Size(938, 372);
            this.GridRFQReport.StyleInfo = resources.GetString("GridRFQReport.StyleInfo");
            this.GridRFQReport.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GridRFQReport.TabIndex = 446;
            // 
            // TxtPartCode
            // 
            this.TxtPartCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartCode.Location = new System.Drawing.Point(113, 52);
            this.TxtPartCode.Name = "TxtPartCode";
            this.TxtPartCode.Size = new System.Drawing.Size(82, 20);
            this.TxtPartCode.TabIndex = 19;
            this.TxtPartCode.DoubleClick += new System.EventHandler(this.TxtPartCode_DoubleClick);
            this.TxtPartCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartCode_KeyDown);
            this.TxtPartCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartCode_KeyPress);
            // 
            // TxtPartName
            // 
            this.TxtPartName.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtPartName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartName.Enabled = false;
            this.TxtPartName.Location = new System.Drawing.Point(193, 52);
            this.TxtPartName.Name = "TxtPartName";
            this.TxtPartName.Size = new System.Drawing.Size(188, 20);
            this.TxtPartName.TabIndex = 20;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.ForeColor = System.Drawing.SystemColors.HotTrack;
            this.label2.Location = new System.Drawing.Point(48, 54);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(60, 13);
            this.label2.TabIndex = 22;
            this.label2.Text = "Part Code :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.HotTrack;
            this.BtnProcess.Location = new System.Drawing.Point(713, 19);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(86, 23);
            this.BtnProcess.TabIndex = 23;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnRfs
            // 
            this.BtnRfs.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnRfs.ForeColor = System.Drawing.SystemColors.HotTrack;
            this.BtnRfs.Location = new System.Drawing.Point(713, 49);
            this.BtnRfs.Name = "BtnRfs";
            this.BtnRfs.Size = new System.Drawing.Size(86, 23);
            this.BtnRfs.TabIndex = 24;
            this.BtnRfs.Text = "&Refresh";
            this.BtnRfs.UseVisualStyleBackColor = true;
            this.BtnRfs.Click += new System.EventHandler(this.BtnRfs_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.ForeColor = System.Drawing.SystemColors.HotTrack;
            this.BtnExport.Location = new System.Drawing.Point(814, 19);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(86, 23);
            this.BtnExport.TabIndex = 25;
            this.BtnExport.Text = "Export &To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnPrnt
            // 
            this.BtnPrnt.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnPrnt.ForeColor = System.Drawing.SystemColors.HotTrack;
            this.BtnPrnt.Location = new System.Drawing.Point(814, 49);
            this.BtnPrnt.Name = "BtnPrnt";
            this.BtnPrnt.Size = new System.Drawing.Size(86, 23);
            this.BtnPrnt.TabIndex = 26;
            this.BtnPrnt.Text = "&Print";
            this.BtnPrnt.UseVisualStyleBackColor = true;
            this.BtnPrnt.Click += new System.EventHandler(this.BtnPrnt_Click);
            // 
            // TxtLocCode
            // 
            this.TxtLocCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocCode.Location = new System.Drawing.Point(113, 21);
            this.TxtLocCode.Name = "TxtLocCode";
            this.TxtLocCode.Size = new System.Drawing.Size(82, 20);
            this.TxtLocCode.TabIndex = 31;
            this.TxtLocCode.DoubleClick += new System.EventHandler(this.TxtLocCode_DoubleClick);
            this.TxtLocCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocCode_KeyDown);
            this.TxtLocCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocCode_KeyPress);
            // 
            // TxtLocName
            // 
            this.TxtLocName.BackColor = System.Drawing.Color.Gainsboro;
            this.TxtLocName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocName.Enabled = false;
            this.TxtLocName.Location = new System.Drawing.Point(193, 21);
            this.TxtLocName.Name = "TxtLocName";
            this.TxtLocName.Size = new System.Drawing.Size(188, 20);
            this.TxtLocName.TabIndex = 32;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.ForeColor = System.Drawing.SystemColors.HotTrack;
            this.label5.Location = new System.Drawing.Point(26, 24);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(82, 13);
            this.label5.TabIndex = 33;
            this.label5.Text = "Location Code :";
            // 
            // groupBox1
            // 
            this.groupBox1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.CmbSelect);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtLocName);
            this.groupBox1.Controls.Add(this.TxtLocCode);
            this.groupBox1.Controls.Add(this.BtnPrnt);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRfs);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.TxtPartName);
            this.groupBox1.Controls.Add(this.TxtPartCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(944, 82);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.ForeColor = System.Drawing.SystemColors.HotTrack;
            this.label1.Location = new System.Drawing.Point(422, 24);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(72, 13);
            this.label1.TabIndex = 36;
            this.label1.Text = "Report Type :";
            // 
            // CmbSelect
            // 
            this.CmbSelect.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSelect.FormattingEnabled = true;
            this.CmbSelect.Items.AddRange(new object[] {
            "Master Price List",
            "No Feasibility",
            "Approved PriceMaster",
            "UnApproved PriceMaster"});
            this.CmbSelect.Location = new System.Drawing.Point(498, 21);
            this.CmbSelect.Name = "CmbSelect";
            this.CmbSelect.Size = new System.Drawing.Size(134, 21);
            this.CmbSelect.TabIndex = 34;
            // 
            // FrmRFQReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(944, 473);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmRFQReport";
            this.Text = "RFQ  Report";
            this.Load += new System.EventHandler(this.FrmRFQReport_Load);
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GridRFQReport)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TextBox TxtPartCode;
        private System.Windows.Forms.TextBox TxtPartName;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnRfs;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnPrnt;
        private System.Windows.Forms.TextBox TxtLocCode;
        private System.Windows.Forms.TextBox TxtLocName;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1FlexGrid.C1FlexGrid GridRFQReport;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbSelect;
    }
}