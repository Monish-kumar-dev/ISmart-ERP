namespace SWOT_MFG
{
    partial class CaliEntryReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(CaliEntryReport));
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.GrdCaliEntryRpt = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblHp = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.TxtName = new System.Windows.Forms.TextBox();
            this.TxtCode = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCaliEntryRpt)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(624, 45);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
            this.BtnRefresh.TabIndex = 9;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(624, 12);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
            this.BtnProcess.TabIndex = 8;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(725, 45);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 30);
            this.BtnPrint.TabIndex = 11;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(725, 12);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 30);
            this.BtnExport.TabIndex = 10;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(75, 16);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.Size = new System.Drawing.Size(113, 22);
            this.TxtLocationCode.TabIndex = 257;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(11, 20);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(61, 14);
            this.LblEntryNo.TabIndex = 258;
            this.LblEntryNo.Text = "Location  :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.LightGray;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(182, 16);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(164, 22);
            this.TxtLocationName.TabIndex = 259;
            this.TxtLocationName.Tag = "";
            // 
            // GrdCaliEntryRpt
            // 
            this.GrdCaliEntryRpt.BackColor = System.Drawing.Color.LightGray;
            this.GrdCaliEntryRpt.ColumnInfo = resources.GetString("GrdCaliEntryRpt.ColumnInfo");
            this.GrdCaliEntryRpt.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdCaliEntryRpt.Location = new System.Drawing.Point(12, 81);
            this.GrdCaliEntryRpt.Name = "GrdCaliEntryRpt";
            this.GrdCaliEntryRpt.Rows.Count = 1;
            this.GrdCaliEntryRpt.Rows.DefaultSize = 19;
            this.GrdCaliEntryRpt.Size = new System.Drawing.Size(1010, 368);
            this.GrdCaliEntryRpt.StyleInfo = resources.GetString("GrdCaliEntryRpt.StyleInfo");
            this.GrdCaliEntryRpt.TabIndex = 260;
            this.GrdCaliEntryRpt.Click += new System.EventHandler(this.GrdCaliEntryRpt_Click);
            // 
            // LblHp
            // 
            this.LblHp.AutoSize = true;
            this.LblHp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp.ForeColor = System.Drawing.Color.Blue;
            this.LblHp.Location = new System.Drawing.Point(359, 19);
            this.LblHp.Name = "LblHp";
            this.LblHp.Size = new System.Drawing.Size(58, 15);
            this.LblHp.TabIndex = 262;
            this.LblHp.Text = "Press F1 ";
            this.LblHp.Visible = false;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "CalibrationSummary",
            "CalibrationAlert"});
            this.CmbType.Location = new System.Drawing.Point(433, 16);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(121, 21);
            this.CmbType.TabIndex = 264;
            // 
            // TxtName
            // 
            this.TxtName.BackColor = System.Drawing.Color.LightGray;
            this.TxtName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtName.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtName.Location = new System.Drawing.Point(182, 44);
            this.TxtName.Name = "TxtName";
            this.TxtName.ReadOnly = true;
            this.TxtName.Size = new System.Drawing.Size(164, 22);
            this.TxtName.TabIndex = 269;
            this.TxtName.Tag = "";
            // 
            // TxtCode
            // 
            this.TxtCode.BackColor = System.Drawing.Color.White;
            this.TxtCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCode.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCode.Location = new System.Drawing.Point(75, 44);
            this.TxtCode.Name = "TxtCode";
            this.TxtCode.Size = new System.Drawing.Size(113, 22);
            this.TxtCode.TabIndex = 267;
            this.TxtCode.Tag = "";
            this.TxtCode.DoubleClick += new System.EventHandler(this.TxtCode_DoubleClick);
            this.TxtCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCode_KeyDown);
            this.TxtCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCode_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(30, 48);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(40, 14);
            this.label1.TabIndex = 268;
            this.label1.Text = "Code :";
            // 
            // CaliEntryReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1034, 461);
            this.Controls.Add(this.TxtName);
            this.Controls.Add(this.TxtCode);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.LblHp);
            this.Controls.Add(this.GrdCaliEntryRpt);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.LblEntryNo);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.BtnRefresh);
            this.Controls.Add(this.BtnProcess);
            this.Name = "CaliEntryReport";
            this.Text = "Calibration ";
            ((System.ComponentModel.ISupportInitialize)(this.GrdCaliEntryRpt)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.TextBox TxtLocationName;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCaliEntryRpt;
        private System.Windows.Forms.Label LblHp;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.TextBox TxtName;
        private System.Windows.Forms.TextBox TxtCode;
        private System.Windows.Forms.Label label1;
    }
}