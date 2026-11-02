namespace SWOT_MFG
{
    partial class FrmMaintenanceScheduleConfirmationReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMaintenanceScheduleConfirmationReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.lblMonth = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.label12 = new System.Windows.Forms.Label();
            this.TxtMainName = new System.Windows.Forms.TextBox();
            this.label13 = new System.Windows.Forms.Label();
            this.TxtMainCode = new System.Windows.Forms.TextBox();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.GrdSalesSummary = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSalesSummary)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Controls.Add(this.lblMonth);
            this.groupBox1.Controls.Add(this.TxtItemName);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtItemCode);
            this.groupBox1.Controls.Add(this.label12);
            this.groupBox1.Controls.Add(this.TxtMainName);
            this.groupBox1.Controls.Add(this.label13);
            this.groupBox1.Controls.Add(this.TxtMainCode);
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.label7);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Location = new System.Drawing.Point(1, -3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1213, 76);
            this.groupBox1.TabIndex = 124141;
            this.groupBox1.TabStop = false;
            // 
            // CmbType
            // 
            this.CmbType.BackColor = System.Drawing.SystemColors.Window;
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbType.FormattingEnabled = true;
            this.CmbType.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.CmbType.Items.AddRange(new object[] {
            "Daily",
            "Weekly",
            "Monthly",
            "Quarterly",
            "Halferly",
            "Yearly"});
            this.CmbType.Location = new System.Drawing.Point(546, 45);
            this.CmbType.Margin = new System.Windows.Forms.Padding(4);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(141, 23);
            this.CmbType.TabIndex = 124210;
            this.CmbType.Tag = "";
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // lblMonth
            // 
            this.lblMonth.AutoSize = true;
            this.lblMonth.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblMonth.Location = new System.Drawing.Point(504, 48);
            this.lblMonth.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.lblMonth.Name = "lblMonth";
            this.lblMonth.Size = new System.Drawing.Size(39, 15);
            this.lblMonth.TabIndex = 124211;
            this.lblMonth.Text = "Type :";
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Location = new System.Drawing.Point(205, 45);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(192, 20);
            this.TxtItemName.TabIndex = 124209;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label1.ForeColor = System.Drawing.Color.Black;
            this.label1.Location = new System.Drawing.Point(53, 47);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(69, 15);
            this.label1.TabIndex = 124208;
            this.label1.Text = "Item Code :";
            this.label1.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Location = new System.Drawing.Point(125, 45);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(81, 20);
            this.TxtItemCode.TabIndex = 124207;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick_1);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown_1);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress_1);
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label12.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label12.ForeColor = System.Drawing.Color.Blue;
            this.label12.Location = new System.Drawing.Point(821, 19);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(58, 15);
            this.label12.TabIndex = 124206;
            this.label12.Text = "Press F1 ";
            this.label12.Visible = false;
            // 
            // TxtMainName
            // 
            this.TxtMainName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtMainName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainName.Location = new System.Drawing.Point(628, 19);
            this.TxtMainName.Name = "TxtMainName";
            this.TxtMainName.ReadOnly = true;
            this.TxtMainName.Size = new System.Drawing.Size(190, 20);
            this.TxtMainName.TabIndex = 124203;
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label13.ForeColor = System.Drawing.Color.Black;
            this.label13.Location = new System.Drawing.Point(467, 21);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(76, 15);
            this.label13.TabIndex = 124205;
            this.label13.Text = "Main Code  :";
            this.label13.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // TxtMainCode
            // 
            this.TxtMainCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtMainCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtMainCode.Location = new System.Drawing.Point(546, 19);
            this.TxtMainCode.Name = "TxtMainCode";
            this.TxtMainCode.ReadOnly = true;
            this.TxtMainCode.Size = new System.Drawing.Size(83, 20);
            this.TxtMainCode.TabIndex = 124204;
            this.TxtMainCode.DoubleClick += new System.EventHandler(this.TxtMainGroupCode_DoubleClick);
            this.TxtMainCode.Enter += new System.EventHandler(this.TxtMainGroupCode_Enter);
            this.TxtMainCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMainGroupCode_KeyDown);
            this.TxtMainCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMainGroupCode_KeyPress);
            this.TxtMainCode.Leave += new System.EventHandler(this.TxtMainGroupCode_Leave);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(400, 19);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(58, 15);
            this.label6.TabIndex = 124194;
            this.label6.Text = "Press F1 ";
            this.label6.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Location = new System.Drawing.Point(205, 19);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(192, 20);
            this.TxtLocationName.TabIndex = 124191;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.label7.ForeColor = System.Drawing.Color.Black;
            this.label7.Location = new System.Drawing.Point(30, 21);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(92, 15);
            this.label7.TabIndex = 124193;
            this.label7.Text = "Location Code :";
            this.label7.TextAlign = System.Drawing.ContentAlignment.TopRight;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Location = new System.Drawing.Point(125, 19);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(81, 20);
            this.TxtLocationCode.TabIndex = 124192;
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick_1);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown_1);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress_1);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(998, 15);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(76, 34);
            this.BtnExport.TabIndex = 124186;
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
            this.BtnRefresh.Location = new System.Drawing.Point(1076, 15);
            this.BtnRefresh.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(80, 34);
            this.BtnRefresh.TabIndex = 124185;
            this.BtnRefresh.Text = "Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = false;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(920, 15);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(76, 34);
            this.BtnProcess.TabIndex = 124184;
            this.BtnProcess.Text = "Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // GrdSalesSummary
            // 
            this.GrdSalesSummary.AllowEditing = false;
            this.GrdSalesSummary.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Rows;
            this.GrdSalesSummary.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.GrdSalesSummary.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdSalesSummary.AutoResize = true;
            this.GrdSalesSummary.BackColor = System.Drawing.Color.White;
            this.GrdSalesSummary.ColumnInfo = resources.GetString("GrdSalesSummary.ColumnInfo");
            this.GrdSalesSummary.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdSalesSummary.ForeColor = System.Drawing.Color.Black;
            this.GrdSalesSummary.Location = new System.Drawing.Point(4, 79);
            this.GrdSalesSummary.Name = "GrdSalesSummary";
            this.GrdSalesSummary.Rows.Count = 1;
            this.GrdSalesSummary.Rows.DefaultSize = 19;
            this.GrdSalesSummary.Size = new System.Drawing.Size(1210, 422);
            this.GrdSalesSummary.StyleInfo = resources.GetString("GrdSalesSummary.StyleInfo");
            this.GrdSalesSummary.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSalesSummary.TabIndex = 124142;
            // 
            // FrmMaintenanceScheduleConfirmationReport
            // 
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1219, 504);
            this.Controls.Add(this.GrdSalesSummary);
            this.Controls.Add(this.groupBox1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMaintenanceScheduleConfirmationReport";
            this.Text = "Maintenance Schedule Confirmation ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMaintenanceScheduleConfirmationReport_FormClosing_1);
            this.Load += new System.EventHandler(this.FrmMaintenanceScheduleConfirmationReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSalesSummary)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSalesSummary;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.TextBox TxtMainName;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.TextBox TxtMainCode;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label lblMonth;
    }
}