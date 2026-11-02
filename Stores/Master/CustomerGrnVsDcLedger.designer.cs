namespace SWOT_MFG
{
    partial class CustomerGrnVsDcLedger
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(CustomerGrnVsDcLedger));
            this.txtScName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.txtScCode = new System.Windows.Forms.TextBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnRefress = new System.Windows.Forms.Button();
            this.BTnExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbRptType = new System.Windows.Forms.ComboBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.label24 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.LblItem = new System.Windows.Forms.Label();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.GrdStockLedger = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.LblNoRecordFound = new System.Windows.Forms.Label();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdStockLedger)).BeginInit();
            this.SuspendLayout();
            // 
            // txtScName
            // 
            this.txtScName.BackColor = System.Drawing.Color.White;
            this.txtScName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtScName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtScName.Location = new System.Drawing.Point(445, 51);
            this.txtScName.Name = "txtScName";
            this.txtScName.ReadOnly = true;
            this.txtScName.Size = new System.Drawing.Size(177, 21);
            this.txtScName.TabIndex = 3;
            this.txtScName.Tag = "";
            this.txtScName.DoubleClick += new System.EventHandler(this.txtScName_DoubleClick);
            this.txtScName.Enter += new System.EventHandler(this.txtScName_Enter);
            this.txtScName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtScName_KeyDown);
            this.txtScName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtScName_KeyPress);
            this.txtScName.Leave += new System.EventHandler(this.txtScName_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(337, 53);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(103, 15);
            this.label3.TabIndex = 447;
            this.label3.Text = "Customer Name :";
            // 
            // txtScCode
            // 
            this.txtScCode.BackColor = System.Drawing.Color.White;
            this.txtScCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtScCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtScCode.Location = new System.Drawing.Point(445, 51);
            this.txtScCode.Name = "txtScCode";
            this.txtScCode.ReadOnly = true;
            this.txtScCode.Size = new System.Drawing.Size(91, 21);
            this.txtScCode.TabIndex = 0;
            this.txtScCode.TabStop = false;
            this.txtScCode.Tag = "";
            this.txtScCode.Visible = false;
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.BtnRefress);
            this.groupBox2.Controls.Add(this.BTnExport);
            this.groupBox2.Controls.Add(this.BtnProcess);
            this.groupBox2.Controls.Add(this.txtScName);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.txtScCode);
            this.groupBox2.Controls.Add(this.label1);
            this.groupBox2.Controls.Add(this.CmbRptType);
            this.groupBox2.Controls.Add(this.LblFrom);
            this.groupBox2.Controls.Add(this.TxtLocationName);
            this.groupBox2.Controls.Add(this.LblTo);
            this.groupBox2.Controls.Add(this.TxtLocationCode);
            this.groupBox2.Controls.Add(this.DTP6);
            this.groupBox2.Controls.Add(this.label24);
            this.groupBox2.Controls.Add(this.TxtTo);
            this.groupBox2.Controls.Add(this.DTP5);
            this.groupBox2.Controls.Add(this.Lblhp1);
            this.groupBox2.Controls.Add(this.LblItem);
            this.groupBox2.Controls.Add(this.TxtFrom);
            this.groupBox2.Controls.Add(this.TxtItemName);
            this.groupBox2.Controls.Add(this.TxtItemCode);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox2.Location = new System.Drawing.Point(0, 0);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1294, 110);
            this.groupBox2.TabIndex = 444;
            this.groupBox2.TabStop = false;
            this.groupBox2.Leave += new System.EventHandler(this.groupBox2_Leave);
            // 
            // BtnRefress
            // 
            this.BtnRefress.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefress.Image = ((System.Drawing.Image)(resources.GetObject("BtnRefress.Image")));
            this.BtnRefress.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnRefress.Location = new System.Drawing.Point(1092, 32);
            this.BtnRefress.Name = "BtnRefress";
            this.BtnRefress.Size = new System.Drawing.Size(94, 29);
            this.BtnRefress.TabIndex = 442;
            this.BtnRefress.Text = "&Refresh";
            this.BtnRefress.UseVisualStyleBackColor = true;
            this.BtnRefress.Click += new System.EventHandler(this.BtnRefress_Click);
            // 
            // BTnExport
            // 
            this.BTnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BTnExport.Image = ((System.Drawing.Image)(resources.GetObject("BTnExport.Image")));
            this.BTnExport.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BTnExport.Location = new System.Drawing.Point(1189, 32);
            this.BTnExport.Name = "BTnExport";
            this.BTnExport.Size = new System.Drawing.Size(94, 29);
            this.BTnExport.TabIndex = 443;
            this.BTnExport.Text = "Export";
            this.BTnExport.UseVisualStyleBackColor = true;
            this.BTnExport.Click += new System.EventHandler(this.BTnExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Image = ((System.Drawing.Image)(resources.GetObject("BtnProcess.Image")));
            this.BtnProcess.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnProcess.Location = new System.Drawing.Point(992, 32);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(94, 29);
            this.BtnProcess.TabIndex = 448;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(40, 23);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(39, 15);
            this.label1.TabIndex = 445;
            this.label1.Text = "Type :";
            // 
            // CmbRptType
            // 
            this.CmbRptType.FormattingEnabled = true;
            this.CmbRptType.Items.AddRange(new object[] {
            "Ledger Details",
            "Cummulative"});
            this.CmbRptType.Location = new System.Drawing.Point(83, 22);
            this.CmbRptType.Name = "CmbRptType";
            this.CmbRptType.Size = new System.Drawing.Size(184, 22);
            this.CmbRptType.TabIndex = 0;
            this.CmbRptType.TabStop = false;
            this.CmbRptType.SelectedIndexChanged += new System.EventHandler(this.CmbRptType_SelectedIndexChanged);
            this.CmbRptType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbRptType_KeyDown);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(399, 24);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 429;
            this.LblFrom.Text = "From :";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.AcceptsReturn = true;
            this.TxtLocationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationName.Location = new System.Drawing.Point(83, 51);
            this.TxtLocationName.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtLocationName.MaxLength = 100;
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationName.Size = new System.Drawing.Size(184, 21);
            this.TxtLocationName.TabIndex = 0;
            this.TxtLocationName.Tag = "";
            this.TxtLocationName.DoubleClick += new System.EventHandler(this.TxtLocationName_DoubleClick);
            this.TxtLocationName.Enter += new System.EventHandler(this.TxtLocationName_Enter);
            this.TxtLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationName_KeyDown);
            this.TxtLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationName_KeyPress);
            this.TxtLocationName.Leave += new System.EventHandler(this.TxtLocationName_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(674, 22);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 433;
            this.LblTo.Text = "To :";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLocationCode.Location = new System.Drawing.Point(83, 51);
            this.TxtLocationCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtLocationCode.MaxLength = 100;
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLocationCode.Size = new System.Drawing.Size(74, 21);
            this.TxtLocationCode.TabIndex = 441;
            this.TxtLocationCode.TabStop = false;
            this.TxtLocationCode.Tag = "";
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(772, 19);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 2;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            this.DTP6.Validated += new System.EventHandler(this.DTP6_Validated);
            // 
            // label24
            // 
            this.label24.AutoSize = true;
            this.label24.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label24.Cursor = System.Windows.Forms.Cursors.Default;
            this.label24.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label24.ForeColor = System.Drawing.Color.Black;
            this.label24.Location = new System.Drawing.Point(19, 53);
            this.label24.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label24.Name = "label24";
            this.label24.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label24.Size = new System.Drawing.Size(60, 15);
            this.label24.TabIndex = 442;
            this.label24.Text = "Location :";
            // 
            // TxtTo
            // 
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(703, 19);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(87, 21);
            this.TxtTo.TabIndex = 2;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            this.TxtTo.Validated += new System.EventHandler(this.TxtTo_Validated);
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.DTP5.Location = new System.Drawing.Point(517, 22);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 20);
            this.DTP5.TabIndex = 1;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            this.DTP5.Validated += new System.EventHandler(this.DTP5_Validated);
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(886, 53);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 197;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // LblItem
            // 
            this.LblItem.AutoSize = true;
            this.LblItem.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblItem.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblItem.Location = new System.Drawing.Point(628, 52);
            this.LblItem.Name = "LblItem";
            this.LblItem.Size = new System.Drawing.Size(74, 15);
            this.LblItem.TabIndex = 28;
            this.LblItem.Text = "Item Name :";
            // 
            // TxtFrom
            // 
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(445, 22);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(89, 21);
            this.TxtFrom.TabIndex = 1;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFrom_Validated);
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(703, 51);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(177, 21);
            this.TxtItemName.TabIndex = 4;
            this.TxtItemName.Tag = "S Item Code";
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(746, 51);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(84, 21);
            this.TxtItemCode.TabIndex = 449;
            this.TxtItemCode.Tag = "S Item Code";
            // 
            // GrdStockLedger
            // 
            this.GrdStockLedger.ColumnInfo = resources.GetString("GrdStockLedger.ColumnInfo");
            this.GrdStockLedger.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdStockLedger.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdStockLedger.Location = new System.Drawing.Point(0, 110);
            this.GrdStockLedger.Name = "GrdStockLedger";
            this.GrdStockLedger.Rows.Count = 1;
            this.GrdStockLedger.Rows.DefaultSize = 20;
            this.GrdStockLedger.Size = new System.Drawing.Size(1294, 411);
            this.GrdStockLedger.StyleInfo = resources.GetString("GrdStockLedger.StyleInfo");
            this.GrdStockLedger.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdStockLedger.TabIndex = 445;
            // 
            // LblNoRecordFound
            // 
            this.LblNoRecordFound.AutoSize = true;
            this.LblNoRecordFound.Font = new System.Drawing.Font("Arial", 14.25F, System.Drawing.FontStyle.Bold);
            this.LblNoRecordFound.ForeColor = System.Drawing.Color.Navy;
            this.LblNoRecordFound.ImeMode = System.Windows.Forms.ImeMode.NoControl;
            this.LblNoRecordFound.Location = new System.Drawing.Point(424, 331);
            this.LblNoRecordFound.Name = "LblNoRecordFound";
            this.LblNoRecordFound.Size = new System.Drawing.Size(407, 22);
            this.LblNoRecordFound.TabIndex = 446;
            this.LblNoRecordFound.Text = "----- MUST SELECT CUSTOMER && ITEM -----";
            // 
            // CustomerGrnVsDcLedger
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 14F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1294, 521);
            this.Controls.Add(this.LblNoRecordFound);
            this.Controls.Add(this.GrdStockLedger);
            this.Controls.Add(this.groupBox2);
            this.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "CustomerGrnVsDcLedger";
            this.Text = "Customer Grn Vs Dc Ledger";
            this.Activated += new System.EventHandler(this.CustomerLedger_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.CustomerLedger_FormClosing);
            this.Load += new System.EventHandler(this.CustomerLedger_Load);
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdStockLedger)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnRefress;
        private System.Windows.Forms.Button BTnExport;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox txtScName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtScCode;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbRptType;
        private System.Windows.Forms.Label LblFrom;
        public System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.Label LblTo;
        public System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.DateTimePicker DTP6;
        public System.Windows.Forms.Label label24;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblItem;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtItemName;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdStockLedger;
        private System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Label LblNoRecordFound;

    }
}