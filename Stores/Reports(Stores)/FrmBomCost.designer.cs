namespace SWOT_MFG
{
    partial class FrmBomCost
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBomCost));
            this.GrpBox1 = new System.Windows.Forms.GroupBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtSItemCode = new System.Windows.Forms.TextBox();
            this.TxtSLocationCode = new System.Windows.Forms.TextBox();
            this.label16 = new System.Windows.Forms.Label();
            this.TxtsEmpCode = new System.Windows.Forms.TextBox();
            this.LblSJobOrdNo = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.DTP6 = new System.Windows.Forms.DateTimePicker();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtsDeptCode = new System.Windows.Forms.TextBox();
            this.FlxGrdBomCost = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrpBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBomCost)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpBox1
            // 
            this.GrpBox1.Controls.Add(this.label4);
            this.GrpBox1.Controls.Add(this.label2);
            this.GrpBox1.Controls.Add(this.TxtSItemCode);
            this.GrpBox1.Controls.Add(this.TxtSLocationCode);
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
            this.GrpBox1.Controls.Add(this.button1);
            this.GrpBox1.Controls.Add(this.BtnExport);
            this.GrpBox1.Controls.Add(this.CmbPrint);
            this.GrpBox1.Controls.Add(this.btnRefresh);
            this.GrpBox1.Controls.Add(this.BtnProcess);
            this.GrpBox1.Controls.Add(this.TxtsDeptCode);
            this.GrpBox1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpBox1.Location = new System.Drawing.Point(9, 4);
            this.GrpBox1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpBox1.Name = "GrpBox1";
            this.GrpBox1.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpBox1.Size = new System.Drawing.Size(1157, 99);
            this.GrpBox1.TabIndex = 77;
            this.GrpBox1.TabStop = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(683, 46);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(15, 18);
            this.label4.TabIndex = 453;
            this.label4.Text = "*";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(399, 49);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(15, 18);
            this.label2.TabIndex = 452;
            this.label2.Text = "*";
            // 
            // TxtSItemCode
            // 
            this.TxtSItemCode.AcceptsReturn = true;
            this.TxtSItemCode.BackColor = System.Drawing.Color.White;
            this.TxtSItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSItemCode.Location = new System.Drawing.Point(537, 45);
            this.TxtSItemCode.Name = "TxtSItemCode";
            this.TxtSItemCode.ReadOnly = true;
            this.TxtSItemCode.Size = new System.Drawing.Size(140, 21);
            this.TxtSItemCode.TabIndex = 451;
            this.TxtSItemCode.Tag = "S Item Code";
            this.TxtSItemCode.DoubleClick += new System.EventHandler(this.TxtSItemCode_DoubleClick);
            this.TxtSItemCode.Enter += new System.EventHandler(this.TxtSItemCode_Enter);
            this.TxtSItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSItemCode_KeyDown);
            this.TxtSItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSItemCode_KeyPress);
            this.TxtSItemCode.Leave += new System.EventHandler(this.TxtSItemCode_Leave);
            // 
            // TxtSLocationCode
            // 
            this.TxtSLocationCode.AcceptsReturn = true;
            this.TxtSLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtSLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSLocationCode.Location = new System.Drawing.Point(237, 45);
            this.TxtSLocationCode.Name = "TxtSLocationCode";
            this.TxtSLocationCode.ReadOnly = true;
            this.TxtSLocationCode.Size = new System.Drawing.Size(156, 21);
            this.TxtSLocationCode.TabIndex = 448;
            this.TxtSLocationCode.Tag = "S Location Code";
            this.TxtSLocationCode.DoubleClick += new System.EventHandler(this.TxtSLocationCode_DoubleClick);
            this.TxtSLocationCode.Enter += new System.EventHandler(this.TxtSLocationCode_Enter);
            this.TxtSLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSLocationCode_KeyDown);
            this.TxtSLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSLocationCode_KeyPress);
            this.TxtSLocationCode.Leave += new System.EventHandler(this.TxtSLocationCode_Leave);
            // 
            // label16
            // 
            this.label16.AutoSize = true;
            this.label16.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label16.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label16.Location = new System.Drawing.Point(136, 47);
            this.label16.Name = "label16";
            this.label16.Size = new System.Drawing.Size(95, 15);
            this.label16.TabIndex = 449;
            this.label16.Text = "Location Code  :";
            // 
            // TxtsEmpCode
            // 
            this.TxtsEmpCode.AcceptsReturn = true;
            this.TxtsEmpCode.BackColor = System.Drawing.Color.White;
            this.TxtsEmpCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsEmpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsEmpCode.Location = new System.Drawing.Point(537, 45);
            this.TxtsEmpCode.Name = "TxtsEmpCode";
            this.TxtsEmpCode.ReadOnly = true;
            this.TxtsEmpCode.Size = new System.Drawing.Size(121, 21);
            this.TxtsEmpCode.TabIndex = 446;
            this.TxtsEmpCode.Tag = "";
            // 
            // LblSJobOrdNo
            // 
            this.LblSJobOrdNo.AutoSize = true;
            this.LblSJobOrdNo.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblSJobOrdNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSJobOrdNo.Location = new System.Drawing.Point(465, 46);
            this.LblSJobOrdNo.Name = "LblSJobOrdNo";
            this.LblSJobOrdNo.Size = new System.Drawing.Size(69, 15);
            this.LblSJobOrdNo.TabIndex = 447;
            this.LblSJobOrdNo.Text = "Item Code :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(331, 19);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(15, 18);
            this.label3.TabIndex = 445;
            this.label3.Text = "*";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F);
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(632, 20);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(15, 18);
            this.label1.TabIndex = 444;
            this.label1.Text = "*";
            // 
            // DTP6
            // 
            this.DTP6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP6.Location = new System.Drawing.Point(606, 18);
            this.DTP6.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP6.Name = "DTP6";
            this.DTP6.Size = new System.Drawing.Size(19, 21);
            this.DTP6.TabIndex = 443;
            this.DTP6.ValueChanged += new System.EventHandler(this.DTP6_ValueChanged);
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(308, 18);
            this.DTP5.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP5.MinimumSize = new System.Drawing.Size(4, 21);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 442;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(537, 18);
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
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(237, 18);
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
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(508, 20);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 439;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(191, 20);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 438;
            this.LblFrom.Text = "From :";
            // 
            // button1
            // 
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button1.Location = new System.Drawing.Point(1050, 53);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(93, 29);
            this.button1.TabIndex = 432;
            this.button1.Text = "&Print";
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1050, 17);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(93, 30);
            this.BtnExport.TabIndex = 431;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(902, 19);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(140, 26);
            this.CmbPrint.TabIndex = 430;
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(780, 56);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(93, 30);
            this.btnRefresh.TabIndex = 126;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.ControlText;
            this.BtnProcess.Location = new System.Drawing.Point(780, 20);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 30);
            this.BtnProcess.TabIndex = 2;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtsDeptCode
            // 
            this.TxtsDeptCode.AcceptsReturn = true;
            this.TxtsDeptCode.BackColor = System.Drawing.Color.White;
            this.TxtsDeptCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtsDeptCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtsDeptCode.Location = new System.Drawing.Point(237, 45);
            this.TxtsDeptCode.Name = "TxtsDeptCode";
            this.TxtsDeptCode.ReadOnly = true;
            this.TxtsDeptCode.Size = new System.Drawing.Size(135, 21);
            this.TxtsDeptCode.TabIndex = 450;
            this.TxtsDeptCode.Tag = "";
            // 
            // FlxGrdBomCost
            // 
            this.FlxGrdBomCost.ColumnInfo = resources.GetString("FlxGrdBomCost.ColumnInfo");
            this.FlxGrdBomCost.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.FlxGrdBomCost.Location = new System.Drawing.Point(12, 110);
            this.FlxGrdBomCost.Name = "FlxGrdBomCost";
            this.FlxGrdBomCost.Rows.DefaultSize = 20;
            this.FlxGrdBomCost.Size = new System.Drawing.Size(1141, 399);
            this.FlxGrdBomCost.StyleInfo = resources.GetString("FlxGrdBomCost.StyleInfo");
            this.FlxGrdBomCost.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxGrdBomCost.TabIndex = 76;
            this.FlxGrdBomCost.Tag = "";
            this.FlxGrdBomCost.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.System;
            // 
            // FrmBomCost
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1165, 527);
            this.Controls.Add(this.GrpBox1);
            this.Controls.Add(this.FlxGrdBomCost);
            this.Font = new System.Drawing.Font("Calibri", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBomCost";
            this.Text = "BOM Cost";
            this.Load += new System.EventHandler(this.FrmBomCost_Load);
            this.GrpBox1.ResumeLayout(false);
            this.GrpBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxGrdBomCost)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpBox1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtSItemCode;
        private System.Windows.Forms.TextBox TxtSLocationCode;
        private System.Windows.Forms.Label label16;
        private System.Windows.Forms.TextBox TxtsEmpCode;
        private System.Windows.Forms.Label LblSJobOrdNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTP6;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox TxtsDeptCode;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxGrdBomCost;
    }
}