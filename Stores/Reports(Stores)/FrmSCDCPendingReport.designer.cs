namespace SWOT_MFG
{
    partial class FrmSCDCPendingReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSCDCPendingReport));
            this.lblLocHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.lblItemHelp = new System.Windows.Forms.Label();
            this.lblinvHelp = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtProdName = new System.Windows.Forms.TextBox();
            this.TxtProdCode = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtJobCardNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.GrdInv = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).BeginInit();
            this.SuspendLayout();
            // 
            // lblLocHelp
            // 
            this.lblLocHelp.AutoSize = true;
            this.lblLocHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblLocHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblLocHelp.Location = new System.Drawing.Point(412, 23);
            this.lblLocHelp.Name = "lblLocHelp";
            this.lblLocHelp.Size = new System.Drawing.Size(55, 15);
            this.lblLocHelp.TabIndex = 380;
            this.lblLocHelp.Text = "Press F1";
            this.lblLocHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(205, 19);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(204, 21);
            this.TxtLocationName.TabIndex = 377;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(117, 19);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(89, 21);
            this.TxtLocationCode.TabIndex = 376;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(22, 23);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 378;
            this.LblLoc.Text = "Location Code :";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.lblItemHelp);
            this.groupBox1.Controls.Add(this.lblinvHelp);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtProdName);
            this.groupBox1.Controls.Add(this.TxtProdCode);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Controls.Add(this.TxtJobCardNo);
            this.groupBox1.Controls.Add(this.LblLoc);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.lblLocHelp);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Location = new System.Drawing.Point(6, 4);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1123, 102);
            this.groupBox1.TabIndex = 381;
            this.groupBox1.TabStop = false;
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(1021, 57);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 32);
            this.BtnPrint.TabIndex = 442;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(1021, 18);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 32);
            this.BtnExport.TabIndex = 441;
            this.BtnExport.Text = "&Export To";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.BackgroundImage")));
            this.BtnRefresh.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnRefresh.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRefresh.ForeColor = System.Drawing.Color.White;
            this.BtnRefresh.Location = new System.Drawing.Point(929, 57);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 32);
            this.BtnRefresh.TabIndex = 440;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(929, 18);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 32);
            this.BtnProcess.TabIndex = 439;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // lblItemHelp
            // 
            this.lblItemHelp.AutoSize = true;
            this.lblItemHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblItemHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblItemHelp.Location = new System.Drawing.Point(850, 64);
            this.lblItemHelp.Name = "lblItemHelp";
            this.lblItemHelp.Size = new System.Drawing.Size(55, 15);
            this.lblItemHelp.TabIndex = 437;
            this.lblItemHelp.Text = "Press F1";
            this.lblItemHelp.Visible = false;
            // 
            // lblinvHelp
            // 
            this.lblinvHelp.AutoSize = true;
            this.lblinvHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblinvHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblinvHelp.Location = new System.Drawing.Point(355, 64);
            this.lblinvHelp.Name = "lblinvHelp";
            this.lblinvHelp.Size = new System.Drawing.Size(55, 15);
            this.lblinvHelp.TabIndex = 436;
            this.lblinvHelp.Text = "Press F1";
            this.lblinvHelp.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(484, 64);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(69, 15);
            this.label5.TabIndex = 433;
            this.label5.Text = "Item Code :";
            // 
            // TxtProdName
            // 
            this.TxtProdName.AcceptsReturn = true;
            this.TxtProdName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtProdName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProdName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtProdName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProdName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtProdName.Location = new System.Drawing.Point(644, 60);
            this.TxtProdName.MaxLength = 75;
            this.TxtProdName.Name = "TxtProdName";
            this.TxtProdName.ReadOnly = true;
            this.TxtProdName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdName.Size = new System.Drawing.Size(203, 21);
            this.TxtProdName.TabIndex = 431;
            this.TxtProdName.Tag = "";
            // 
            // TxtProdCode
            // 
            this.TxtProdCode.AcceptsReturn = true;
            this.TxtProdCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtProdCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProdCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtProdCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProdCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtProdCode.Location = new System.Drawing.Point(556, 60);
            this.TxtProdCode.MaxLength = 25;
            this.TxtProdCode.Name = "TxtProdCode";
            this.TxtProdCode.ReadOnly = true;
            this.TxtProdCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdCode.Size = new System.Drawing.Size(89, 21);
            this.TxtProdCode.TabIndex = 432;
            this.TxtProdCode.Tag = "";
            this.TxtProdCode.DoubleClick += new System.EventHandler(this.TxtProdCode_DoubleClick);
            this.TxtProdCode.Enter += new System.EventHandler(this.TxtProdCode_Enter);
            this.TxtProdCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProdCode_KeyDown);
            this.TxtProdCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProdCode_KeyPress);
            this.TxtProdCode.Leave += new System.EventHandler(this.TxtProdCode_Leave);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(824, 19);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 22);
            this.DTP2.TabIndex = 394;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(646, 19);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 22);
            this.DTP1.TabIndex = 393;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(676, 23);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 392;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(483, 23);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 391;
            this.label1.Text = "From Date :";
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(735, 19);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 390;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(557, 19);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 389;
            this.TxtFrom.Tag = "S Location";
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFrom_Validated);
            // 
            // TxtJobCardNo
            // 
            this.TxtJobCardNo.BackColor = System.Drawing.Color.White;
            this.TxtJobCardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobCardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJobCardNo.Location = new System.Drawing.Point(118, 60);
            this.TxtJobCardNo.Name = "TxtJobCardNo";
            this.TxtJobCardNo.ReadOnly = true;
            this.TxtJobCardNo.Size = new System.Drawing.Size(234, 21);
            this.TxtJobCardNo.TabIndex = 387;
            this.TxtJobCardNo.Tag = "S JobCard No";
            this.TxtJobCardNo.DoubleClick += new System.EventHandler(this.TxtJobCardNo_DoubleClick);
            this.TxtJobCardNo.Enter += new System.EventHandler(this.TxtJobCardNo_Enter);
            this.TxtJobCardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobCardNo_KeyDown);
            this.TxtJobCardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobCardNo_KeyPress);
            this.TxtJobCardNo.Leave += new System.EventHandler(this.TxtJobCardNo_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(37, 64);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(78, 15);
            this.label3.TabIndex = 388;
            this.label3.Text = "JobCard No :";
            // 
            // GrdInv
            // 
            this.GrdInv.BackColor = System.Drawing.Color.White;
            this.GrdInv.BackColorAlternate = System.Drawing.Color.White;
            this.GrdInv.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdInv.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdInv.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdInv.ColumnInfo = "10,1,0,0,0,100,Columns:";
            this.GrdInv.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdInv.ForeColor = System.Drawing.Color.Black;
            this.GrdInv.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdInv.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdInv.GridColor = System.Drawing.Color.Wheat;
            this.GrdInv.GridColorFixed = System.Drawing.Color.Black;
            this.GrdInv.Location = new System.Drawing.Point(12, 118);
            this.GrdInv.Name = "GrdInv";
            this.GrdInv.NodeClosedPicture = null;
            this.GrdInv.NodeOpenPicture = null;
            this.GrdInv.OutlineCol = -1;
            this.GrdInv.Size = new System.Drawing.Size(1111, 380);
            this.GrdInv.StyleInfo = resources.GetString("GrdInv.StyleInfo");
            this.GrdInv.TabIndex = 429;
            this.GrdInv.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmSCDCPendingReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 14F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1136, 513);
            this.Controls.Add(this.GrdInv);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSCDCPendingReport";
            this.Text = "SubContractor DC Pending";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmSCDCPendingReport_FormClosing);
            this.Load += new System.EventHandler(this.FrmSCDCPendingReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label lblLocHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLoc;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.TextBox TxtJobCardNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox TxtProdName;
        public System.Windows.Forms.TextBox TxtProdCode;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdInv;
        private System.Windows.Forms.Label lblItemHelp;
        private System.Windows.Forms.Label lblinvHelp;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
    }
}