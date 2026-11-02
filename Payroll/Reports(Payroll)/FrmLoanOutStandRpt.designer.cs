namespace SWOT_MFG
{
    partial class FrmLoanOutStandRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLoanOutStandRpt));
            this.GrdLoan = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.lblhelp1 = new System.Windows.Forms.Label();
            this.ChkLoandetails = new System.Windows.Forms.CheckBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtLoanReqNo = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoan)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdLoan
            // 
            this.GrdLoan.AllowUserResizing = C1.Win.C1FlexGrid.Classic.AllowUserResizeSettings.flexResizeNone;
            this.GrdLoan.BackColor = System.Drawing.Color.White;
            this.GrdLoan.BackColorAlternate = System.Drawing.Color.White;
            this.GrdLoan.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdLoan.BackColorFixed = System.Drawing.Color.Purple;
            this.GrdLoan.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdLoan.Cols = 11;
            this.GrdLoan.ColumnInfo = resources.GetString("GrdLoan.ColumnInfo");
            this.GrdLoan.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdLoan.ForeColor = System.Drawing.Color.Black;
            this.GrdLoan.ForeColorFixed = System.Drawing.Color.White;
            this.GrdLoan.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdLoan.GridColor = System.Drawing.Color.Wheat;
            this.GrdLoan.GridColorFixed = System.Drawing.Color.Black;
            this.GrdLoan.Location = new System.Drawing.Point(6, 90);
            this.GrdLoan.Name = "GrdLoan";
            this.GrdLoan.NodeClosedPicture = null;
            this.GrdLoan.NodeOpenPicture = null;
            this.GrdLoan.OutlineCol = -1;
            this.GrdLoan.Size = new System.Drawing.Size(1237, 460);
            this.GrdLoan.StyleInfo = resources.GetString("GrdLoan.StyleInfo");
            this.GrdLoan.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdLoan.TabIndex = 441;
            this.GrdLoan.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1145, 53);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(93, 29);
            this.BtnExport.TabIndex = 440;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1145, 19);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(93, 29);
            this.BtnPrint.TabIndex = 438;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblCustCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCustCode.Location = new System.Drawing.Point(31, 55);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCustCode.Size = new System.Drawing.Size(68, 15);
            this.LblCustCode.TabIndex = 437;
            this.LblCustCode.Text = "Employee :";
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.AcceptsReturn = true;
            this.TxtEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtEmployeeName.Location = new System.Drawing.Point(208, 51);
            this.TxtEmployeeName.MaxLength = 75;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtEmployeeName.Size = new System.Drawing.Size(239, 21);
            this.TxtEmployeeName.TabIndex = 435;
            this.TxtEmployeeName.Tag = "";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.AcceptsReturn = true;
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtEmployeeCode.Location = new System.Drawing.Point(105, 51);
            this.TxtEmployeeCode.MaxLength = 25;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.ReadOnly = true;
            this.TxtEmployeeCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtEmployeeCode.Size = new System.Drawing.Size(103, 21);
            this.TxtEmployeeCode.TabIndex = 436;
            this.TxtEmployeeCode.Tag = "";
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.Enter += new System.EventHandler(this.TxtEmployeeCode_Enter);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            this.TxtEmployeeCode.Leave += new System.EventHandler(this.TxtEmployeeCode_Leave);
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(459, 28);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(105, 15);
            this.lblHelp.TabIndex = 434;
            this.lblHelp.Text = "Press F1 For Help";
            this.lblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(208, 22);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(236, 21);
            this.TxtLocationName.TabIndex = 432;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(105, 22);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(103, 21);
            this.TxtLocationCode.TabIndex = 431;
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
            this.LblLoc.Location = new System.Drawing.Point(7, 25);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 433;
            this.LblLoc.Text = "Location Code :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(1047, 53);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(93, 29);
            this.BtnCancel.TabIndex = 430;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(1047, 19);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 29);
            this.BtnProcess.TabIndex = 429;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // lblhelp1
            // 
            this.lblhelp1.AutoSize = true;
            this.lblhelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblhelp1.Location = new System.Drawing.Point(459, 55);
            this.lblhelp1.Name = "lblhelp1";
            this.lblhelp1.Size = new System.Drawing.Size(105, 15);
            this.lblhelp1.TabIndex = 442;
            this.lblhelp1.Text = "Press F1 For Help";
            this.lblhelp1.Visible = false;
            // 
            // ChkLoandetails
            // 
            this.ChkLoandetails.AutoSize = true;
            this.ChkLoandetails.Location = new System.Drawing.Point(653, 23);
            this.ChkLoandetails.Name = "ChkLoandetails";
            this.ChkLoandetails.Size = new System.Drawing.Size(95, 19);
            this.ChkLoandetails.TabIndex = 443;
            this.ChkLoandetails.Text = "Loan Details";
            this.ChkLoandetails.UseVisualStyleBackColor = true;
            this.ChkLoandetails.CheckedChanged += new System.EventHandler(this.ChkLoandetails_CheckedChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label1.Cursor = System.Windows.Forms.Cursors.Default;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(564, 53);
            this.label1.Name = "label1";
            this.label1.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label1.Size = new System.Drawing.Size(109, 15);
            this.label1.TabIndex = 445;
            this.label1.Text = "Loan Request No :";
            this.label1.Visible = false;
            // 
            // TxtLoanReqNo
            // 
            this.TxtLoanReqNo.AcceptsReturn = true;
            this.TxtLoanReqNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtLoanReqNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLoanReqNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtLoanReqNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLoanReqNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtLoanReqNo.Location = new System.Drawing.Point(676, 51);
            this.TxtLoanReqNo.MaxLength = 25;
            this.TxtLoanReqNo.Name = "TxtLoanReqNo";
            this.TxtLoanReqNo.ReadOnly = true;
            this.TxtLoanReqNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtLoanReqNo.Size = new System.Drawing.Size(207, 21);
            this.TxtLoanReqNo.TabIndex = 444;
            this.TxtLoanReqNo.Tag = "";
            this.TxtLoanReqNo.Visible = false;
            this.TxtLoanReqNo.DoubleClick += new System.EventHandler(this.TxtLoanReqNo_DoubleClick);
            this.TxtLoanReqNo.Enter += new System.EventHandler(this.TxtLoanReqNo_Enter);
            this.TxtLoanReqNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLoanReqNo_KeyDown);
            this.TxtLoanReqNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLoanReqNo_KeyPress);
            this.TxtLoanReqNo.Leave += new System.EventHandler(this.TxtLoanReqNo_Leave);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(889, 55);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(105, 15);
            this.label2.TabIndex = 446;
            this.label2.Text = "Press F1 For Help";
            this.label2.Visible = false;
            // 
            // FrmLoanOutStandRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1252, 551);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtLoanReqNo);
            this.Controls.Add(this.ChkLoandetails);
            this.Controls.Add(this.lblhelp1);
            this.Controls.Add(this.GrdLoan);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.LblCustCode);
            this.Controls.Add(this.TxtEmployeeName);
            this.Controls.Add(this.TxtEmployeeCode);
            this.Controls.Add(this.lblHelp);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.LblLoc);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Name = "FrmLoanOutStandRpt";
            this.Text = "Loan Outstanding Report                                                          " +
                "           ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLoanOutStandRpt_FormClosing);
            this.Load += new System.EventHandler(this.FrmLoanOutStandRpt_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoan)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdLoan;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnPrint;
        public System.Windows.Forms.Label LblCustCode;
        public System.Windows.Forms.TextBox TxtEmployeeName;
        public System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLoc;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label lblhelp1;
        private System.Windows.Forms.CheckBox ChkLoandetails;
        public System.Windows.Forms.Label label1;
        public System.Windows.Forms.TextBox TxtLoanReqNo;
        private System.Windows.Forms.Label label2;
    }
}