namespace SWOT_MFG
{
    partial class FrmOtherReceivable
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmOtherReceivable));
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.GrpBox1 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdFrom = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnOk = new System.Windows.Forms.Button();
            this.GrdCustRece = new C1.Win.C1FlexGrid.C1FlexGrid();
            this._btnPrint = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.Progress = new System.Windows.Forms.ProgressBar();
            this.ChkClick = new System.Windows.Forms.CheckBox();
            this.LblHp1 = new System.Windows.Forms.Label();
            this.LblHp6 = new System.Windows.Forms.Label();
            this.LblHp3 = new System.Windows.Forms.Label();
            this.TxtPartyName = new System.Windows.Forms.TextBox();
            this.LblPartyName = new System.Windows.Forms.Label();
            this.TxtPartyCode = new System.Windows.Forms.TextBox();
            this.TxtSub = new System.Windows.Forms.TextBox();
            this.LblSub = new System.Windows.Forms.Label();
            this.TxtSubName = new System.Windows.Forms.TextBox();
            this.LblVouNo = new System.Windows.Forms.Label();
            this.TxtVoucherNo = new System.Windows.Forms.TextBox();
            this.GrpReport.SuspendLayout();
            this.GrpBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdFrom)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustRece)).BeginInit();
            this.GrpOptions.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpReport
            // 
            this.GrpReport.Controls.Add(this.GrpBox1);
            this.GrpReport.Controls.Add(this.GrdCustRece);
            this.GrpReport.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrpReport.Location = new System.Drawing.Point(0, 50);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1265, 483);
            this.GrpReport.TabIndex = 1;
            this.GrpReport.TabStop = false;
            // 
            // GrpBox1
            // 
            this.GrpBox1.Controls.Add(this.BtnCancel);
            this.GrpBox1.Controls.Add(this.GrdFrom);
            this.GrpBox1.Controls.Add(this.BtnOk);
            this.GrpBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpBox1.Location = new System.Drawing.Point(481, 99);
            this.GrpBox1.Name = "GrpBox1";
            this.GrpBox1.Size = new System.Drawing.Size(302, 284);
            this.GrpBox1.TabIndex = 12;
            this.GrpBox1.TabStop = false;
            this.GrpBox1.Text = "Ageing Bill Wise";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackgroundImage = global::ISmart.Properties.Resources.ButtonBackgroundImage;
            this.BtnCancel.Location = new System.Drawing.Point(155, 252);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(69, 26);
            this.BtnCancel.TabIndex = 10;
            this.BtnCancel.Text = "Cance&l";
            this.BtnCancel.UseVisualStyleBackColor = true;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click_1);
            // 
            // GrdFrom
            // 
            this.GrdFrom.AllowFiltering = true;
            this.GrdFrom.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdFrom.AutoResize = true;
            this.GrdFrom.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdFrom.ColumnInfo = resources.GetString("GrdFrom.ColumnInfo");
            this.GrdFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdFrom.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.GrdFrom.Location = new System.Drawing.Point(7, 23);
            this.GrdFrom.MinimumSize = new System.Drawing.Size(100, 50);
            this.GrdFrom.Name = "GrdFrom";
            this.GrdFrom.Rows.Count = 2;
            this.GrdFrom.Rows.DefaultSize = 20;
            this.GrdFrom.ScrollOptions = C1.Win.C1FlexGrid.ScrollFlags.ScrollByRowColumn;
            this.GrdFrom.SelectionMode = C1.Win.C1FlexGrid.SelectionModeEnum.Row;
            this.GrdFrom.Size = new System.Drawing.Size(284, 223);
            this.GrdFrom.StyleInfo = resources.GetString("GrdFrom.StyleInfo");
            this.GrdFrom.TabIndex = 8;
            this.GrdFrom.TabStop = false;
            this.GrdFrom.Tag = "OOO";
            this.GrdFrom.AfterEdit += new C1.Win.C1FlexGrid.RowColEventHandler(this.GrdFrom_AfterEdit);
            this.GrdFrom.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdFrom_KeyDown);
            // 
            // BtnOk
            // 
            this.BtnOk.BackgroundImage = global::ISmart.Properties.Resources.ButtonBackgroundImage;
            this.BtnOk.Location = new System.Drawing.Point(78, 251);
            this.BtnOk.Name = "BtnOk";
            this.BtnOk.Size = new System.Drawing.Size(73, 28);
            this.BtnOk.TabIndex = 9;
            this.BtnOk.Text = "O&k";
            this.BtnOk.UseVisualStyleBackColor = true;
            this.BtnOk.Click += new System.EventHandler(this.BtnOk_Click);
            // 
            // GrdCustRece
            // 
            this.GrdCustRece.ColumnInfo = "10,2,0,0,0,100,Columns:0{AllowMerging:True;}\t1{AllowMerging:True;}\t";
            this.GrdCustRece.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdCustRece.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdCustRece.Location = new System.Drawing.Point(4, 18);
            this.GrdCustRece.Name = "GrdCustRece";
            this.GrdCustRece.Rows.Count = 1;
            this.GrdCustRece.Rows.DefaultSize = 20;
            this.GrdCustRece.Size = new System.Drawing.Size(1257, 461);
            this.GrdCustRece.StyleInfo = resources.GetString("GrdCustRece.StyleInfo");
            this.GrdCustRece.TabIndex = 13;
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._btnPrint.Location = new System.Drawing.Point(846, 16);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(67, 24);
            this._btnPrint.TabIndex = 128;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExcelExport.Location = new System.Drawing.Point(775, 15);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(65, 25);
            this.BtnExcelExport.TabIndex = 129;
            this.BtnExcelExport.Text = "&Export";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(630, 15);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(66, 25);
            this.BtnProcess.TabIndex = 218;
            this.BtnProcess.Text = "Pr&ocess";
            this.BtnProcess.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(702, 15);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(67, 25);
            this.btnRefresh.TabIndex = 219;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.Progress);
            this.GrpOptions.Controls.Add(this.ChkClick);
            this.GrpOptions.Controls.Add(this.LblHp1);
            this.GrpOptions.Controls.Add(this.LblHp6);
            this.GrpOptions.Controls.Add(this.LblHp3);
            this.GrpOptions.Controls.Add(this.TxtPartyName);
            this.GrpOptions.Controls.Add(this.LblPartyName);
            this.GrpOptions.Controls.Add(this.TxtPartyCode);
            this.GrpOptions.Controls.Add(this.TxtSub);
            this.GrpOptions.Controls.Add(this.LblSub);
            this.GrpOptions.Controls.Add(this.btnRefresh);
            this.GrpOptions.Controls.Add(this.BtnProcess);
            this.GrpOptions.Controls.Add(this.BtnExcelExport);
            this.GrpOptions.Controls.Add(this._btnPrint);
            this.GrpOptions.Controls.Add(this.TxtSubName);
            this.GrpOptions.Controls.Add(this.LblVouNo);
            this.GrpOptions.Controls.Add(this.TxtVoucherNo);
            this.GrpOptions.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(1265, 50);
            this.GrpOptions.TabIndex = 0;
            this.GrpOptions.TabStop = false;
            // 
            // Progress
            // 
            this.Progress.Location = new System.Drawing.Point(924, 16);
            this.Progress.Name = "Progress";
            this.Progress.Size = new System.Drawing.Size(323, 23);
            this.Progress.TabIndex = 436;
            // 
            // ChkClick
            // 
            this.ChkClick.AutoSize = true;
            this.ChkClick.Location = new System.Drawing.Point(505, 16);
            this.ChkClick.Name = "ChkClick";
            this.ChkClick.Size = new System.Drawing.Size(102, 17);
            this.ChkClick.TabIndex = 435;
            this.ChkClick.Text = "Ageing Bill Wise";
            this.ChkClick.UseVisualStyleBackColor = true;
            this.ChkClick.CheckedChanged += new System.EventHandler(this.ChkClick_CheckedChanged);
            // 
            // LblHp1
            // 
            this.LblHp1.AutoSize = true;
            this.LblHp1.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHp1.Location = new System.Drawing.Point(373, 18);
            this.LblHp1.Name = "LblHp1";
            this.LblHp1.Size = new System.Drawing.Size(105, 15);
            this.LblHp1.TabIndex = 432;
            this.LblHp1.Text = "Press F1 For Help";
            this.LblHp1.Visible = false;
            // 
            // LblHp6
            // 
            this.LblHp6.AutoSize = true;
            this.LblHp6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp6.ForeColor = System.Drawing.Color.Blue;
            this.LblHp6.Location = new System.Drawing.Point(373, 18);
            this.LblHp6.Name = "LblHp6";
            this.LblHp6.Size = new System.Drawing.Size(105, 15);
            this.LblHp6.TabIndex = 253;
            this.LblHp6.Text = "Press F1 For Help";
            this.LblHp6.Visible = false;
            // 
            // LblHp3
            // 
            this.LblHp3.AutoSize = true;
            this.LblHp3.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp3.ForeColor = System.Drawing.Color.Blue;
            this.LblHp3.Location = new System.Drawing.Point(372, 20);
            this.LblHp3.Name = "LblHp3";
            this.LblHp3.Size = new System.Drawing.Size(105, 15);
            this.LblHp3.TabIndex = 236;
            this.LblHp3.Text = "Press F1 For Help";
            this.LblHp3.Visible = false;
            // 
            // TxtPartyName
            // 
            this.TxtPartyName.BackColor = System.Drawing.Color.White;
            this.TxtPartyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyName.Location = new System.Drawing.Point(86, 15);
            this.TxtPartyName.Name = "TxtPartyName";
            this.TxtPartyName.ReadOnly = true;
            this.TxtPartyName.Size = new System.Drawing.Size(280, 21);
            this.TxtPartyName.TabIndex = 227;
            this.TxtPartyName.Tag = "S Part Name";
            this.TxtPartyName.TextChanged += new System.EventHandler(this.TxtPartyName_TextChanged);
            this.TxtPartyName.DoubleClick += new System.EventHandler(this.TxtPartyName_DoubleClick);
            this.TxtPartyName.Enter += new System.EventHandler(this.TxtPartyName_Enter);
            this.TxtPartyName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartyName_KeyDown);
            this.TxtPartyName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartyName_KeyPress);
            this.TxtPartyName.Leave += new System.EventHandler(this.TxtPartyName_Leave);
            // 
            // LblPartyName
            // 
            this.LblPartyName.AutoSize = true;
            this.LblPartyName.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartyName.Location = new System.Drawing.Point(5, 18);
            this.LblPartyName.Name = "LblPartyName";
            this.LblPartyName.Size = new System.Drawing.Size(77, 15);
            this.LblPartyName.TabIndex = 230;
            this.LblPartyName.Text = "Party Name :";
            // 
            // TxtPartyCode
            // 
            this.TxtPartyCode.BackColor = System.Drawing.Color.White;
            this.TxtPartyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyCode.Location = new System.Drawing.Point(86, 15);
            this.TxtPartyCode.Name = "TxtPartyCode";
            this.TxtPartyCode.ReadOnly = true;
            this.TxtPartyCode.Size = new System.Drawing.Size(184, 21);
            this.TxtPartyCode.TabIndex = 239;
            this.TxtPartyCode.Tag = "";
            this.TxtPartyCode.Visible = false;
            // 
            // TxtSub
            // 
            this.TxtSub.BackColor = System.Drawing.Color.White;
            this.TxtSub.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSub.Location = new System.Drawing.Point(86, 15);
            this.TxtSub.Name = "TxtSub";
            this.TxtSub.ReadOnly = true;
            this.TxtSub.Size = new System.Drawing.Size(184, 21);
            this.TxtSub.TabIndex = 251;
            this.TxtSub.Tag = "S Item Code";
            this.TxtSub.Visible = false;
            // 
            // LblSub
            // 
            this.LblSub.AutoSize = true;
            this.LblSub.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSub.Location = new System.Drawing.Point(8, 17);
            this.LblSub.Name = "LblSub";
            this.LblSub.Size = new System.Drawing.Size(72, 15);
            this.LblSub.TabIndex = 252;
            this.LblSub.Text = "Sub Group :";
            this.LblSub.Visible = false;
            // 
            // TxtSubName
            // 
            this.TxtSubName.BackColor = System.Drawing.Color.White;
            this.TxtSubName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubName.Location = new System.Drawing.Point(86, 15);
            this.TxtSubName.Name = "TxtSubName";
            this.TxtSubName.ReadOnly = true;
            this.TxtSubName.Size = new System.Drawing.Size(184, 21);
            this.TxtSubName.TabIndex = 255;
            this.TxtSubName.Tag = "S Part Name";
            this.TxtSubName.Visible = false;
            // 
            // LblVouNo
            // 
            this.LblVouNo.AutoSize = true;
            this.LblVouNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblVouNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblVouNo.Location = new System.Drawing.Point(5, 18);
            this.LblVouNo.Name = "LblVouNo";
            this.LblVouNo.Size = new System.Drawing.Size(77, 15);
            this.LblVouNo.TabIndex = 431;
            this.LblVouNo.Text = "Voucher No :";
            this.LblVouNo.Visible = false;
            // 
            // TxtVoucherNo
            // 
            this.TxtVoucherNo.BackColor = System.Drawing.Color.White;
            this.TxtVoucherNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVoucherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVoucherNo.Location = new System.Drawing.Point(86, 15);
            this.TxtVoucherNo.Name = "TxtVoucherNo";
            this.TxtVoucherNo.ReadOnly = true;
            this.TxtVoucherNo.Size = new System.Drawing.Size(280, 21);
            this.TxtVoucherNo.TabIndex = 430;
            this.TxtVoucherNo.Tag = "S Part Name";
            this.TxtVoucherNo.Visible = false;
            this.TxtVoucherNo.DoubleClick += new System.EventHandler(this.TxtVoucherNo_DoubleClick);
            this.TxtVoucherNo.Enter += new System.EventHandler(this.TxtVoucherNo_Enter);
            this.TxtVoucherNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtVoucherNo_KeyDown);
            this.TxtVoucherNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtVoucherNo_KeyPress);
            this.TxtVoucherNo.Leave += new System.EventHandler(this.TxtVoucherNo_Leave);
            // 
            // FrmOtherReceivable
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1265, 533);
            this.Controls.Add(this.GrpReport);
            this.Controls.Add(this.GrpOptions);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmOtherReceivable";
            this.Text = "OutStanding For Other Accounts";
            this.Activated += new System.EventHandler(this.FrmMatReqVsIssue_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMatReqVsIssue_FormClosing);
            this.Load += new System.EventHandler(this.FrmMatReqVsIssue_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmOtherReceivable_KeyPress);
            this.GrpReport.ResumeLayout(false);
            this.GrpBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdFrom)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCustRece)).EndInit();
            this.GrpOptions.ResumeLayout(false);
            this.GrpOptions.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpReport;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.GroupBox GrpOptions;
        private System.Windows.Forms.Label LblHp6;
        private System.Windows.Forms.Label LblHp3;
        private System.Windows.Forms.TextBox TxtPartyName;
        private System.Windows.Forms.Label LblPartyName;
        private System.Windows.Forms.TextBox TxtPartyCode;
        private System.Windows.Forms.TextBox TxtSub;
        private System.Windows.Forms.Label LblSub;
        private System.Windows.Forms.TextBox TxtSubName;
        private System.Windows.Forms.Label LblHp1;
        private System.Windows.Forms.TextBox TxtVoucherNo;
        private System.Windows.Forms.Label LblVouNo;
        private System.Windows.Forms.CheckBox ChkClick;
        private System.Windows.Forms.GroupBox GrpBox1;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdFrom;
        private System.Windows.Forms.Button BtnOk;
        private System.Windows.Forms.ProgressBar Progress;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCustRece;
    }
}