namespace SWOT_MFG
{
    partial class FrmNonCustomerReceivable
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmNonCustomerReceivable));
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.GrpBox1 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdFrom = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnOk = new System.Windows.Forms.Button();
            this.GrdCustRece = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtAsonDate = new System.Windows.Forms.TextBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.Progress = new System.Windows.Forms.ProgressBar();
            this.ChkClick = new System.Windows.Forms.CheckBox();
            this.LblHp1 = new System.Windows.Forms.Label();
            this.TxtPartyName = new System.Windows.Forms.TextBox();
            this.LblPartyName = new System.Windows.Forms.Label();
            this.TxtPartyCode = new System.Windows.Forms.TextBox();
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
            this.GrpReport.Location = new System.Drawing.Point(0, 89);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1265, 485);
            this.GrpReport.TabIndex = 1;
            this.GrpReport.TabStop = false;
            // 
            // GrpBox1
            // 
            this.GrpBox1.Controls.Add(this.BtnCancel);
            this.GrpBox1.Controls.Add(this.GrdFrom);
            this.GrpBox1.Controls.Add(this.BtnOk);
            this.GrpBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpBox1.Location = new System.Drawing.Point(481, 100);
            this.GrpBox1.Name = "GrpBox1";
            this.GrpBox1.Size = new System.Drawing.Size(302, 284);
            this.GrpBox1.TabIndex = 15;
            this.GrpBox1.TabStop = false;
            this.GrpBox1.Text = "Ageing Bill Wise";
            // 
            // BtnCancel
            // 
            this.BtnCancel.Location = new System.Drawing.Point(155, 252);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(69, 26);
            this.BtnCancel.TabIndex = 10;
            this.BtnCancel.Text = "&Cancel";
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
            this.GrdFrom.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.GrdFrom.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcross;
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
            this.BtnOk.Location = new System.Drawing.Point(78, 251);
            this.BtnOk.Name = "BtnOk";
            this.BtnOk.Size = new System.Drawing.Size(73, 28);
            this.BtnOk.TabIndex = 9;
            this.BtnOk.Text = "&Ok";
            this.BtnOk.UseVisualStyleBackColor = true;
            this.BtnOk.Click += new System.EventHandler(this.BtnOk_Click);
            // 
            // GrdCustRece
            // 
            this.GrdCustRece.ColumnInfo = "12,2,0,0,0,100,Columns:0{AllowMerging:True;}\t1{AllowMerging:True;}\t";
            this.GrdCustRece.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdCustRece.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdCustRece.Location = new System.Drawing.Point(4, 18);
            this.GrdCustRece.Name = "GrdCustRece";
            this.GrdCustRece.Rows.Count = 1;
            this.GrdCustRece.Rows.DefaultSize = 20;
            this.GrdCustRece.Size = new System.Drawing.Size(1257, 463);
            this.GrdCustRece.StyleInfo = resources.GetString("GrdCustRece.StyleInfo");
            this.GrdCustRece.TabIndex = 13;
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(739, 40);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(66, 28);
            this.BtnProcess.TabIndex = 218;
            this.BtnProcess.Text = "Pr&ocess";
            this.BtnProcess.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(811, 40);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(67, 28);
            this.btnRefresh.TabIndex = 219;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.DTP1);
            this.GrpOptions.Controls.Add(this.label1);
            this.GrpOptions.Controls.Add(this.TxtAsonDate);
            this.GrpOptions.Controls.Add(this.BtnPrint);
            this.GrpOptions.Controls.Add(this.BtnExcelExport);
            this.GrpOptions.Controls.Add(this.Progress);
            this.GrpOptions.Controls.Add(this.ChkClick);
            this.GrpOptions.Controls.Add(this.LblHp1);
            this.GrpOptions.Controls.Add(this.TxtPartyName);
            this.GrpOptions.Controls.Add(this.LblPartyName);
            this.GrpOptions.Controls.Add(this.TxtPartyCode);
            this.GrpOptions.Controls.Add(this.btnRefresh);
            this.GrpOptions.Controls.Add(this.BtnProcess);
            this.GrpOptions.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(1265, 89);
            this.GrpOptions.TabIndex = 0;
            this.GrpOptions.TabStop = false;
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(179, 21);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 541;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(8, 24);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(72, 14);
            this.label1.TabIndex = 450;
            this.label1.Text = "As on Date :";
            // 
            // TxtAsonDate
            // 
            this.TxtAsonDate.BackColor = System.Drawing.Color.White;
            this.TxtAsonDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAsonDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAsonDate.Location = new System.Drawing.Point(84, 21);
            this.TxtAsonDate.Name = "TxtAsonDate";
            this.TxtAsonDate.ReadOnly = true;
            this.TxtAsonDate.Size = new System.Drawing.Size(107, 21);
            this.TxtAsonDate.TabIndex = 449;
            this.TxtAsonDate.Tag = "";
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(923, 40);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 448;
            this.BtnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(884, 40);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 447;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // Progress
            // 
            this.Progress.Location = new System.Drawing.Point(963, 41);
            this.Progress.Name = "Progress";
            this.Progress.Size = new System.Drawing.Size(271, 27);
            this.Progress.TabIndex = 436;
            // 
            // ChkClick
            // 
            this.ChkClick.AutoSize = true;
            this.ChkClick.Location = new System.Drawing.Point(228, 21);
            this.ChkClick.Name = "ChkClick";
            this.ChkClick.Size = new System.Drawing.Size(114, 19);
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
            this.LblHp1.Location = new System.Drawing.Point(254, 71);
            this.LblHp1.Name = "LblHp1";
            this.LblHp1.Size = new System.Drawing.Size(105, 15);
            this.LblHp1.TabIndex = 432;
            this.LblHp1.Text = "Press F1 For Help";
            this.LblHp1.Visible = false;
            // 
            // TxtPartyName
            // 
            this.TxtPartyName.BackColor = System.Drawing.Color.White;
            this.TxtPartyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyName.Location = new System.Drawing.Point(425, 21);
            this.TxtPartyName.Name = "TxtPartyName";
            this.TxtPartyName.ReadOnly = true;
            this.TxtPartyName.Size = new System.Drawing.Size(280, 21);
            this.TxtPartyName.TabIndex = 227;
            this.TxtPartyName.Tag = "";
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
            this.LblPartyName.Location = new System.Drawing.Point(344, 24);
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
            this.TxtPartyCode.Location = new System.Drawing.Point(462, 45);
            this.TxtPartyCode.Name = "TxtPartyCode";
            this.TxtPartyCode.ReadOnly = true;
            this.TxtPartyCode.Size = new System.Drawing.Size(184, 21);
            this.TxtPartyCode.TabIndex = 239;
            this.TxtPartyCode.Tag = "";
            this.TxtPartyCode.Visible = false;
            // 
            // FrmNonCustomerReceivable
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.ClientSize = new System.Drawing.Size(1265, 574);
            this.Controls.Add(this.GrpReport);
            this.Controls.Add(this.GrpOptions);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmNonCustomerReceivable";
            this.Text = "Receivable";
            this.Activated += new System.EventHandler(this.FrmMatReqVsIssue_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMatReqVsIssue_FormClosing);
            this.Load += new System.EventHandler(this.FrmMatReqVsIssue_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmCustomerReceivable_KeyPress);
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
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.GroupBox GrpOptions;
        private System.Windows.Forms.TextBox TxtPartyName;
        private System.Windows.Forms.Label LblPartyName;
        private System.Windows.Forms.Label LblHp1;
        private System.Windows.Forms.CheckBox ChkClick;
        private System.Windows.Forms.ProgressBar Progress;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdCustRece;
        private System.Windows.Forms.GroupBox GrpBox1;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdFrom;
        private System.Windows.Forms.Button BtnOk;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtAsonDate;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtPartyCode;
    }
}