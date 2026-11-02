namespace SWOT_MFG
{
    partial class FrmSupplierPayable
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSupplierPayable));
            this.GrpReport = new System.Windows.Forms.GroupBox();
            this.GrpBox1 = new System.Windows.Forms.GroupBox();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdFrom = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnOk = new System.Windows.Forms.Button();
            this.GrdSuppPay = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.TxtPartyCode = new System.Windows.Forms.TextBox();
            this.TxtVoucherNo = new System.Windows.Forms.TextBox();
            this.LblGRNNo = new System.Windows.Forms.Label();
            this.LblPartyName = new System.Windows.Forms.Label();
            this.TxtPartyName = new System.Windows.Forms.TextBox();
            this.LblHp6 = new System.Windows.Forms.Label();
            this.GrpOptions = new System.Windows.Forms.GroupBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.RadBillDt = new System.Windows.Forms.RadioButton();
            this.RadDueDt = new System.Windows.Forms.RadioButton();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtAsonDate = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.ChkCategoryAll = new System.Windows.Forms.CheckBox();
            this.LblEntryNo = new System.Windows.Forms.Label();
            this.ChkListCategory = new System.Windows.Forms.CheckedListBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.Progress = new System.Windows.Forms.ProgressBar();
            this.ChkClick = new System.Windows.Forms.CheckBox();
            this.GrpReport.SuspendLayout();
            this.GrpBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdFrom)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSuppPay)).BeginInit();
            this.GrpOptions.SuspendLayout();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpReport
            // 
            this.GrpReport.Controls.Add(this.GrpBox1);
            this.GrpReport.Controls.Add(this.GrdSuppPay);
            this.GrpReport.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrpReport.Location = new System.Drawing.Point(0, 123);
            this.GrpReport.Margin = new System.Windows.Forms.Padding(4);
            this.GrpReport.Name = "GrpReport";
            this.GrpReport.Padding = new System.Windows.Forms.Padding(4);
            this.GrpReport.Size = new System.Drawing.Size(1265, 451);
            this.GrpReport.TabIndex = 1;
            this.GrpReport.TabStop = false;
            // 
            // GrpBox1
            // 
            this.GrpBox1.Controls.Add(this.BtnCancel);
            this.GrpBox1.Controls.Add(this.GrdFrom);
            this.GrpBox1.Controls.Add(this.BtnOk);
            this.GrpBox1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpBox1.Location = new System.Drawing.Point(480, 99);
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
            // GrdSuppPay
            // 
            this.GrdSuppPay.ColumnInfo = "10,2,0,0,0,100,Columns:0{AllowMerging:True;}\t1{AllowMerging:True;}\t";
            this.GrdSuppPay.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdSuppPay.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSuppPay.Location = new System.Drawing.Point(4, 18);
            this.GrdSuppPay.Name = "GrdSuppPay";
            this.GrdSuppPay.Rows.Count = 1;
            this.GrdSuppPay.Rows.DefaultSize = 20;
            this.GrdSuppPay.Size = new System.Drawing.Size(1257, 429);
            this.GrdSuppPay.StyleInfo = resources.GetString("GrdSuppPay.StyleInfo");
            this.GrdSuppPay.TabIndex = 12;
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(735, 55);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(66, 28);
            this.BtnProcess.TabIndex = 218;
            this.BtnProcess.Text = "Pr&ocess";
            this.BtnProcess.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(806, 55);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(67, 28);
            this.btnRefresh.TabIndex = 219;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtPartyCode
            // 
            this.TxtPartyCode.BackColor = System.Drawing.Color.White;
            this.TxtPartyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyCode.Location = new System.Drawing.Point(93, 90);
            this.TxtPartyCode.Name = "TxtPartyCode";
            this.TxtPartyCode.ReadOnly = true;
            this.TxtPartyCode.Size = new System.Drawing.Size(184, 21);
            this.TxtPartyCode.TabIndex = 239;
            this.TxtPartyCode.Tag = "";
            this.TxtPartyCode.Visible = false;
            // 
            // TxtVoucherNo
            // 
            this.TxtVoucherNo.BackColor = System.Drawing.Color.White;
            this.TxtVoucherNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVoucherNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtVoucherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVoucherNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtVoucherNo.Location = new System.Drawing.Point(91, 90);
            this.TxtVoucherNo.Margin = new System.Windows.Forms.Padding(4);
            this.TxtVoucherNo.MaxLength = 100;
            this.TxtVoucherNo.Name = "TxtVoucherNo";
            this.TxtVoucherNo.ReadOnly = true;
            this.TxtVoucherNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtVoucherNo.Size = new System.Drawing.Size(266, 21);
            this.TxtVoucherNo.TabIndex = 224;
            this.TxtVoucherNo.TabStop = false;
            this.TxtVoucherNo.Tag = "";
            this.TxtVoucherNo.Visible = false;
            this.TxtVoucherNo.DoubleClick += new System.EventHandler(this.TxtVoucherNo_DoubleClick);
            this.TxtVoucherNo.Enter += new System.EventHandler(this.TxtVoucherNo_Enter);
            this.TxtVoucherNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtVoucherNo_KeyDown);
            this.TxtVoucherNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtVoucherNo_KeyPress);
            this.TxtVoucherNo.Leave += new System.EventHandler(this.TxtVoucherNo_Leave);
            // 
            // LblGRNNo
            // 
            this.LblGRNNo.AutoSize = true;
            this.LblGRNNo.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblGRNNo.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblGRNNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGRNNo.ForeColor = System.Drawing.Color.Black;
            this.LblGRNNo.Location = new System.Drawing.Point(11, 92);
            this.LblGRNNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblGRNNo.Name = "LblGRNNo";
            this.LblGRNNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblGRNNo.Size = new System.Drawing.Size(77, 15);
            this.LblGRNNo.TabIndex = 231;
            this.LblGRNNo.Text = "Voucher No :";
            this.LblGRNNo.Visible = false;
            // 
            // LblPartyName
            // 
            this.LblPartyName.AutoSize = true;
            this.LblPartyName.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartyName.Location = new System.Drawing.Point(11, 93);
            this.LblPartyName.Name = "LblPartyName";
            this.LblPartyName.Size = new System.Drawing.Size(77, 15);
            this.LblPartyName.TabIndex = 230;
            this.LblPartyName.Text = "Party Name :";
            // 
            // TxtPartyName
            // 
            this.TxtPartyName.BackColor = System.Drawing.Color.White;
            this.TxtPartyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyName.Location = new System.Drawing.Point(91, 90);
            this.TxtPartyName.Name = "TxtPartyName";
            this.TxtPartyName.ReadOnly = true;
            this.TxtPartyName.Size = new System.Drawing.Size(266, 21);
            this.TxtPartyName.TabIndex = 227;
            this.TxtPartyName.Tag = "";
            this.TxtPartyName.TextChanged += new System.EventHandler(this.TxtPartyName_TextChanged);
            this.TxtPartyName.DoubleClick += new System.EventHandler(this.TxtPartyName_DoubleClick);
            this.TxtPartyName.Enter += new System.EventHandler(this.TxtPartyName_Enter);
            this.TxtPartyName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartyName_KeyDown);
            this.TxtPartyName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartyName_KeyPress);
            this.TxtPartyName.Leave += new System.EventHandler(this.TxtPartyName_Leave);
            // 
            // LblHp6
            // 
            this.LblHp6.AutoSize = true;
            this.LblHp6.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.LblHp6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHp6.ForeColor = System.Drawing.Color.Blue;
            this.LblHp6.Location = new System.Drawing.Point(360, 97);
            this.LblHp6.Name = "LblHp6";
            this.LblHp6.Size = new System.Drawing.Size(105, 15);
            this.LblHp6.TabIndex = 250;
            this.LblHp6.Text = "Press F1 For Help";
            this.LblHp6.Visible = false;
            // 
            // GrpOptions
            // 
            this.GrpOptions.Controls.Add(this.TxtLocationName);
            this.GrpOptions.Controls.Add(this.TxtLocationCode);
            this.GrpOptions.Controls.Add(this.label2);
            this.GrpOptions.Controls.Add(this.groupBox1);
            this.GrpOptions.Controls.Add(this.DTP1);
            this.GrpOptions.Controls.Add(this.TxtAsonDate);
            this.GrpOptions.Controls.Add(this.label1);
            this.GrpOptions.Controls.Add(this.ChkCategoryAll);
            this.GrpOptions.Controls.Add(this.LblEntryNo);
            this.GrpOptions.Controls.Add(this.ChkListCategory);
            this.GrpOptions.Controls.Add(this.BtnPrint);
            this.GrpOptions.Controls.Add(this.BtnExcelExport);
            this.GrpOptions.Controls.Add(this.Progress);
            this.GrpOptions.Controls.Add(this.ChkClick);
            this.GrpOptions.Controls.Add(this.LblHp6);
            this.GrpOptions.Controls.Add(this.TxtPartyName);
            this.GrpOptions.Controls.Add(this.LblPartyName);
            this.GrpOptions.Controls.Add(this.TxtPartyCode);
            this.GrpOptions.Controls.Add(this.btnRefresh);
            this.GrpOptions.Controls.Add(this.BtnProcess);
            this.GrpOptions.Controls.Add(this.TxtVoucherNo);
            this.GrpOptions.Controls.Add(this.LblGRNNo);
            this.GrpOptions.Dock = System.Windows.Forms.DockStyle.Top;
            this.GrpOptions.Location = new System.Drawing.Point(0, 0);
            this.GrpOptions.Margin = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Name = "GrpOptions";
            this.GrpOptions.Padding = new System.Windows.Forms.Padding(4);
            this.GrpOptions.Size = new System.Drawing.Size(1265, 123);
            this.GrpOptions.TabIndex = 0;
            this.GrpOptions.TabStop = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(170, 55);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(187, 21);
            this.TxtLocationName.TabIndex = 547;
            this.TxtLocationName.Tag = "";
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(91, 55);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(81, 21);
            this.TxtLocationCode.TabIndex = 545;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.BackColor = System.Drawing.SystemColors.ButtonFace;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(28, 58);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(60, 15);
            this.label2.TabIndex = 546;
            this.label2.Text = "Location :";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.RadBillDt);
            this.groupBox1.Controls.Add(this.RadDueDt);
            this.groupBox1.Location = new System.Drawing.Point(733, -1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(241, 49);
            this.groupBox1.TabIndex = 544;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Due Days Based On";
            // 
            // RadBillDt
            // 
            this.RadBillDt.AutoSize = true;
            this.RadBillDt.Location = new System.Drawing.Point(152, 20);
            this.RadBillDt.Name = "RadBillDt";
            this.RadBillDt.Size = new System.Drawing.Size(71, 19);
            this.RadBillDt.TabIndex = 1;
            this.RadBillDt.TabStop = true;
            this.RadBillDt.Text = "Bill Date";
            this.RadBillDt.UseVisualStyleBackColor = true;
            // 
            // RadDueDt
            // 
            this.RadDueDt.AutoSize = true;
            this.RadDueDt.Location = new System.Drawing.Point(63, 20);
            this.RadDueDt.Name = "RadDueDt";
            this.RadDueDt.Size = new System.Drawing.Size(77, 19);
            this.RadDueDt.TabIndex = 0;
            this.RadDueDt.TabStop = true;
            this.RadDueDt.Text = "Due Date";
            this.RadDueDt.UseVisualStyleBackColor = true;
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(186, 20);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 543;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // TxtAsonDate
            // 
            this.TxtAsonDate.BackColor = System.Drawing.Color.White;
            this.TxtAsonDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAsonDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAsonDate.Location = new System.Drawing.Point(91, 20);
            this.TxtAsonDate.Name = "TxtAsonDate";
            this.TxtAsonDate.ReadOnly = true;
            this.TxtAsonDate.Size = new System.Drawing.Size(107, 21);
            this.TxtAsonDate.TabIndex = 542;
            this.TxtAsonDate.Tag = "";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(16, 24);
            this.label1.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(72, 14);
            this.label1.TabIndex = 454;
            this.label1.Text = "As on Date :";
            // 
            // ChkCategoryAll
            // 
            this.ChkCategoryAll.AutoSize = true;
            this.ChkCategoryAll.Location = new System.Drawing.Point(379, 54);
            this.ChkCategoryAll.Name = "ChkCategoryAll";
            this.ChkCategoryAll.Size = new System.Drawing.Size(39, 19);
            this.ChkCategoryAll.TabIndex = 453;
            this.ChkCategoryAll.Text = "All";
            this.ChkCategoryAll.UseVisualStyleBackColor = true;
            this.ChkCategoryAll.CheckedChanged += new System.EventHandler(this.ChkCategoryAll_CheckedChanged);
            // 
            // LblEntryNo
            // 
            this.LblEntryNo.AutoSize = true;
            this.LblEntryNo.Font = new System.Drawing.Font("Calibri", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEntryNo.Location = new System.Drawing.Point(383, 15);
            this.LblEntryNo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblEntryNo.Name = "LblEntryNo";
            this.LblEntryNo.Size = new System.Drawing.Size(37, 14);
            this.LblEntryNo.TabIndex = 451;
            this.LblEntryNo.Text = "Type :";
            // 
            // ChkListCategory
            // 
            this.ChkListCategory.FormattingEnabled = true;
            this.ChkListCategory.Location = new System.Drawing.Point(423, 11);
            this.ChkListCategory.Name = "ChkListCategory";
            this.ChkListCategory.ScrollAlwaysVisible = true;
            this.ChkListCategory.Size = new System.Drawing.Size(300, 84);
            this.ChkListCategory.TabIndex = 452;
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(918, 55);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 450;
            this.BtnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(879, 55);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 449;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // Progress
            // 
            this.Progress.Location = new System.Drawing.Point(957, 57);
            this.Progress.Name = "Progress";
            this.Progress.Size = new System.Drawing.Size(288, 24);
            this.Progress.TabIndex = 435;
            // 
            // ChkClick
            // 
            this.ChkClick.AutoSize = true;
            this.ChkClick.Location = new System.Drawing.Point(244, 21);
            this.ChkClick.Name = "ChkClick";
            this.ChkClick.Size = new System.Drawing.Size(114, 19);
            this.ChkClick.TabIndex = 434;
            this.ChkClick.Text = "Ageing Bill Wise";
            this.ChkClick.UseVisualStyleBackColor = true;
            this.ChkClick.CheckedChanged += new System.EventHandler(this.ChkClick_CheckedChanged);
            // 
            // FrmSupplierPayable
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
            this.Name = "FrmSupplierPayable";
            this.Text = "Payable";
            this.Activated += new System.EventHandler(this.FrmMatReqVsIssue_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmMatReqVsIssue_FormClosing);
            this.Load += new System.EventHandler(this.FrmMatReqVsIssue_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmSupplierPayable_KeyPress);
            this.GrpReport.ResumeLayout(false);
            this.GrpBox1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdFrom)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSuppPay)).EndInit();
            this.GrpOptions.ResumeLayout(false);
            this.GrpOptions.PerformLayout();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpReport;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.TextBox TxtPartyCode;
        public System.Windows.Forms.TextBox TxtVoucherNo;
        public System.Windows.Forms.Label LblGRNNo;
        private System.Windows.Forms.Label LblPartyName;
        private System.Windows.Forms.TextBox TxtPartyName;
        private System.Windows.Forms.Label LblHp6;
        private System.Windows.Forms.GroupBox GrpOptions;
        private System.Windows.Forms.CheckBox ChkClick;
        private System.Windows.Forms.ProgressBar Progress;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdSuppPay;
        private System.Windows.Forms.GroupBox GrpBox1;
        private System.Windows.Forms.Button BtnCancel;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdFrom;
        private System.Windows.Forms.Button BtnOk;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.CheckBox ChkCategoryAll;
        private System.Windows.Forms.Label LblEntryNo;
        private System.Windows.Forms.CheckedListBox ChkListCategory;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtAsonDate;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.RadioButton RadBillDt;
        private System.Windows.Forms.RadioButton RadDueDt;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label2;
    }
}