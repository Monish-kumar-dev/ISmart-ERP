namespace SWOT_MFG
{
    partial class FrmPurchaseBillEntryReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPurchaseBillEntryReport));
            this.GrdPurchaseBillEntry = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.CmbSGRNType = new System.Windows.Forms.ComboBox();
            this.label37 = new System.Windows.Forms.Label();
            this.TxtSGRNNo = new System.Windows.Forms.TextBox();
            this.TxtSPartyName = new System.Windows.Forms.TextBox();
            this.TxtSPartyCode = new System.Windows.Forms.TextBox();
            this.label27 = new System.Windows.Forms.Label();
            this.TxtSBillNo = new System.Windows.Forms.TextBox();
            this.label35 = new System.Windows.Forms.Label();
            this.txtSLocationName = new System.Windows.Forms.TextBox();
            this.label26 = new System.Windows.Forms.Label();
            this.txtSLocationCode = new System.Windows.Forms.TextBox();
            this.LblSPartyCode = new System.Windows.Forms.Label();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblSVocherNo = new System.Windows.Forms.Label();
            this.TxtSVocherNo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtAccCode = new System.Windows.Forms.TextBox();
            this.TxtAccName = new System.Windows.Forms.TextBox();
            this.ChkDetail = new System.Windows.Forms.CheckBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.chkALLCate = new System.Windows.Forms.CheckBox();
            this.ChkProductList = new System.Windows.Forms.CheckedListBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPurchaseBillEntry)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdPurchaseBillEntry
            // 
            this.GrdPurchaseBillEntry.AllowEditing = false;
            this.GrdPurchaseBillEntry.AllowFreezing = C1.Win.C1FlexGrid.AllowFreezingEnum.Rows;
            this.GrdPurchaseBillEntry.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.RestrictCols;
            this.GrdPurchaseBillEntry.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this.GrdPurchaseBillEntry.AutoResize = true;
            this.GrdPurchaseBillEntry.BackColor = System.Drawing.Color.White;
            this.GrdPurchaseBillEntry.ColumnInfo = resources.GetString("GrdPurchaseBillEntry.ColumnInfo");
            this.GrdPurchaseBillEntry.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdPurchaseBillEntry.ForeColor = System.Drawing.Color.Black;
            this.GrdPurchaseBillEntry.Location = new System.Drawing.Point(4, 92);
            this.GrdPurchaseBillEntry.Name = "GrdPurchaseBillEntry";
            this.GrdPurchaseBillEntry.Rows.Count = 1;
            this.GrdPurchaseBillEntry.Rows.DefaultSize = 20;
            this.GrdPurchaseBillEntry.Size = new System.Drawing.Size(1202, 393);
            this.GrdPurchaseBillEntry.StyleInfo = resources.GetString("GrdPurchaseBillEntry.StyleInfo");
            this.GrdPurchaseBillEntry.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdPurchaseBillEntry.TabIndex = 6699;
            // 
            // CmbSGRNType
            // 
            this.CmbSGRNType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSGRNType.FormattingEnabled = true;
            this.CmbSGRNType.Items.AddRange(new object[] {
            "With GRN",
            "Without GRN"});
            this.CmbSGRNType.Location = new System.Drawing.Point(472, 9);
            this.CmbSGRNType.Name = "CmbSGRNType";
            this.CmbSGRNType.Size = new System.Drawing.Size(126, 21);
            this.CmbSGRNType.TabIndex = 6723;
            // 
            // label37
            // 
            this.label37.AutoSize = true;
            this.label37.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label37.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label37.Location = new System.Drawing.Point(410, 65);
            this.label37.Name = "label37";
            this.label37.Size = new System.Drawing.Size(59, 15);
            this.label37.TabIndex = 6722;
            this.label37.Text = "GRN No :";
            // 
            // TxtSGRNNo
            // 
            this.TxtSGRNNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSGRNNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSGRNNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSGRNNo.Location = new System.Drawing.Point(472, 65);
            this.TxtSGRNNo.MaxLength = 50;
            this.TxtSGRNNo.Name = "TxtSGRNNo";
            this.TxtSGRNNo.ReadOnly = true;
            this.TxtSGRNNo.Size = new System.Drawing.Size(219, 21);
            this.TxtSGRNNo.TabIndex = 6721;
            this.TxtSGRNNo.Tag = "";
            this.TxtSGRNNo.DoubleClick += new System.EventHandler(this.TxtSGRNNo_DoubleClick);
            this.TxtSGRNNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSGRNNo_KeyDown);
            this.TxtSGRNNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSGRNNo_KeyPress);
            // 
            // TxtSPartyName
            // 
            this.TxtSPartyName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSPartyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSPartyName.Location = new System.Drawing.Point(190, 65);
            this.TxtSPartyName.MaxLength = 50;
            this.TxtSPartyName.Name = "TxtSPartyName";
            this.TxtSPartyName.ReadOnly = true;
            this.TxtSPartyName.Size = new System.Drawing.Size(194, 21);
            this.TxtSPartyName.TabIndex = 6710;
            this.TxtSPartyName.Tag = "";
            // 
            // TxtSPartyCode
            // 
            this.TxtSPartyCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSPartyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSPartyCode.Location = new System.Drawing.Point(104, 65);
            this.TxtSPartyCode.MaxLength = 50;
            this.TxtSPartyCode.Name = "TxtSPartyCode";
            this.TxtSPartyCode.Size = new System.Drawing.Size(87, 21);
            this.TxtSPartyCode.TabIndex = 6719;
            this.TxtSPartyCode.Tag = "";
            this.TxtSPartyCode.DoubleClick += new System.EventHandler(this.TxtSPartyCode_DoubleClick);
            this.TxtSPartyCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSPartyCode_KeyDown);
            this.TxtSPartyCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSPartyCode_KeyPress);
            // 
            // label27
            // 
            this.label27.AutoSize = true;
            this.label27.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label27.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label27.Location = new System.Drawing.Point(710, 39);
            this.label27.Name = "label27";
            this.label27.Size = new System.Drawing.Size(49, 15);
            this.label27.TabIndex = 6718;
            this.label27.Text = "Bill No :";
            // 
            // TxtSBillNo
            // 
            this.TxtSBillNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSBillNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSBillNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSBillNo.Location = new System.Drawing.Point(771, 39);
            this.TxtSBillNo.MaxLength = 50;
            this.TxtSBillNo.Name = "TxtSBillNo";
            this.TxtSBillNo.ReadOnly = true;
            this.TxtSBillNo.Size = new System.Drawing.Size(138, 21);
            this.TxtSBillNo.TabIndex = 6717;
            this.TxtSBillNo.Tag = "";
            this.TxtSBillNo.DoubleClick += new System.EventHandler(this.TxtSBillNo_DoubleClick);
            this.TxtSBillNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSBillNo_KeyDown);
            this.TxtSBillNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSBillNo_KeyPress);
            // 
            // label35
            // 
            this.label35.AutoSize = true;
            this.label35.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label35.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label35.Location = new System.Drawing.Point(400, 11);
            this.label35.Name = "label35";
            this.label35.Size = new System.Drawing.Size(69, 15);
            this.label35.TabIndex = 6716;
            this.label35.Text = "GRN Type :";
            // 
            // txtSLocationName
            // 
            this.txtSLocationName.AcceptsReturn = true;
            this.txtSLocationName.BackColor = System.Drawing.Color.White;
            this.txtSLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSLocationName.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSLocationName.Location = new System.Drawing.Point(190, 9);
            this.txtSLocationName.Name = "txtSLocationName";
            this.txtSLocationName.ReadOnly = true;
            this.txtSLocationName.Size = new System.Drawing.Size(194, 23);
            this.txtSLocationName.TabIndex = 6712;
            this.txtSLocationName.Tag = "";
            // 
            // label26
            // 
            this.label26.AutoSize = true;
            this.label26.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label26.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label26.Location = new System.Drawing.Point(43, 12);
            this.label26.Name = "label26";
            this.label26.Size = new System.Drawing.Size(59, 15);
            this.label26.TabIndex = 6713;
            this.label26.Text = "Location :";
            // 
            // txtSLocationCode
            // 
            this.txtSLocationCode.AcceptsReturn = true;
            this.txtSLocationCode.BackColor = System.Drawing.Color.White;
            this.txtSLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSLocationCode.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSLocationCode.Location = new System.Drawing.Point(105, 9);
            this.txtSLocationCode.Name = "txtSLocationCode";
            this.txtSLocationCode.Size = new System.Drawing.Size(86, 23);
            this.txtSLocationCode.TabIndex = 6714;
            this.txtSLocationCode.Tag = "";
            this.txtSLocationCode.DoubleClick += new System.EventHandler(this.txtSLocationCode_DoubleClick);
            this.txtSLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtSLocationCode_KeyDown);
            this.txtSLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtSLocationCode_KeyPress);
            // 
            // LblSPartyCode
            // 
            this.LblSPartyCode.AutoSize = true;
            this.LblSPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSPartyCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSPartyCode.Location = new System.Drawing.Point(25, 67);
            this.LblSPartyCode.Name = "LblSPartyCode";
            this.LblSPartyCode.Size = new System.Drawing.Size(77, 15);
            this.LblSPartyCode.TabIndex = 6711;
            this.LblSPartyCode.Text = "Party Name :";
            // 
            // DTP4
            // 
            this.DTP4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP4.Location = new System.Drawing.Point(973, 9);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(13, 21);
            this.DTP4.TabIndex = 6708;
            this.DTP4.ValueChanged += new System.EventHandler(this.DTP4_ValueChanged);
            // 
            // DTP3
            // 
            this.DTP3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Location = new System.Drawing.Point(840, 9);
            this.DTP3.MinDate = new System.DateTime(2000, 7, 20, 0, 0, 0, 0);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(13, 21);
            this.DTP3.TabIndex = 6707;
            this.DTP3.Value = new System.DateTime(2016, 9, 3, 10, 4, 0, 0);
            this.DTP3.ValueChanged += new System.EventHandler(this.DTP3_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(895, 9);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(92, 21);
            this.TxtTo.TabIndex = 6706;
            this.TxtTo.Tag = "";
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(771, 9);
            this.TxtFrom.MaxLength = 100;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(83, 21);
            this.TxtFrom.TabIndex = 6705;
            this.TxtFrom.Tag = "";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(860, 12);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 6704;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFrom.Location = new System.Drawing.Point(723, 12);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 6703;
            this.LblFrom.Text = "From :";
            // 
            // LblSVocherNo
            // 
            this.LblSVocherNo.AutoSize = true;
            this.LblSVocherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSVocherNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSVocherNo.Location = new System.Drawing.Point(396, 39);
            this.LblSVocherNo.Name = "LblSVocherNo";
            this.LblSVocherNo.Size = new System.Drawing.Size(70, 15);
            this.LblSVocherNo.TabIndex = 6702;
            this.LblSVocherNo.Text = "Vocher No :";
            // 
            // TxtSVocherNo
            // 
            this.TxtSVocherNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSVocherNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSVocherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSVocherNo.Location = new System.Drawing.Point(472, 38);
            this.TxtSVocherNo.MaxLength = 50;
            this.TxtSVocherNo.Name = "TxtSVocherNo";
            this.TxtSVocherNo.ReadOnly = true;
            this.TxtSVocherNo.Size = new System.Drawing.Size(219, 21);
            this.TxtSVocherNo.TabIndex = 6701;
            this.TxtSVocherNo.Tag = "";
            this.TxtSVocherNo.DoubleClick += new System.EventHandler(this.TxtSVocherNo_DoubleClick);
            this.TxtSVocherNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSVocherNo_KeyDown);
            this.TxtSVocherNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSVocherNo_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(14, 38);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(88, 15);
            this.label1.TabIndex = 6725;
            this.label1.Text = "Account Code :";
            // 
            // TxtAccCode
            // 
            this.TxtAccCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccCode.Location = new System.Drawing.Point(104, 38);
            this.TxtAccCode.MaxLength = 50;
            this.TxtAccCode.Name = "TxtAccCode";
            this.TxtAccCode.Size = new System.Drawing.Size(87, 21);
            this.TxtAccCode.TabIndex = 6724;
            this.TxtAccCode.Tag = "";
            this.TxtAccCode.DoubleClick += new System.EventHandler(this.TxtAccCode_DoubleClick);
            this.TxtAccCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAccCode_KeyDown);
            this.TxtAccCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAccCode_KeyPress);
            // 
            // TxtAccName
            // 
            this.TxtAccName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccName.Location = new System.Drawing.Point(190, 38);
            this.TxtAccName.MaxLength = 50;
            this.TxtAccName.Name = "TxtAccName";
            this.TxtAccName.ReadOnly = true;
            this.TxtAccName.Size = new System.Drawing.Size(194, 21);
            this.TxtAccName.TabIndex = 6727;
            this.TxtAccName.Tag = "";
            // 
            // ChkDetail
            // 
            this.ChkDetail.AutoSize = true;
            this.ChkDetail.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkDetail.Location = new System.Drawing.Point(607, 12);
            this.ChkDetail.Name = "ChkDetail";
            this.ChkDetail.Size = new System.Drawing.Size(115, 17);
            this.ChkDetail.TabIndex = 6728;
            this.ChkDetail.Text = "Detailed Report";
            this.ChkDetail.UseVisualStyleBackColor = true;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(1135, 9);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 6732;
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnPrint.Image = ((System.Drawing.Image)(resources.GetObject("BtnPrint.Image")));
            this.BtnPrint.Location = new System.Drawing.Point(1173, 9);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(33, 28);
            this.BtnPrint.TabIndex = 6731;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.button1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.Black;
            this.button1.Location = new System.Drawing.Point(1092, 9);
            this.button1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(38, 28);
            this.button1.TabIndex = 6730;
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Center;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.SystemColors.ControlText;
            this.BtnProcess.Location = new System.Drawing.Point(995, 9);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 28);
            this.BtnProcess.TabIndex = 6729;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnSProcess_Click);
            // 
            // chkALLCate
            // 
            this.chkALLCate.AutoSize = true;
            this.chkALLCate.Location = new System.Drawing.Point(864, 69);
            this.chkALLCate.Name = "chkALLCate";
            this.chkALLCate.Size = new System.Drawing.Size(45, 17);
            this.chkALLCate.TabIndex = 6733;
            this.chkALLCate.Text = "ALL";
            this.chkALLCate.UseVisualStyleBackColor = true;
            this.chkALLCate.CheckedChanged += new System.EventHandler(this.chkALLCate_CheckedChanged);
            // 
            // ChkProductList
            // 
            this.ChkProductList.BackColor = System.Drawing.Color.White;
            this.ChkProductList.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.ChkProductList.FormattingEnabled = true;
            this.ChkProductList.Location = new System.Drawing.Point(943, 42);
            this.ChkProductList.Name = "ChkProductList";
            this.ChkProductList.Size = new System.Drawing.Size(225, 47);
            this.ChkProductList.TabIndex = 6734;
            // 
            // FrmPurchaseBillEntryReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1215, 489);
            this.Controls.Add(this.ChkProductList);
            this.Controls.Add(this.chkALLCate);
            this.Controls.Add(this.BtnExcelExport);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.ChkDetail);
            this.Controls.Add(this.TxtAccName);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtAccCode);
            this.Controls.Add(this.CmbSGRNType);
            this.Controls.Add(this.label37);
            this.Controls.Add(this.TxtSGRNNo);
            this.Controls.Add(this.TxtSPartyName);
            this.Controls.Add(this.TxtSPartyCode);
            this.Controls.Add(this.label27);
            this.Controls.Add(this.TxtSBillNo);
            this.Controls.Add(this.label35);
            this.Controls.Add(this.txtSLocationName);
            this.Controls.Add(this.label26);
            this.Controls.Add(this.txtSLocationCode);
            this.Controls.Add(this.LblSPartyCode);
            this.Controls.Add(this.DTP4);
            this.Controls.Add(this.DTP3);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblTo);
            this.Controls.Add(this.LblFrom);
            this.Controls.Add(this.LblSVocherNo);
            this.Controls.Add(this.TxtSVocherNo);
            this.Controls.Add(this.GrdPurchaseBillEntry);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmPurchaseBillEntryReport";
            this.Text = "  Purchase Bill Report";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPurchaseBillEntryReport_FormClosing);
            this.Load += new System.EventHandler(this.FrmPurchaseBillEntryReport_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPurchaseBillEntry)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid GrdPurchaseBillEntry;
        private System.Windows.Forms.ComboBox CmbSGRNType;
        private System.Windows.Forms.Label label37;
        private System.Windows.Forms.TextBox TxtSGRNNo;
        private System.Windows.Forms.TextBox TxtSPartyName;
        private System.Windows.Forms.TextBox TxtSPartyCode;
        private System.Windows.Forms.Label label27;
        private System.Windows.Forms.TextBox TxtSBillNo;
        private System.Windows.Forms.Label label35;
        private System.Windows.Forms.TextBox txtSLocationName;
        private System.Windows.Forms.Label label26;
        private System.Windows.Forms.TextBox txtSLocationCode;
        private System.Windows.Forms.Label LblSPartyCode;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblSVocherNo;
        private System.Windows.Forms.TextBox TxtSVocherNo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtAccCode;
        private System.Windows.Forms.TextBox TxtAccName;
        private System.Windows.Forms.CheckBox ChkDetail;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.CheckBox chkALLCate;
        private System.Windows.Forms.CheckedListBox ChkProductList;
    }
}