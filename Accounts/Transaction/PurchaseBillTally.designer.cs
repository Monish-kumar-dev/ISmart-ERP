namespace SWOT_MFG
{
    partial class PurchaseBillTally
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(PurchaseBillTally));
            this.GrdInv = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.BtnExport = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.TxtBillNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.TxtVoucherNo = new System.Windows.Forms.TextBox();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtVendorCode = new System.Windows.Forms.TextBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.TxtVoucherDate = new System.Windows.Forms.TextBox();
            this.TxtBillDate = new System.Windows.Forms.TextBox();
            this.Dtp2 = new System.Windows.Forms.DateTimePicker();
            this.Dtp1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this._flex = new SWOT_MFG.C1FlexDataTree();
            this.label6 = new System.Windows.Forms.Label();
            this.TxtMaterialType = new System.Windows.Forms.TextBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).BeginInit();
            this.SuspendLayout();
            // 
            // GrdInv
            // 
            this.GrdInv.BackColor = System.Drawing.Color.White;
            this.GrdInv.BackColorAlternate = System.Drawing.Color.White;
            this.GrdInv.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdInv.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdInv.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdInv.ColumnInfo = "10,1,0,0,0,100,Columns:1{AllowDragging:False;}\t9{Style:\"Margins:1, 0, 0, 0;TextEf" +
    "fect:Flat;TextDirection:Normal;ImageAlign:Stretch;Trimming:None;\";}\t";
            this.GrdInv.ExplorerBar = C1.Win.C1FlexGrid.Classic.ExplorerBarSettings.flexExSortShow;
            this.GrdInv.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdInv.ForeColor = System.Drawing.Color.Black;
            this.GrdInv.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdInv.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdInv.GridColor = System.Drawing.Color.Wheat;
            this.GrdInv.GridColorFixed = System.Drawing.Color.Black;
            this.GrdInv.Location = new System.Drawing.Point(7, 118);
            this.GrdInv.Name = "GrdInv";
            this.GrdInv.NodeClosedPicture = null;
            this.GrdInv.NodeOpenPicture = null;
            this.GrdInv.OutlineCol = -1;
            this.GrdInv.Size = new System.Drawing.Size(1182, 450);
            this.GrdInv.StyleInfo = resources.GetString("GrdInv.StyleInfo");
            this.GrdInv.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdInv.TabIndex = 467;
            this.GrdInv.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(937, 61);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 25);
            this.BtnExport.TabIndex = 465;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(795, 35);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(114, 21);
            this.CmbPrint.TabIndex = 464;
            this.CmbPrint.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbPrint_KeyDown);
            this.CmbPrint.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbPrint_KeyPress);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1023, 60);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 461;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // TxtBillNo
            // 
            this.TxtBillNo.BackColor = System.Drawing.Color.White;
            this.TxtBillNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBillNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBillNo.Location = new System.Drawing.Point(103, 70);
            this.TxtBillNo.Name = "TxtBillNo";
            this.TxtBillNo.ReadOnly = true;
            this.TxtBillNo.Size = new System.Drawing.Size(110, 21);
            this.TxtBillNo.TabIndex = 456;
            this.TxtBillNo.Tag = "";
            this.TxtBillNo.DoubleClick += new System.EventHandler(this.TxtBillNo_DoubleClick);
            this.TxtBillNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtBillNo_KeyDown);
            this.TxtBillNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBillNo_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(51, 72);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(49, 15);
            this.label3.TabIndex = 457;
            this.label3.Text = "Bill No :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(609, 39);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 453;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(419, 39);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 452;
            this.label1.Text = "From Date :";
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblCustCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCustCode.Location = new System.Drawing.Point(25, 42);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCustCode.Size = new System.Drawing.Size(77, 15);
            this.LblCustCode.TabIndex = 449;
            this.LblCustCode.Text = "Voucher No :";
            // 
            // TxtVoucherNo
            // 
            this.TxtVoucherNo.AcceptsReturn = true;
            this.TxtVoucherNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtVoucherNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVoucherNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtVoucherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVoucherNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtVoucherNo.Location = new System.Drawing.Point(104, 39);
            this.TxtVoucherNo.MaxLength = 25;
            this.TxtVoucherNo.Name = "TxtVoucherNo";
            this.TxtVoucherNo.ReadOnly = true;
            this.TxtVoucherNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtVoucherNo.Size = new System.Drawing.Size(184, 21);
            this.TxtVoucherNo.TabIndex = 448;
            this.TxtVoucherNo.Tag = "";
            this.TxtVoucherNo.DoubleClick += new System.EventHandler(this.TxtVoucherNo_DoubleClick);
            this.TxtVoucherNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtVoucherNo_KeyDown);
            this.TxtVoucherNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtVoucherNo_KeyPress);
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(407, 10);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(105, 15);
            this.lblHelp.TabIndex = 446;
            this.lblHelp.Text = "Press F1 For Help";
            this.lblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(207, 8);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(184, 21);
            this.TxtLocationName.TabIndex = 443;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(105, 8);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(112, 21);
            this.TxtLocationCode.TabIndex = 442;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(10, 10);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 444;
            this.LblLoc.Text = "Location Code :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(394, 11);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 445;
            this.label4.Text = "*";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(1023, 29);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 25);
            this.BtnCancel.TabIndex = 441;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(937, 29);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(80, 25);
            this.BtnProcess.TabIndex = 440;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(407, 71);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(84, 15);
            this.label5.TabIndex = 472;
            this.label5.Text = "Vendor Code :";
            this.label5.Click += new System.EventHandler(this.label5_Click);
            // 
            // TxtVendorCode
            // 
            this.TxtVendorCode.BackColor = System.Drawing.Color.White;
            this.TxtVendorCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVendorCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVendorCode.Location = new System.Drawing.Point(494, 68);
            this.TxtVendorCode.Name = "TxtVendorCode";
            this.TxtVendorCode.ReadOnly = true;
            this.TxtVendorCode.Size = new System.Drawing.Size(283, 21);
            this.TxtVendorCode.TabIndex = 473;
            this.TxtVendorCode.Tag = "";
            this.TxtVendorCode.TextChanged += new System.EventHandler(this.TxtVendorCode_TextChanged);
            this.TxtVendorCode.DoubleClick += new System.EventHandler(this.TxtVendorCode_DoubleClick);
            this.TxtVendorCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtVendorCode_KeyDown);
            this.TxtVendorCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtVendorCode_KeyPress);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.AcceptsReturn = true;
            this.TxtAccYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtAccYear.Location = new System.Drawing.Point(806, 65);
            this.TxtAccYear.MaxLength = 25;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtAccYear.Size = new System.Drawing.Size(89, 21);
            this.TxtAccYear.TabIndex = 474;
            this.TxtAccYear.Tag = "";
            this.TxtAccYear.Visible = false;
            this.TxtAccYear.TextChanged += new System.EventHandler(this.TxtAccYear_TextChanged);
            // 
            // TxtVoucherDate
            // 
            this.TxtVoucherDate.AcceptsReturn = true;
            this.TxtVoucherDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtVoucherDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVoucherDate.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtVoucherDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVoucherDate.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtVoucherDate.Location = new System.Drawing.Point(207, 39);
            this.TxtVoucherDate.MaxLength = 25;
            this.TxtVoucherDate.Name = "TxtVoucherDate";
            this.TxtVoucherDate.ReadOnly = true;
            this.TxtVoucherDate.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtVoucherDate.Size = new System.Drawing.Size(184, 21);
            this.TxtVoucherDate.TabIndex = 475;
            this.TxtVoucherDate.Tag = "";
            // 
            // TxtBillDate
            // 
            this.TxtBillDate.BackColor = System.Drawing.Color.White;
            this.TxtBillDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBillDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBillDate.Location = new System.Drawing.Point(206, 70);
            this.TxtBillDate.Name = "TxtBillDate";
            this.TxtBillDate.ReadOnly = true;
            this.TxtBillDate.Size = new System.Drawing.Size(184, 21);
            this.TxtBillDate.TabIndex = 476;
            this.TxtBillDate.Tag = "";
            // 
            // Dtp2
            // 
            this.Dtp2.Location = new System.Drawing.Point(761, 37);
            this.Dtp2.Name = "Dtp2";
            this.Dtp2.Size = new System.Drawing.Size(19, 20);
            this.Dtp2.TabIndex = 482;
            this.Dtp2.ValueChanged += new System.EventHandler(this.Dtp2_ValueChanged);
            // 
            // Dtp1
            // 
            this.Dtp1.Location = new System.Drawing.Point(583, 37);
            this.Dtp1.Name = "Dtp1";
            this.Dtp1.Size = new System.Drawing.Size(19, 20);
            this.Dtp1.TabIndex = 481;
            this.Dtp1.ValueChanged += new System.EventHandler(this.Dtp1_ValueChanged);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(672, 37);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.ReadOnly = true;
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 480;
            this.TxtTo.Tag = "S Location";
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(494, 37);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.ReadOnly = true;
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 479;
            this.TxtFrom.Tag = "S Location";
            // 
            // _flex
            // 
            this._flex.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.Rows;
            this._flex.AllowEditing = false;
            this._flex.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.None;
            this._flex.ColumnInfo = "10,1,0,0,0,130,Columns:0{Width:34;Style:\"ImageAlign:RightCenter;\";}\t";
            this._flex.DrawMode = C1.Win.C1FlexGrid.DrawModeEnum.OwnerDraw;
            this._flex.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this._flex.HighLight = C1.Win.C1FlexGrid.HighLightEnum.WithFocus;
            this._flex.Location = new System.Drawing.Point(223, 243);
            this._flex.Name = "_flex";
            this._flex.Rows.DefaultSize = 26;
            this._flex.ShowCursor = true;
            this._flex.Size = new System.Drawing.Size(364, 105);
            this._flex.StyleInfo = resources.GetString("_flex.StyleInfo");
            this._flex.TabIndex = 466;
            this._flex.Visible = false;
            this._flex.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2010Black;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(577, 11);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(87, 15);
            this.label6.TabIndex = 483;
            this.label6.Text = "Material Type :";
            // 
            // TxtMaterialType
            // 
            this.TxtMaterialType.Location = new System.Drawing.Point(672, 10);
            this.TxtMaterialType.Name = "TxtMaterialType";
            this.TxtMaterialType.Size = new System.Drawing.Size(108, 20);
            this.TxtMaterialType.TabIndex = 484;
            this.TxtMaterialType.DoubleClick += new System.EventHandler(this.TxtMaterialType_DoubleClick);
            this.TxtMaterialType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtMaterialType_KeyDown);
            this.TxtMaterialType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtMaterialType_KeyPress);
            // 
            // PurchaseBillTally
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1197, 590);
            this.Controls.Add(this.TxtMaterialType);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.Dtp2);
            this.Controls.Add(this.Dtp1);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.TxtBillDate);
            this.Controls.Add(this.TxtVoucherDate);
            this.Controls.Add(this.TxtAccYear);
            this.Controls.Add(this.TxtVendorCode);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.GrdInv);
            this.Controls.Add(this._flex);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.TxtBillNo);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.LblCustCode);
            this.Controls.Add(this.TxtVoucherNo);
            this.Controls.Add(this.lblHelp);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.LblLoc);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "PurchaseBillTally";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "Tally Purchase";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.PurchaseBillTallySummary_FormClosing);
            this.Load += new System.EventHandler(this.PurchaseBillTallySummary_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.PurchaseBillTallySummary_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdInv;
        private SWOT_MFG.C1FlexDataTree _flex;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.TextBox TxtBillNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        public System.Windows.Forms.Label LblCustCode;
        public System.Windows.Forms.TextBox TxtVoucherNo;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLoc;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox TxtVendorCode;
        public System.Windows.Forms.TextBox TxtAccYear;
        public System.Windows.Forms.TextBox TxtVoucherDate;
        private System.Windows.Forms.TextBox TxtBillDate;
        private System.Windows.Forms.DateTimePicker Dtp2;
        private System.Windows.Forms.DateTimePicker Dtp1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.TextBox TxtMaterialType;
    }
}