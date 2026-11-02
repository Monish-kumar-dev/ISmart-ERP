namespace  SWOT_MFG

{
    partial class FrmPurchasBillPend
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPurchasBillPend));
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.LblJc = new System.Windows.Forms.Label();
            this.CmbJC = new System.Windows.Forms.ComboBox();
            this.radbtnNormal = new System.Windows.Forms.RadioButton();
            this.radbtnJC = new System.Windows.Forms.RadioButton();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.ChkAll = new System.Windows.Forms.CheckBox();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblInvType = new System.Windows.Forms.Label();
            this.CmbBillType = new System.Windows.Forms.ComboBox();
            this.GrdPurchasBillPend = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.button1 = new System.Windows.Forms.Button();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtSuppName = new System.Windows.Forms.TextBox();
            this.GrpLocation = new System.Windows.Forms.GroupBox();
            this.ChkListMainGroup = new System.Windows.Forms.CheckedListBox();
            this.ChkCat = new System.Windows.Forms.CheckBox();
            this.LblpoType = new System.Windows.Forms.Label();
            this.CmbPOType = new System.Windows.Forms.ComboBox();
            this.BtnRefress = new System.Windows.Forms.Button();
            this.label7 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BTnExport = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtGRNNo = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.LblPartyCode = new System.Windows.Forms.Label();
            this.TxtPartyName = new System.Windows.Forms.TextBox();
            this.TXtSupCo = new System.Windows.Forms.TextBox();
            this.TxtPartyCode = new System.Windows.Forms.TextBox();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPurchasBillPend)).BeginInit();
            this.groupBox2.SuspendLayout();
            this.GrpLocation.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.SuspendLayout();
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(680, 39);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 25);
            this.BtnCancel.TabIndex = 8;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Visible = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(850, 41);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 392;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Visible = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // CmbPrint
            // 
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(457, 43);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(121, 23);
            this.CmbPrint.TabIndex = 425;
            this.CmbPrint.Visible = false;
            this.CmbPrint.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbPrint_KeyDown);
            this.CmbPrint.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbPrint_KeyPress);
            // 
            // LblJc
            // 
            this.LblJc.AutoSize = true;
            this.LblJc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblJc.ForeColor = System.Drawing.Color.Black;
            this.LblJc.Location = new System.Drawing.Point(189, 20);
            this.LblJc.Name = "LblJc";
            this.LblJc.Size = new System.Drawing.Size(46, 15);
            this.LblJc.TabIndex = 433;
            this.LblJc.Text = "JC No :";
            this.LblJc.Visible = false;
            // 
            // CmbJC
            // 
            this.CmbJC.BackColor = System.Drawing.SystemColors.Window;
            this.CmbJC.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbJC.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbJC.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbJC.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbJC.Items.AddRange(new object[] {
            "1",
            "2",
            "3",
            "4",
            "5",
            "6",
            "7",
            "8",
            "9",
            "10",
            "11",
            "12",
            "13"});
            this.CmbJC.Location = new System.Drawing.Point(239, 17);
            this.CmbJC.Name = "CmbJC";
            this.CmbJC.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbJC.Size = new System.Drawing.Size(48, 23);
            this.CmbJC.TabIndex = 435;
            this.CmbJC.Tag = "S Invoice Type";
            this.CmbJC.Visible = false;
            this.CmbJC.SelectedValueChanged += new System.EventHandler(this.CmbJC_SelectedValueChanged);
            // 
            // radbtnNormal
            // 
            this.radbtnNormal.AutoSize = true;
            this.radbtnNormal.Location = new System.Drawing.Point(88, 15);
            this.radbtnNormal.Name = "radbtnNormal";
            this.radbtnNormal.Size = new System.Drawing.Size(66, 19);
            this.radbtnNormal.TabIndex = 448;
            this.radbtnNormal.TabStop = true;
            this.radbtnNormal.Text = "Normal";
            this.radbtnNormal.UseVisualStyleBackColor = true;
            this.radbtnNormal.Visible = false;
            this.radbtnNormal.CheckedChanged += new System.EventHandler(this.radbtnCategory_CheckedChanged);
            // 
            // radbtnJC
            // 
            this.radbtnJC.AutoSize = true;
            this.radbtnJC.Location = new System.Drawing.Point(32, 15);
            this.radbtnJC.Name = "radbtnJC";
            this.radbtnJC.Size = new System.Drawing.Size(39, 19);
            this.radbtnJC.TabIndex = 447;
            this.radbtnJC.TabStop = true;
            this.radbtnJC.Text = "JC";
            this.radbtnJC.UseVisualStyleBackColor = true;
            this.radbtnJC.Visible = false;
            this.radbtnJC.CheckedChanged += new System.EventHandler(this.radbtnState_CheckedChanged);
            // 
            // DTP2
            // 
            this.DTP2.Enabled = false;
            this.DTP2.Location = new System.Drawing.Point(636, 16);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 454;
            this.DTP2.Visible = false;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Enabled = false;
            this.DTP1.Location = new System.Drawing.Point(454, 16);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 21);
            this.DTP1.TabIndex = 453;
            this.DTP1.Visible = false;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(488, 18);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 452;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(291, 18);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 451;
            this.label1.Text = "From Date :";
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Enabled = false;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(547, 16);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 450;
            this.TxtTo.Tag = "";
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            this.TxtTo.Validated += new System.EventHandler(this.TxtTo_Validated);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Enabled = false;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(365, 16);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 449;
            this.TxtFrom.Tag = "";
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFrom_Validated);
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(424, 103);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(252, 21);
            this.TxtLocationName.TabIndex = 456;
            this.TxtLocationName.Visible = false;
            this.TxtLocationName.DoubleClick += new System.EventHandler(this.TxtLocationName_DoubleClick);
            this.TxtLocationName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationName_KeyDown);
            this.TxtLocationName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationName_KeyPress);
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(535, 251);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(80, 21);
            this.TxtLocationCode.TabIndex = 455;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.Visible = false;
            // 
            // ChkAll
            // 
            this.ChkAll.AutoSize = true;
            this.ChkAll.Location = new System.Drawing.Point(627, 252);
            this.ChkAll.Name = "ChkAll";
            this.ChkAll.Size = new System.Drawing.Size(47, 19);
            this.ChkAll.TabIndex = 458;
            this.ChkAll.Text = "ALL";
            this.ChkAll.UseVisualStyleBackColor = true;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.radbtnJC);
            this.groupBox1.Controls.Add(this.radbtnNormal);
            this.groupBox1.Location = new System.Drawing.Point(9, 1);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(173, 46);
            this.groupBox1.TabIndex = 472;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Report Type";
            this.groupBox1.Visible = false;
            // 
            // LblInvType
            // 
            this.LblInvType.AutoSize = true;
            this.LblInvType.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblInvType.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblInvType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInvType.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblInvType.Location = new System.Drawing.Point(665, 20);
            this.LblInvType.Name = "LblInvType";
            this.LblInvType.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblInvType.Size = new System.Drawing.Size(59, 15);
            this.LblInvType.TabIndex = 474;
            this.LblInvType.Text = "Bill Type :";
            // 
            // CmbBillType
            // 
            this.CmbBillType.BackColor = System.Drawing.SystemColors.Window;
            this.CmbBillType.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbBillType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbBillType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbBillType.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbBillType.Items.AddRange(new object[] {
            "Supplier",
            "SubContractor"});
            this.CmbBillType.Location = new System.Drawing.Point(727, 17);
            this.CmbBillType.Name = "CmbBillType";
            this.CmbBillType.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbBillType.Size = new System.Drawing.Size(147, 23);
            this.CmbBillType.TabIndex = 473;
            this.CmbBillType.Tag = "S Invoice Type";
            this.CmbBillType.SelectedIndexChanged += new System.EventHandler(this.CmbBillType_SelectedIndexChanged);
            // 
            // GrdPurchasBillPend
            // 
            this.GrdPurchasBillPend.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdPurchasBillPend.BackColorFixed = System.Drawing.Color.Purple;
            this.GrdPurchasBillPend.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdPurchasBillPend.ColumnInfo = resources.GetString("GrdPurchasBillPend.ColumnInfo");
            this.GrdPurchasBillPend.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdPurchasBillPend.FixedCols = 0;
            this.GrdPurchasBillPend.FixedRows = 4;
            this.GrdPurchasBillPend.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdPurchasBillPend.ForeColorFixed = System.Drawing.Color.White;
            this.GrdPurchasBillPend.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdPurchasBillPend.Location = new System.Drawing.Point(3, 17);
            this.GrdPurchasBillPend.Name = "GrdPurchasBillPend";
            this.GrdPurchasBillPend.NodeClosedPicture = null;
            this.GrdPurchasBillPend.NodeOpenPicture = null;
            this.GrdPurchasBillPend.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdPurchasBillPend.OutlineCol = 0;
            this.GrdPurchasBillPend.Rows = 4;
            this.GrdPurchasBillPend.Size = new System.Drawing.Size(1258, 430);
            this.GrdPurchasBillPend.StyleInfo = resources.GetString("GrdPurchasBillPend.StyleInfo");
            this.GrdPurchasBillPend.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdPurchasBillPend.TabIndex = 475;
            this.GrdPurchasBillPend.Tree.Column = 0;
            this.GrdPurchasBillPend.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.GrdPurchasBillPend.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdPurchasBillPend.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdPurchasBillPend_KeyDown);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(550, 487);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 32);
            this.BtnSubmit.TabIndex = 464;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            // 
            // button1
            // 
            this.button1.BackColor = System.Drawing.Color.White;
            this.button1.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("button1.BackgroundImage")));
            this.button1.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.button1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.button1.ForeColor = System.Drawing.Color.White;
            this.button1.Location = new System.Drawing.Point(650, 487);
            this.button1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.button1.Name = "button1";
            this.button1.Size = new System.Drawing.Size(100, 32);
            this.button1.TabIndex = 465;
            this.button1.Text = "&Cancel";
            this.button1.UseVisualStyleBackColor = false;
            this.button1.Click += new System.EventHandler(this.button1_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.label8);
            this.groupBox2.Controls.Add(this.TxtSuppName);
            this.groupBox2.Controls.Add(this.GrpLocation);
            this.groupBox2.Controls.Add(this.LblpoType);
            this.groupBox2.Controls.Add(this.CmbPOType);
            this.groupBox2.Controls.Add(this.BtnRefress);
            this.groupBox2.Controls.Add(this.label7);
            this.groupBox2.Controls.Add(this.label6);
            this.groupBox2.Controls.Add(this.label4);
            this.groupBox2.Controls.Add(this.DTP1);
            this.groupBox2.Controls.Add(this.DTP2);
            this.groupBox2.Controls.Add(this.TxtLocationName);
            this.groupBox2.Controls.Add(this.label1);
            this.groupBox2.Controls.Add(this.CmbJC);
            this.groupBox2.Controls.Add(this.TxtFrom);
            this.groupBox2.Controls.Add(this.LblJc);
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.TxtTo);
            this.groupBox2.Controls.Add(this.label5);
            this.groupBox2.Controls.Add(this.TxtItemCode);
            this.groupBox2.Controls.Add(this.BtnProcess);
            this.groupBox2.Controls.Add(this.LblInvType);
            this.groupBox2.Controls.Add(this.BTnExport);
            this.groupBox2.Controls.Add(this.CmbBillType);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.TxtGRNNo);
            this.groupBox2.Controls.Add(this.TxtItemName);
            this.groupBox2.Controls.Add(this.LblPartyCode);
            this.groupBox2.Controls.Add(this.TxtPartyName);
            this.groupBox2.Controls.Add(this.TXtSupCo);
            this.groupBox2.Controls.Add(this.TxtPartyCode);
            this.groupBox2.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox2.Location = new System.Drawing.Point(0, 0);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1264, 108);
            this.groupBox2.TabIndex = 476;
            this.groupBox2.TabStop = false;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label8.Cursor = System.Windows.Forms.Cursors.Default;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label8.Location = new System.Drawing.Point(646, 83);
            this.label8.Name = "label8";
            this.label8.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label8.Size = new System.Drawing.Size(80, 15);
            this.label8.TabIndex = 6648;
            this.label8.Text = "Party Name  :";
            // 
            // TxtSuppName
            // 
            this.TxtSuppName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSuppName.Location = new System.Drawing.Point(1084, 82);
            this.TxtSuppName.Name = "TxtSuppName";
            this.TxtSuppName.Size = new System.Drawing.Size(59, 21);
            this.TxtSuppName.TabIndex = 6647;
            this.TxtSuppName.Visible = false;
            this.TxtSuppName.DoubleClick += new System.EventHandler(this.TxtSuppName_DoubleClick);
            this.TxtSuppName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSuppName_KeyDown);
            this.TxtSuppName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSuppName_KeyPress);
            // 
            // GrpLocation
            // 
            this.GrpLocation.Controls.Add(this.ChkListMainGroup);
            this.GrpLocation.Controls.Add(this.ChkCat);
            this.GrpLocation.Location = new System.Drawing.Point(8, 0);
            this.GrpLocation.Name = "GrpLocation";
            this.GrpLocation.Size = new System.Drawing.Size(281, 90);
            this.GrpLocation.TabIndex = 6646;
            this.GrpLocation.TabStop = false;
            // 
            // ChkListMainGroup
            // 
            this.ChkListMainGroup.FormattingEnabled = true;
            this.ChkListMainGroup.Location = new System.Drawing.Point(54, 13);
            this.ChkListMainGroup.Name = "ChkListMainGroup";
            this.ChkListMainGroup.Size = new System.Drawing.Size(217, 68);
            this.ChkListMainGroup.TabIndex = 444;
            // 
            // ChkCat
            // 
            this.ChkCat.AutoSize = true;
            this.ChkCat.Location = new System.Drawing.Point(6, 43);
            this.ChkCat.Name = "ChkCat";
            this.ChkCat.Size = new System.Drawing.Size(39, 19);
            this.ChkCat.TabIndex = 445;
            this.ChkCat.Text = "All";
            this.ChkCat.UseVisualStyleBackColor = true;
            this.ChkCat.CheckedChanged += new System.EventHandler(this.ChkCat_CheckedChanged);
            // 
            // LblpoType
            // 
            this.LblpoType.AutoSize = true;
            this.LblpoType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblpoType.Location = new System.Drawing.Point(896, 17);
            this.LblpoType.Name = "LblpoType";
            this.LblpoType.Size = new System.Drawing.Size(62, 15);
            this.LblpoType.TabIndex = 6645;
            this.LblpoType.Text = "P.O Type :";
            // 
            // CmbPOType
            // 
            this.CmbPOType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPOType.Font = new System.Drawing.Font("Calibri", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbPOType.FormattingEnabled = true;
            this.CmbPOType.Items.AddRange(new object[] {
            "Select",
            "DOMESTIC",
            "ASSET",
            "IMPORT"});
            this.CmbPOType.Location = new System.Drawing.Point(962, 15);
            this.CmbPOType.Name = "CmbPOType";
            this.CmbPOType.Size = new System.Drawing.Size(181, 23);
            this.CmbPOType.TabIndex = 6644;
            // 
            // BtnRefress
            // 
            this.BtnRefress.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefress.Image = ((System.Drawing.Image)(resources.GetObject("BtnRefress.Image")));
            this.BtnRefress.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnRefress.Location = new System.Drawing.Point(1149, 46);
            this.BtnRefress.Name = "BtnRefress";
            this.BtnRefress.Size = new System.Drawing.Size(96, 27);
            this.BtnRefress.TabIndex = 487;
            this.BtnRefress.Text = "&Refresh";
            this.BtnRefress.UseVisualStyleBackColor = true;
            this.BtnRefress.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.Color.Blue;
            this.label7.Location = new System.Drawing.Point(677, 109);
            this.label7.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(12, 15);
            this.label7.TabIndex = 486;
            this.label7.Text = "*";
            this.label7.Visible = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(878, 19);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 485;
            this.label6.Text = "*";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(359, 99);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(60, 15);
            this.label4.TabIndex = 484;
            this.label4.Text = "Location :";
            this.label4.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(689, 53);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(37, 15);
            this.label5.TabIndex = 481;
            this.label5.Text = "Item :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.AcceptsReturn = true;
            this.TxtItemCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemCode.Location = new System.Drawing.Point(1149, 82);
            this.TxtItemCode.MaxLength = 25;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemCode.Size = new System.Drawing.Size(59, 21);
            this.TxtItemCode.TabIndex = 480;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.Visible = false;
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Image = ((System.Drawing.Image)(resources.GetObject("BtnProcess.Image")));
            this.BtnProcess.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnProcess.Location = new System.Drawing.Point(1047, 46);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(96, 27);
            this.BtnProcess.TabIndex = 475;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BTnExport
            // 
            this.BTnExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BTnExport.Image = ((System.Drawing.Image)(resources.GetObject("BTnExport.Image")));
            this.BTnExport.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BTnExport.Location = new System.Drawing.Point(1149, 12);
            this.BTnExport.Name = "BTnExport";
            this.BTnExport.Size = new System.Drawing.Size(96, 27);
            this.BTnExport.TabIndex = 474;
            this.BTnExport.Text = "&Export";
            this.BTnExport.UseVisualStyleBackColor = true;
            this.BTnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(362, 53);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(59, 15);
            this.label3.TabIndex = 483;
            this.label3.Text = "GRN No :";
            // 
            // TxtGRNNo
            // 
            this.TxtGRNNo.BackColor = System.Drawing.Color.White;
            this.TxtGRNNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtGRNNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtGRNNo.Location = new System.Drawing.Point(424, 51);
            this.TxtGRNNo.Name = "TxtGRNNo";
            this.TxtGRNNo.ReadOnly = true;
            this.TxtGRNNo.Size = new System.Drawing.Size(234, 21);
            this.TxtGRNNo.TabIndex = 482;
            this.TxtGRNNo.Tag = "";
            this.TxtGRNNo.DoubleClick += new System.EventHandler(this.TxtGRNNo_DoubleClick);
            this.TxtGRNNo.Enter += new System.EventHandler(this.TxtGRNNo_Enter);
            this.TxtGRNNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtGRNNo_KeyDown);
            this.TxtGRNNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtGRNNo_KeyPress);
            // 
            // TxtItemName
            // 
            this.TxtItemName.AcceptsReturn = true;
            this.TxtItemName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemName.Location = new System.Drawing.Point(729, 51);
            this.TxtItemName.MaxLength = 75;
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemName.Size = new System.Drawing.Size(292, 21);
            this.TxtItemName.TabIndex = 479;
            this.TxtItemName.Tag = "";
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            // 
            // LblPartyCode
            // 
            this.LblPartyCode.AutoSize = true;
            this.LblPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPartyCode.Location = new System.Drawing.Point(838, 53);
            this.LblPartyCode.Name = "LblPartyCode";
            this.LblPartyCode.Size = new System.Drawing.Size(40, 15);
            this.LblPartyCode.TabIndex = 478;
            this.LblPartyCode.Text = "Party :";
            this.LblPartyCode.Visible = false;
            // 
            // TxtPartyName
            // 
            this.TxtPartyName.BackColor = System.Drawing.Color.White;
            this.TxtPartyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartyName.Location = new System.Drawing.Point(730, 79);
            this.TxtPartyName.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPartyName.Multiline = true;
            this.TxtPartyName.Name = "TxtPartyName";
            this.TxtPartyName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPartyName.Size = new System.Drawing.Size(292, 21);
            this.TxtPartyName.TabIndex = 477;
            this.TxtPartyName.Tag = "";
            this.TxtPartyName.DoubleClick += new System.EventHandler(this.TxtPartyName_DoubleClick);
            this.TxtPartyName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPartyName_KeyDown);
            this.TxtPartyName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPartyName_KeyPress);
            // 
            // TXtSupCo
            // 
            this.TXtSupCo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TXtSupCo.Location = new System.Drawing.Point(1057, 81);
            this.TXtSupCo.Name = "TXtSupCo";
            this.TXtSupCo.Size = new System.Drawing.Size(92, 21);
            this.TXtSupCo.TabIndex = 6649;
            this.TXtSupCo.Visible = false;
            // 
            // TxtPartyCode
            // 
            this.TxtPartyCode.BackColor = System.Drawing.Color.White;
            this.TxtPartyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPartyCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtPartyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPartyCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtPartyCode.Location = new System.Drawing.Point(733, 79);
            this.TxtPartyCode.Margin = new System.Windows.Forms.Padding(4);
            this.TxtPartyCode.Name = "TxtPartyCode";
            this.TxtPartyCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtPartyCode.Size = new System.Drawing.Size(61, 21);
            this.TxtPartyCode.TabIndex = 476;
            this.TxtPartyCode.Tag = "S Party Code";
            this.TxtPartyCode.Visible = false;
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.GrdPurchasBillPend);
            this.groupBox3.Dock = System.Windows.Forms.DockStyle.Fill;
            this.groupBox3.Location = new System.Drawing.Point(0, 108);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(1264, 450);
            this.groupBox3.TabIndex = 477;
            this.groupBox3.TabStop = false;
            // 
            // FrmPurchasBillPend
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1264, 558);
            this.Controls.Add(this.groupBox3);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.BtnSubmit);
            this.Controls.Add(this.button1);
            this.Controls.Add(this.ChkAll);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPurchasBillPend";
            this.Text = "Purchase Bill Pending";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPurchasBillPend_FormClosing);
            this.Load += new System.EventHandler(this.FrmPurchasBillPend_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmPurchasBillPend_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPurchasBillPend)).EndInit();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.GrpLocation.ResumeLayout(false);
            this.GrpLocation.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Label LblJc;
        public System.Windows.Forms.ComboBox CmbJC;
        private System.Windows.Forms.RadioButton radbtnNormal;
        private System.Windows.Forms.RadioButton radbtnJC;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.CheckBox ChkAll;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button button1;
        private System.Windows.Forms.GroupBox groupBox1;
        public System.Windows.Forms.Label LblInvType;
        public System.Windows.Forms.ComboBox CmbBillType;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPurchasBillPend;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.Button BTnExport;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblPartyCode;
        public System.Windows.Forms.TextBox TxtPartyCode;
        public System.Windows.Forms.TextBox TxtPartyName;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox TxtItemName;
        public System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtGRNNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Button BtnRefress;
        private System.Windows.Forms.Label LblpoType;
        private System.Windows.Forms.ComboBox CmbPOType;
        private System.Windows.Forms.GroupBox GrpLocation;
        private System.Windows.Forms.CheckedListBox ChkListMainGroup;
        private System.Windows.Forms.CheckBox ChkCat;
        public System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox TxtSuppName;
        private System.Windows.Forms.TextBox TXtSupCo;

    }
}