namespace  SWOT_MFG

{
    partial class FrmTargetVsActual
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTargetVsActual));
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.LblJc = new System.Windows.Forms.Label();
            this.CmbJCFrom = new System.Windows.Forms.ComboBox();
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
            this.label4 = new System.Windows.Forms.Label();
            this.CmbJCTo = new System.Windows.Forms.ComboBox();
            this.label6 = new System.Windows.Forms.Label();
            this.GrdTargetVsActual = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this.button2 = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcessData = new System.Windows.Forms.Button();
            this.CmbProduct = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.ChkSAll = new System.Windows.Forms.CheckBox();
            this.ChkGrowth = new System.Windows.Forms.CheckBox();
            this.ChkActualPer = new System.Windows.Forms.CheckBox();
            this.ChkAchtual = new System.Windows.Forms.CheckBox();
            this.ChkProj = new System.Windows.Forms.CheckBox();
            this.groupBox5 = new System.Windows.Forms.GroupBox();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtDealName = new System.Windows.Forms.TextBox();
            this.Lblhp1 = new System.Windows.Forms.Label();
            this.TxtDealCode = new System.Windows.Forms.TextBox();
            this.LblDeal = new System.Windows.Forms.Label();
            this.LblSupplier = new System.Windows.Forms.Label();
            this.groupBox3 = new System.Windows.Forms.GroupBox();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTargetVsActual)).BeginInit();
            this.groupBox2.SuspendLayout();
            this.groupBox5.SuspendLayout();
            this.groupBox3.SuspendLayout();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(602, 38);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(80, 25);
            this.BtnProcess.TabIndex = 7;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Visible = false;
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
            this.LblJc.Location = new System.Drawing.Point(27, 16);
            this.LblJc.Name = "LblJc";
            this.LblJc.Size = new System.Drawing.Size(59, 15);
            this.LblJc.TabIndex = 433;
            this.LblJc.Text = "From JC :";
            // 
            // CmbJCFrom
            // 
            this.CmbJCFrom.BackColor = System.Drawing.SystemColors.Window;
            this.CmbJCFrom.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbJCFrom.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbJCFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbJCFrom.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbJCFrom.Items.AddRange(new object[] {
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
            this.CmbJCFrom.Location = new System.Drawing.Point(92, 12);
            this.CmbJCFrom.Name = "CmbJCFrom";
            this.CmbJCFrom.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbJCFrom.Size = new System.Drawing.Size(48, 23);
            this.CmbJCFrom.TabIndex = 435;
            this.CmbJCFrom.Tag = "S Invoice Type";
            this.CmbJCFrom.SelectedValueChanged += new System.EventHandler(this.CmbJC_SelectedValueChanged);
            // 
            // radbtnNormal
            // 
            this.radbtnNormal.AutoSize = true;
            this.radbtnNormal.Location = new System.Drawing.Point(76, 28);
            this.radbtnNormal.Name = "radbtnNormal";
            this.radbtnNormal.Size = new System.Drawing.Size(58, 17);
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
            this.radbtnJC.Location = new System.Drawing.Point(20, 28);
            this.radbtnJC.Name = "radbtnJC";
            this.radbtnJC.Size = new System.Drawing.Size(37, 17);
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
            this.DTP2.Location = new System.Drawing.Point(278, 57);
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
            this.DTP1.Location = new System.Drawing.Point(140, 57);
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
            this.label2.Location = new System.Drawing.Point(161, 59);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(27, 15);
            this.label2.TabIndex = 452;
            this.label2.Text = "To :";
            this.label2.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(20, 59);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(42, 15);
            this.label1.TabIndex = 451;
            this.label1.Text = "From :";
            this.label1.Visible = false;
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Enabled = false;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(191, 57);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.ReadOnly = true;
            this.TxtTo.Size = new System.Drawing.Size(89, 21);
            this.TxtTo.TabIndex = 450;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.Visible = false;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.Validated += new System.EventHandler(this.TxtTo_Validated);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Enabled = false;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(65, 57);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.ReadOnly = true;
            this.TxtFrom.Size = new System.Drawing.Size(89, 21);
            this.TxtFrom.TabIndex = 449;
            this.TxtFrom.Tag = "";
            this.TxtFrom.Visible = false;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFrom_Validated);
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(611, 251);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(154, 21);
            this.TxtLocationName.TabIndex = 456;
            this.TxtLocationName.Visible = false;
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
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.radbtnJC);
            this.groupBox1.Controls.Add(this.radbtnNormal);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Location = new System.Drawing.Point(272, 5);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(275, 19);
            this.groupBox1.TabIndex = 472;
            this.groupBox1.TabStop = false;
            this.groupBox1.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(112, 4);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(79, 15);
            this.label4.TabIndex = 479;
            this.label4.Text = "CALENDAR";
            // 
            // CmbJCTo
            // 
            this.CmbJCTo.BackColor = System.Drawing.SystemColors.Window;
            this.CmbJCTo.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbJCTo.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbJCTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbJCTo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbJCTo.Items.AddRange(new object[] {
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
            this.CmbJCTo.Location = new System.Drawing.Point(217, 12);
            this.CmbJCTo.Name = "CmbJCTo";
            this.CmbJCTo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbJCTo.Size = new System.Drawing.Size(48, 23);
            this.CmbJCTo.TabIndex = 481;
            this.CmbJCTo.Tag = "S Invoice Type";
            this.CmbJCTo.SelectedValueChanged += new System.EventHandler(this.CmbJCTo_SelectedValueChanged);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Black;
            this.label6.Location = new System.Drawing.Point(170, 15);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(44, 15);
            this.label6.TabIndex = 480;
            this.label6.Text = "To JC :";
            // 
            // GrdTargetVsActual
            // 
            this.GrdTargetVsActual.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdTargetVsActual.BackColor = System.Drawing.Color.White;
            this.GrdTargetVsActual.BackColorAlternate = System.Drawing.Color.White;
            this.GrdTargetVsActual.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdTargetVsActual.ColumnInfo = "10,0,0,0,0,95,Columns:";
            this.GrdTargetVsActual.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdTargetVsActual.FixedCols = 0;
            this.GrdTargetVsActual.FixedRows = 3;
            this.GrdTargetVsActual.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdTargetVsActual.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdTargetVsActual.Location = new System.Drawing.Point(3, 17);
            this.GrdTargetVsActual.Name = "GrdTargetVsActual";
            this.GrdTargetVsActual.NodeClosedPicture = null;
            this.GrdTargetVsActual.NodeOpenPicture = null;
            this.GrdTargetVsActual.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarNone;
            this.GrdTargetVsActual.OutlineCol = 0;
            this.GrdTargetVsActual.Rows = 3;
            this.GrdTargetVsActual.Size = new System.Drawing.Size(1255, 441);
            this.GrdTargetVsActual.StyleInfo = resources.GetString("GrdTargetVsActual.StyleInfo");
            this.GrdTargetVsActual.TabIndex = 475;
            this.GrdTargetVsActual.Tree.Column = 0;
            this.GrdTargetVsActual.Tree.Style = C1.Win.C1FlexGrid.TreeStyleFlags.None;
            this.GrdTargetVsActual.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdTargetVsActual.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdTargetVsActual_KeyDown);
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.BtnExcelExport);
            this.groupBox2.Controls.Add(this.button2);
            this.groupBox2.Controls.Add(this.BtnRefresh);
            this.groupBox2.Controls.Add(this.BtnProcessData);
            this.groupBox2.Controls.Add(this.CmbProduct);
            this.groupBox2.Controls.Add(this.label3);
            this.groupBox2.Controls.Add(this.ChkSAll);
            this.groupBox2.Controls.Add(this.ChkGrowth);
            this.groupBox2.Controls.Add(this.ChkActualPer);
            this.groupBox2.Controls.Add(this.ChkAchtual);
            this.groupBox2.Controls.Add(this.ChkProj);
            this.groupBox2.Controls.Add(this.CmbJCTo);
            this.groupBox2.Controls.Add(this.label6);
            this.groupBox2.Controls.Add(this.CmbJCFrom);
            this.groupBox2.Controls.Add(this.LblJc);
            this.groupBox2.Location = new System.Drawing.Point(1, -5);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1258, 66);
            this.groupBox2.TabIndex = 476;
            this.groupBox2.TabStop = false;
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Image = ((System.Drawing.Image)(resources.GetObject("BtnExcelExport.Image")));
            this.BtnExcelExport.Location = new System.Drawing.Point(985, 32);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(33, 28);
            this.BtnExcelExport.TabIndex = 490;
            // 
            // button2
            // 
            this.button2.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.button2.Image = ((System.Drawing.Image)(resources.GetObject("button2.Image")));
            this.button2.Location = new System.Drawing.Point(1022, 32);
            this.button2.Name = "button2";
            this.button2.Size = new System.Drawing.Size(33, 28);
            this.button2.TabIndex = 489;
            // 
            // BtnRefresh
            // 
            this.BtnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnRefresh.Image = ((System.Drawing.Image)(resources.GetObject("BtnRefresh.Image")));
            this.BtnRefresh.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnRefresh.Location = new System.Drawing.Point(885, 32);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(96, 27);
            this.BtnRefresh.TabIndex = 479;
            this.BtnRefresh.Text = "&Refresh";
            this.BtnRefresh.UseVisualStyleBackColor = true;
            this.BtnRefresh.Click += new System.EventHandler(this.BtnRefresh_Click);
            // 
            // BtnProcessData
            // 
            this.BtnProcessData.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcessData.Image = ((System.Drawing.Image)(resources.GetObject("BtnProcessData.Image")));
            this.BtnProcessData.ImageAlign = System.Drawing.ContentAlignment.MiddleLeft;
            this.BtnProcessData.Location = new System.Drawing.Point(785, 32);
            this.BtnProcessData.Name = "BtnProcessData";
            this.BtnProcessData.Size = new System.Drawing.Size(96, 27);
            this.BtnProcessData.TabIndex = 478;
            this.BtnProcessData.Text = "&Process";
            this.BtnProcessData.UseVisualStyleBackColor = true;
            this.BtnProcessData.Click += new System.EventHandler(this.BtnProcessData_Click);
            // 
            // CmbProduct
            // 
            this.CmbProduct.BackColor = System.Drawing.SystemColors.Window;
            this.CmbProduct.Cursor = System.Windows.Forms.Cursors.Default;
            this.CmbProduct.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbProduct.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbProduct.ForeColor = System.Drawing.SystemColors.WindowText;
            this.CmbProduct.Items.AddRange(new object[] {
            "Open"});
            this.CmbProduct.Location = new System.Drawing.Point(92, 38);
            this.CmbProduct.Name = "CmbProduct";
            this.CmbProduct.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.CmbProduct.Size = new System.Drawing.Size(275, 23);
            this.CmbProduct.TabIndex = 492;
            this.CmbProduct.Tag = "S Invoice Type";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Black;
            this.label3.Location = new System.Drawing.Point(33, 41);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(55, 15);
            this.label3.TabIndex = 491;
            this.label3.Text = "Product :";
            // 
            // ChkSAll
            // 
            this.ChkSAll.AutoSize = true;
            this.ChkSAll.Location = new System.Drawing.Point(609, 14);
            this.ChkSAll.Name = "ChkSAll";
            this.ChkSAll.Size = new System.Drawing.Size(76, 19);
            this.ChkSAll.TabIndex = 488;
            this.ChkSAll.Text = "Select All";
            this.ChkSAll.UseVisualStyleBackColor = true;
            this.ChkSAll.CheckedChanged += new System.EventHandler(this.ChkSAll_CheckedChanged);
            // 
            // ChkGrowth
            // 
            this.ChkGrowth.AutoSize = true;
            this.ChkGrowth.Location = new System.Drawing.Point(419, 39);
            this.ChkGrowth.Name = "ChkGrowth";
            this.ChkGrowth.Size = new System.Drawing.Size(65, 19);
            this.ChkGrowth.TabIndex = 487;
            this.ChkGrowth.Text = "Growth";
            this.ChkGrowth.UseVisualStyleBackColor = true;
            // 
            // ChkActualPer
            // 
            this.ChkActualPer.AutoSize = true;
            this.ChkActualPer.Location = new System.Drawing.Point(506, 39);
            this.ChkActualPer.Name = "ChkActualPer";
            this.ChkActualPer.Size = new System.Drawing.Size(111, 19);
            this.ChkActualPer.TabIndex = 486;
            this.ChkActualPer.Text = "Achivement (%)";
            this.ChkActualPer.UseVisualStyleBackColor = true;
            // 
            // ChkAchtual
            // 
            this.ChkAchtual.AutoSize = true;
            this.ChkAchtual.Location = new System.Drawing.Point(506, 14);
            this.ChkAchtual.Name = "ChkAchtual";
            this.ChkAchtual.Size = new System.Drawing.Size(89, 19);
            this.ChkAchtual.TabIndex = 485;
            this.ChkAchtual.Text = "Achivement";
            this.ChkAchtual.UseVisualStyleBackColor = true;
            // 
            // ChkProj
            // 
            this.ChkProj.AutoSize = true;
            this.ChkProj.Location = new System.Drawing.Point(419, 14);
            this.ChkProj.Name = "ChkProj";
            this.ChkProj.Size = new System.Drawing.Size(81, 19);
            this.ChkProj.TabIndex = 484;
            this.ChkProj.Text = "Projection";
            this.ChkProj.UseVisualStyleBackColor = true;
            // 
            // groupBox5
            // 
            this.groupBox5.Controls.Add(this.label5);
            this.groupBox5.Controls.Add(this.TxtDealName);
            this.groupBox5.Controls.Add(this.Lblhp1);
            this.groupBox5.Controls.Add(this.TxtDealCode);
            this.groupBox5.Controls.Add(this.LblDeal);
            this.groupBox5.Controls.Add(this.LblSupplier);
            this.groupBox5.Location = new System.Drawing.Point(550, 5);
            this.groupBox5.Name = "groupBox5";
            this.groupBox5.Size = new System.Drawing.Size(455, 19);
            this.groupBox5.TabIndex = 476;
            this.groupBox5.TabStop = false;
            this.groupBox5.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(151, 10);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(94, 15);
            this.label5.TabIndex = 482;
            this.label5.Text = "FILTERATION";
            // 
            // TxtDealName
            // 
            this.TxtDealName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDealName.Location = new System.Drawing.Point(63, 51);
            this.TxtDealName.Name = "TxtDealName";
            this.TxtDealName.Size = new System.Drawing.Size(275, 21);
            this.TxtDealName.TabIndex = 478;
            this.TxtDealName.DoubleClick += new System.EventHandler(this.TxtDealName_DoubleClick);
            this.TxtDealName.Enter += new System.EventHandler(this.TxtDealName_Enter);
            this.TxtDealName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDealName_KeyDown);
            this.TxtDealName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDealName_KeyPress);
            this.TxtDealName.Leave += new System.EventHandler(this.TxtDealName_Leave);
            // 
            // Lblhp1
            // 
            this.Lblhp1.AutoSize = true;
            this.Lblhp1.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Lblhp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblhp1.ForeColor = System.Drawing.Color.Blue;
            this.Lblhp1.Location = new System.Drawing.Point(342, 53);
            this.Lblhp1.Name = "Lblhp1";
            this.Lblhp1.Size = new System.Drawing.Size(105, 15);
            this.Lblhp1.TabIndex = 453;
            this.Lblhp1.Text = "Press F1 For Help";
            this.Lblhp1.Visible = false;
            // 
            // TxtDealCode
            // 
            this.TxtDealCode.Location = new System.Drawing.Point(69, 51);
            this.TxtDealCode.Name = "TxtDealCode";
            this.TxtDealCode.Size = new System.Drawing.Size(73, 21);
            this.TxtDealCode.TabIndex = 477;
            this.TxtDealCode.Visible = false;
            // 
            // LblDeal
            // 
            this.LblDeal.AutoSize = true;
            this.LblDeal.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblDeal.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeal.Location = new System.Drawing.Point(9, 52);
            this.LblDeal.Name = "LblDeal";
            this.LblDeal.Size = new System.Drawing.Size(50, 15);
            this.LblDeal.TabIndex = 479;
            this.LblDeal.Text = "Dealer :";
            // 
            // LblSupplier
            // 
            this.LblSupplier.AutoSize = true;
            this.LblSupplier.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.LblSupplier.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSupplier.Location = new System.Drawing.Point(9, 53);
            this.LblSupplier.Name = "LblSupplier";
            this.LblSupplier.Size = new System.Drawing.Size(52, 15);
            this.LblSupplier.TabIndex = 481;
            this.LblSupplier.Text = "Search :";
            // 
            // groupBox3
            // 
            this.groupBox3.Controls.Add(this.GrdTargetVsActual);
            this.groupBox3.Location = new System.Drawing.Point(1, 59);
            this.groupBox3.Name = "groupBox3";
            this.groupBox3.Size = new System.Drawing.Size(1261, 461);
            this.groupBox3.TabIndex = 477;
            this.groupBox3.TabStop = false;
            // 
            // FrmTargetVsActual
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(1261, 522);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox3);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.ChkAll);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.groupBox5);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTargetVsActual";
            this.Text = "Sales Target Vs Actual";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTargetVsActual_FormClosing);
            this.Load += new System.EventHandler(this.FrmTargetVsActual_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmTargetVsActual_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTargetVsActual)).EndInit();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            this.groupBox5.ResumeLayout(false);
            this.groupBox5.PerformLayout();
            this.groupBox3.ResumeLayout(false);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Label LblJc;
        public System.Windows.Forms.ComboBox CmbJCFrom;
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
        private System.Windows.Forms.GroupBox groupBox1;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdTargetVsActual;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.GroupBox groupBox3;
        private System.Windows.Forms.GroupBox groupBox5;
        private System.Windows.Forms.Label Lblhp1;
        private System.Windows.Forms.Label LblDeal;
        private System.Windows.Forms.TextBox TxtDealName;
        private System.Windows.Forms.TextBox TxtDealCode;
        private System.Windows.Forms.Label LblSupplier;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Button BtnProcessData;
        public System.Windows.Forms.ComboBox CmbJCTo;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.CheckBox ChkSAll;
        private System.Windows.Forms.CheckBox ChkGrowth;
        private System.Windows.Forms.CheckBox ChkActualPer;
        private System.Windows.Forms.CheckBox ChkAchtual;
        private System.Windows.Forms.CheckBox ChkProj;
        private System.Windows.Forms.Button BtnExcelExport;
        private System.Windows.Forms.Button button2;
        public System.Windows.Forms.ComboBox CmbProduct;
        private System.Windows.Forms.Label label3;

    }
}