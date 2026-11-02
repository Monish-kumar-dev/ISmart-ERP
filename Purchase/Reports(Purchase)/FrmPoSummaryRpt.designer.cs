namespace SWOT_MFG
{
    partial class FrmPoSummaryRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPoSummaryRpt));
            this.GrpPOSumRpt = new System.Windows.Forms.GroupBox();
            this.panel1 = new System.Windows.Forms.Panel();
            this.comboBox1 = new System.Windows.Forms.ComboBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtCostCenter = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.lblhelpmaterial = new System.Windows.Forms.Label();
            this.txtMaterial = new System.Windows.Forms.TextBox();
            this.lblMaterial = new System.Windows.Forms.Label();
            this.LblPoType = new System.Windows.Forms.Label();
            this.CmbPoType = new System.Windows.Forms.ComboBox();
            this.label6 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.BtnExcelExport = new System.Windows.Forms.Button();
            this._btnPrint = new System.Windows.Forms.Button();
            this.lblHelp = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblSuppName = new System.Windows.Forms.Label();
            this.LbPoNo = new System.Windows.Forms.Label();
            this.txtPoNo = new System.Windows.Forms.TextBox();
            this.btnRefresh = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtSuppName = new System.Windows.Forms.TextBox();
            this.txtSuppCode = new System.Windows.Forms.TextBox();
            this._POSummFlex = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrdPOFlx = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.GrpPOSumRpt.SuspendLayout();
            this.panel1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this._POSummFlex)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // GrpPOSumRpt
            // 
            this.GrpPOSumRpt.Controls.Add(this.panel1);
            this.GrpPOSumRpt.Controls.Add(this._POSummFlex);
            this.GrpPOSumRpt.Location = new System.Drawing.Point(-2, -9);
            this.GrpPOSumRpt.Name = "GrpPOSumRpt";
            this.GrpPOSumRpt.Size = new System.Drawing.Size(1297, 121);
            this.GrpPOSumRpt.TabIndex = 0;
            this.GrpPOSumRpt.TabStop = false;
            // 
            // panel1
            // 
            this.panel1.Controls.Add(this.comboBox1);
            this.panel1.Controls.Add(this.label7);
            this.panel1.Controls.Add(this.label2);
            this.panel1.Controls.Add(this.TxtCostCenter);
            this.panel1.Controls.Add(this.label5);
            this.panel1.Controls.Add(this.lblhelpmaterial);
            this.panel1.Controls.Add(this.txtMaterial);
            this.panel1.Controls.Add(this.lblMaterial);
            this.panel1.Controls.Add(this.LblPoType);
            this.panel1.Controls.Add(this.CmbPoType);
            this.panel1.Controls.Add(this.label6);
            this.panel1.Controls.Add(this.CmbType);
            this.panel1.Controls.Add(this.BtnExcelExport);
            this.panel1.Controls.Add(this._btnPrint);
            this.panel1.Controls.Add(this.lblHelp);
            this.panel1.Controls.Add(this.label1);
            this.panel1.Controls.Add(this.LblSDate);
            this.panel1.Controls.Add(this.DTP2);
            this.panel1.Controls.Add(this.DTP1);
            this.panel1.Controls.Add(this.TxtTo);
            this.panel1.Controls.Add(this.TxtFrom);
            this.panel1.Controls.Add(this.LblTo);
            this.panel1.Controls.Add(this.LblFrom);
            this.panel1.Controls.Add(this.label3);
            this.panel1.Controls.Add(this.TxtLocationName);
            this.panel1.Controls.Add(this.TxtLocationCode);
            this.panel1.Controls.Add(this.LblSuppName);
            this.panel1.Controls.Add(this.LbPoNo);
            this.panel1.Controls.Add(this.txtPoNo);
            this.panel1.Controls.Add(this.btnRefresh);
            this.panel1.Controls.Add(this.label4);
            this.panel1.Controls.Add(this.BtnProcess);
            this.panel1.Controls.Add(this.TxtItemCode);
            this.panel1.Controls.Add(this.TxtItemName);
            this.panel1.Controls.Add(this.TxtSuppName);
            this.panel1.Controls.Add(this.txtSuppCode);
            this.panel1.Dock = System.Windows.Forms.DockStyle.Top;
            this.panel1.Location = new System.Drawing.Point(3, 17);
            this.panel1.Name = "panel1";
            this.panel1.Size = new System.Drawing.Size(1291, 98);
            this.panel1.TabIndex = 110;
            // 
            // comboBox1
            // 
            this.comboBox1.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.comboBox1.FormattingEnabled = true;
            this.comboBox1.Items.AddRange(new object[] {
            "Pending",
            "Approved"});
            this.comboBox1.Location = new System.Drawing.Point(772, 68);
            this.comboBox1.Name = "comboBox1";
            this.comboBox1.Size = new System.Drawing.Size(121, 23);
            this.comboBox1.TabIndex = 449;
            this.comboBox1.SelectedIndexChanged += new System.EventHandler(this.comboBox1_SelectedIndexChanged);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Location = new System.Drawing.Point(723, 72);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(47, 15);
            this.label7.TabIndex = 448;
            this.label7.Text = "Status :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(626, 75);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(55, 15);
            this.label2.TabIndex = 447;
            this.label2.Text = "Press F1";
            // 
            // TxtCostCenter
            // 
            this.TxtCostCenter.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCostCenter.Location = new System.Drawing.Point(448, 72);
            this.TxtCostCenter.Name = "TxtCostCenter";
            this.TxtCostCenter.Size = new System.Drawing.Size(168, 21);
            this.TxtCostCenter.TabIndex = 446;
            this.TxtCostCenter.DoubleClick += new System.EventHandler(this.TxtCostCenter_DoubleClick);
            this.TxtCostCenter.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCostCenter_KeyDown);
            this.TxtCostCenter.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostCenter_KeyPress);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Location = new System.Drawing.Point(368, 75);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(76, 15);
            this.label5.TabIndex = 445;
            this.label5.Text = "Cost Center :";
            // 
            // lblhelpmaterial
            // 
            this.lblhelpmaterial.AutoSize = true;
            this.lblhelpmaterial.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblhelpmaterial.ForeColor = System.Drawing.Color.Blue;
            this.lblhelpmaterial.Location = new System.Drawing.Point(301, 75);
            this.lblhelpmaterial.Name = "lblhelpmaterial";
            this.lblhelpmaterial.Size = new System.Drawing.Size(55, 15);
            this.lblhelpmaterial.TabIndex = 444;
            this.lblhelpmaterial.Text = "Press F1";
            this.lblhelpmaterial.Visible = false;
            // 
            // txtMaterial
            // 
            this.txtMaterial.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtMaterial.Location = new System.Drawing.Point(123, 72);
            this.txtMaterial.Name = "txtMaterial";
            this.txtMaterial.Size = new System.Drawing.Size(168, 21);
            this.txtMaterial.TabIndex = 443;
            this.txtMaterial.Visible = false;
            this.txtMaterial.DoubleClick += new System.EventHandler(this.txtMaterial_DoubleClick);
            this.txtMaterial.Enter += new System.EventHandler(this.txtMaterial_Enter);
            this.txtMaterial.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtMaterial_KeyDown);
            this.txtMaterial.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtMaterial_KeyPress);
            this.txtMaterial.Leave += new System.EventHandler(this.txtMaterial_Leave);
            // 
            // lblMaterial
            // 
            this.lblMaterial.AutoSize = true;
            this.lblMaterial.Location = new System.Drawing.Point(29, 75);
            this.lblMaterial.Name = "lblMaterial";
            this.lblMaterial.Size = new System.Drawing.Size(87, 15);
            this.lblMaterial.TabIndex = 442;
            this.lblMaterial.Text = "Material Type :";
            this.lblMaterial.Visible = false;
            // 
            // LblPoType
            // 
            this.LblPoType.AutoSize = true;
            this.LblPoType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPoType.Location = new System.Drawing.Point(346, 13);
            this.LblPoType.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblPoType.Name = "LblPoType";
            this.LblPoType.Size = new System.Drawing.Size(59, 15);
            this.LblPoType.TabIndex = 441;
            this.LblPoType.Text = "PO Type :";
            // 
            // CmbPoType
            // 
            this.CmbPoType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPoType.FormattingEnabled = true;
            this.CmbPoType.Items.AddRange(new object[] {
            "DOMESTIC",
            "ASSET",
            "IMPORT"});
            this.CmbPoType.Location = new System.Drawing.Point(408, 10);
            this.CmbPoType.Name = "CmbPoType";
            this.CmbPoType.Size = new System.Drawing.Size(167, 23);
            this.CmbPoType.TabIndex = 440;
            this.CmbPoType.SelectedIndexChanged += new System.EventHandler(this.CmbPoType_SelectedIndexChanged);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(575, 13);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(39, 15);
            this.label6.TabIndex = 439;
            this.label6.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Supplier PO",
            "Subcontractor PO",
            "Service PO"});
            this.CmbType.Location = new System.Drawing.Point(617, 9);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(179, 23);
            this.CmbType.TabIndex = 438;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // BtnExcelExport
            // 
            this.BtnExcelExport.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnExcelExport.Location = new System.Drawing.Point(1113, 6);
            this.BtnExcelExport.Name = "BtnExcelExport";
            this.BtnExcelExport.Size = new System.Drawing.Size(90, 25);
            this.BtnExcelExport.TabIndex = 127;
            this.BtnExcelExport.Text = "Export to &Excel";
            this.BtnExcelExport.Click += new System.EventHandler(this.BtnExcelExport_Click);
            // 
            // _btnPrint
            // 
            this._btnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this._btnPrint.Location = new System.Drawing.Point(1207, 5);
            this._btnPrint.Name = "_btnPrint";
            this._btnPrint.Size = new System.Drawing.Size(80, 25);
            this._btnPrint.TabIndex = 125;
            this._btnPrint.Text = "&Print";
            this._btnPrint.Click += new System.EventHandler(this._btnPrint_Click);
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(308, 11);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(55, 15);
            this.lblHelp.TabIndex = 121;
            this.lblHelp.Text = "Press F1";
            this.lblHelp.Visible = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(732, 40);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(37, 15);
            this.label1.TabIndex = 122;
            this.label1.Text = "Item :";
            // 
            // LblSDate
            // 
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(944, 11);
            this.LblSDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(34, 15);
            this.LblSDate.TabIndex = 120;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(1081, 10);
            this.DTP2.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 21);
            this.DTP2.TabIndex = 119;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(922, 10);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 118;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(1012, 10);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(87, 21);
            this.TxtTo.TabIndex = 117;
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            this.TxtTo.Validated += new System.EventHandler(this.TxtTo_Validated);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(851, 10);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(89, 21);
            this.TxtFrom.TabIndex = 116;
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            this.TxtFrom.Validated += new System.EventHandler(this.TxtFrom_Validated);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.Location = new System.Drawing.Point(983, 12);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 115;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.Location = new System.Drawing.Point(805, 12);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 114;
            this.LblFrom.Text = "From :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.Blue;
            this.label3.Location = new System.Drawing.Point(294, 12);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(12, 15);
            this.label3.TabIndex = 113;
            this.label3.Text = "*";
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(145, 10);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(146, 21);
            this.TxtLocationName.TabIndex = 112;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(69, 10);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(80, 21);
            this.TxtLocationCode.TabIndex = 111;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.Enter += new System.EventHandler(this.TxtLocationCode_Enter);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            this.TxtLocationCode.Leave += new System.EventHandler(this.TxtLocationCode_Leave);
            // 
            // LblSuppName
            // 
            this.LblSuppName.AutoSize = true;
            this.LblSuppName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSuppName.Location = new System.Drawing.Point(346, 41);
            this.LblSuppName.Name = "LblSuppName";
            this.LblSuppName.Size = new System.Drawing.Size(96, 15);
            this.LblSuppName.TabIndex = 107;
            this.LblSuppName.Text = "Supplier Name :";
            // 
            // LbPoNo
            // 
            this.LbPoNo.AutoSize = true;
            this.LbPoNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LbPoNo.Location = new System.Drawing.Point(1, 40);
            this.LbPoNo.Name = "LbPoNo";
            this.LbPoNo.Size = new System.Drawing.Size(115, 15);
            this.LbPoNo.TabIndex = 106;
            this.LbPoNo.Text = "Purchase OrderNo :";
            // 
            // txtPoNo
            // 
            this.txtPoNo.BackColor = System.Drawing.Color.White;
            this.txtPoNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPoNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtPoNo.Location = new System.Drawing.Point(119, 38);
            this.txtPoNo.Name = "txtPoNo";
            this.txtPoNo.ReadOnly = true;
            this.txtPoNo.Size = new System.Drawing.Size(221, 21);
            this.txtPoNo.TabIndex = 104;
            this.txtPoNo.Tag = "";
            this.txtPoNo.DoubleClick += new System.EventHandler(this.txtPoNo_DoubleClick);
            this.txtPoNo.Enter += new System.EventHandler(this.txtPoNo_Enter);
            this.txtPoNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtPoNo_KeyDown);
            this.txtPoNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtPoNo_KeyPress);
            this.txtPoNo.Leave += new System.EventHandler(this.txtPoNo_Leave);
            // 
            // btnRefresh
            // 
            this.btnRefresh.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.btnRefresh.Location = new System.Drawing.Point(1207, 35);
            this.btnRefresh.Name = "btnRefresh";
            this.btnRefresh.Size = new System.Drawing.Size(80, 25);
            this.btnRefresh.TabIndex = 0;
            this.btnRefresh.Text = "&Refresh";
            this.btnRefresh.Click += new System.EventHandler(this.btnRefresh_Click);
            // 
            // label4
            // 
            this.label4.Location = new System.Drawing.Point(4, 12);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(65, 16);
            this.label4.TabIndex = 3;
            this.label4.Text = "Location :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Popup;
            this.BtnProcess.Location = new System.Drawing.Point(1113, 35);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(90, 25);
            this.BtnProcess.TabIndex = 0;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.BackColor = System.Drawing.Color.White;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.Location = new System.Drawing.Point(772, 38);
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.Size = new System.Drawing.Size(99, 21);
            this.TxtItemCode.TabIndex = 123;
            this.TxtItemCode.Tag = "S Supplier Code";
            this.TxtItemCode.WordWrap = false;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
            // 
            // TxtItemName
            // 
            this.TxtItemName.BackColor = System.Drawing.Color.White;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.Location = new System.Drawing.Point(871, 38);
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.Size = new System.Drawing.Size(203, 21);
            this.TxtItemName.TabIndex = 124;
            this.TxtItemName.DoubleClick += new System.EventHandler(this.TxtItemName_DoubleClick);
            this.TxtItemName.Enter += new System.EventHandler(this.TxtItemName_Enter);
            this.TxtItemName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemName_KeyDown);
            this.TxtItemName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemName_KeyPress);
            this.TxtItemName.Leave += new System.EventHandler(this.TxtItemName_Leave);
            // 
            // TxtSuppName
            // 
            this.TxtSuppName.BackColor = System.Drawing.Color.White;
            this.TxtSuppName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSuppName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSuppName.Location = new System.Drawing.Point(448, 39);
            this.TxtSuppName.Name = "TxtSuppName";
            this.TxtSuppName.ReadOnly = true;
            this.TxtSuppName.Size = new System.Drawing.Size(266, 21);
            this.TxtSuppName.TabIndex = 109;
            this.TxtSuppName.DoubleClick += new System.EventHandler(this.TxtSuppName_DoubleClick);
            this.TxtSuppName.Enter += new System.EventHandler(this.TxtSuppName_Enter);
            this.TxtSuppName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSuppName_KeyDown);
            this.TxtSuppName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSuppName_KeyPress);
            this.TxtSuppName.Leave += new System.EventHandler(this.TxtSuppName_Leave);
            // 
            // txtSuppCode
            // 
            this.txtSuppCode.BackColor = System.Drawing.Color.White;
            this.txtSuppCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSuppCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSuppCode.Location = new System.Drawing.Point(511, 39);
            this.txtSuppCode.Name = "txtSuppCode";
            this.txtSuppCode.ReadOnly = true;
            this.txtSuppCode.Size = new System.Drawing.Size(132, 21);
            this.txtSuppCode.TabIndex = 108;
            this.txtSuppCode.Tag = "S Supplier Code";
            this.txtSuppCode.Visible = false;
            // 
            // _POSummFlex
            // 
            this._POSummFlex.AllowEditing = false;
            this._POSummFlex.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this._POSummFlex.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this._POSummFlex.ColumnInfo = resources.GetString("_POSummFlex.ColumnInfo");
            this._POSummFlex.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this._POSummFlex.Location = new System.Drawing.Point(788, 226);
            this._POSummFlex.Name = "_POSummFlex";
            this._POSummFlex.Rows.Count = 1;
            this._POSummFlex.Rows.DefaultSize = 20;
            this._POSummFlex.Size = new System.Drawing.Size(458, 289);
            this._POSummFlex.StyleInfo = resources.GetString("_POSummFlex.StyleInfo");
            this._POSummFlex.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this._POSummFlex.TabIndex = 111;
            this._POSummFlex.Visible = false;
            // 
            // GrdPOFlx
            // 
            this.GrdPOFlx.BorderStyle = C1.Win.C1FlexGrid.Util.BaseControls.BorderStyleEnum.FixedSingle;
            this.GrdPOFlx.Cols = 17;
            this.GrdPOFlx.ColumnInfo = "17,1,0,0,0,100,Columns:";
            this.GrdPOFlx.Dock = System.Windows.Forms.DockStyle.Fill;
            this.GrdPOFlx.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdPOFlx.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdPOFlx.Location = new System.Drawing.Point(3, 17);
            this.GrdPOFlx.MergeCells = C1.Win.C1FlexGrid.Classic.MergeSettings.flexMergeRestrictRows;
            this.GrdPOFlx.Name = "GrdPOFlx";
            this.GrdPOFlx.NodeClosedPicture = null;
            this.GrdPOFlx.NodeOpenPicture = null;
            this.GrdPOFlx.OutlineBar = C1.Win.C1FlexGrid.Classic.OutlineBarSettings.flexOutlineBarCompleteLeaf;
            this.GrdPOFlx.OutlineCol = 0;
            this.GrdPOFlx.Rows = 1;
            this.GrdPOFlx.Size = new System.Drawing.Size(1286, 423);
            this.GrdPOFlx.StyleInfo = resources.GetString("GrdPOFlx.StyleInfo");
            this.GrdPOFlx.TabIndex = 113;
            this.GrdPOFlx.Tree.Column = 0;
            this.GrdPOFlx.Tree.Style = ((C1.Win.C1FlexGrid.TreeStyleFlags)((((C1.Win.C1FlexGrid.TreeStyleFlags.Lines | C1.Win.C1FlexGrid.TreeStyleFlags.Symbols) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.ButtonBar) 
            | C1.Win.C1FlexGrid.TreeStyleFlags.Leaf)));
            this.GrdPOFlx.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.GrdPOFlx);
            this.groupBox1.Location = new System.Drawing.Point(3, 101);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1292, 443);
            this.groupBox1.TabIndex = 1;
            this.groupBox1.TabStop = false;
            // 
            // FrmPoSummaryRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1293, 547);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.GrpPOSumRpt);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPoSummaryRpt";
            this.Text = "Purchase Order Details";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPoSummaryRpt_FormClosing);
            this.Load += new System.EventHandler(this.FrmPoSummaryRpt_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmPoSummaryRpt_KeyPress);
            this.GrpPOSumRpt.ResumeLayout(false);
            this.panel1.ResumeLayout(false);
            this.panel1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this._POSummFlex)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPOFlx)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpPOSumRpt;
        private System.Windows.Forms.Label LbPoNo;
        private System.Windows.Forms.TextBox txtPoNo;
        private System.Windows.Forms.Label LblSuppName;
        private System.Windows.Forms.TextBox txtSuppCode;
        private System.Windows.Forms.TextBox TxtSuppName;
        private System.Windows.Forms.Button btnRefresh;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtItemName;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtItemCode;
        private C1.Win.C1FlexGrid.C1FlexGrid _POSummFlex;
        private System.Windows.Forms.Button _btnPrint;
        private System.Windows.Forms.Button BtnExcelExport;
         private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPOFlx;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox CmbType;
        public System.Windows.Forms.Panel panel1;
        private System.Windows.Forms.Label LblPoType;
        private System.Windows.Forms.ComboBox CmbPoType;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.Label lblMaterial;
        private System.Windows.Forms.Label lblhelpmaterial;
        private System.Windows.Forms.TextBox txtMaterial;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtCostCenter;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.ComboBox comboBox1;
    }
}