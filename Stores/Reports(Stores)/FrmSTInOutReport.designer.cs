namespace SWOT_MFG
{
    partial class FrmSTInOutReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSTInOutReport));
            this.lblLocHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.lblLocHelp1 = new System.Windows.Forms.Label();
            this.TxtSubConName = new System.Windows.Forms.TextBox();
            this.TxtSubConCode = new System.Windows.Forms.TextBox();
            this.LblSubConCode = new System.Windows.Forms.Label();
            this.comboBox1 = new System.Windows.Forms.ComboBox();
            this.Summary = new System.Windows.Forms.CheckBox();
            this.CmbStockType = new System.Windows.Forms.ComboBox();
            this.lblStockType = new System.Windows.Forms.Label();
            this.CmbProcessType = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.lblItemHelp = new System.Windows.Forms.Label();
            this.lblinvHelp = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtJobCardNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.GrdInv = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).BeginInit();
            this.SuspendLayout();
            // 
            // lblLocHelp
            // 
            this.lblLocHelp.AutoSize = true;
            this.lblLocHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblLocHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblLocHelp.Location = new System.Drawing.Point(289, 23);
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
            this.TxtLocationName.Location = new System.Drawing.Point(159, 20);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(128, 21);
            this.TxtLocationName.TabIndex = 377;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(102, 20);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(58, 21);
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
            this.LblLoc.Location = new System.Drawing.Point(7, 23);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 378;
            this.LblLoc.Text = "Location Code :";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.lblLocHelp1);
            this.groupBox1.Controls.Add(this.TxtSubConName);
            this.groupBox1.Controls.Add(this.TxtSubConCode);
            this.groupBox1.Controls.Add(this.LblSubConCode);
            this.groupBox1.Controls.Add(this.comboBox1);
            this.groupBox1.Controls.Add(this.Summary);
            this.groupBox1.Controls.Add(this.CmbStockType);
            this.groupBox1.Controls.Add(this.lblStockType);
            this.groupBox1.Controls.Add(this.CmbProcessType);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.lblItemHelp);
            this.groupBox1.Controls.Add(this.lblinvHelp);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtItemCode);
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
            this.groupBox1.Location = new System.Drawing.Point(5, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1131, 100);
            this.groupBox1.TabIndex = 381;
            this.groupBox1.TabStop = false;
            // 
            // lblLocHelp1
            // 
            this.lblLocHelp1.AutoSize = true;
            this.lblLocHelp1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblLocHelp1.ForeColor = System.Drawing.Color.Blue;
            this.lblLocHelp1.Location = new System.Drawing.Point(289, 50);
            this.lblLocHelp1.Name = "lblLocHelp1";
            this.lblLocHelp1.Size = new System.Drawing.Size(55, 15);
            this.lblLocHelp1.TabIndex = 452;
            this.lblLocHelp1.Text = "Press F1";
            this.lblLocHelp1.Visible = false;
            // 
            // TxtSubConName
            // 
            this.TxtSubConName.BackColor = System.Drawing.Color.LightGray;
            this.TxtSubConName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubConName.Enabled = false;
            this.TxtSubConName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubConName.Location = new System.Drawing.Point(159, 46);
            this.TxtSubConName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSubConName.Name = "TxtSubConName";
            this.TxtSubConName.ReadOnly = true;
            this.TxtSubConName.Size = new System.Drawing.Size(128, 21);
            this.TxtSubConName.TabIndex = 451;
            this.TxtSubConName.TabStop = false;
            this.TxtSubConName.Tag = "";
            // 
            // TxtSubConCode
            // 
            this.TxtSubConCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSubConCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubConCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubConCode.Location = new System.Drawing.Point(102, 46);
            this.TxtSubConCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSubConCode.Name = "TxtSubConCode";
            this.TxtSubConCode.ReadOnly = true;
            this.TxtSubConCode.Size = new System.Drawing.Size(58, 21);
            this.TxtSubConCode.TabIndex = 450;
            this.TxtSubConCode.Tag = "Branch Code";
            this.TxtSubConCode.DoubleClick += new System.EventHandler(this.TxtBranchCode_DoubleClick);
            this.TxtSubConCode.Enter += new System.EventHandler(this.TxtSubConCode_Enter);
            this.TxtSubConCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubConCode_KeyDown);
            this.TxtSubConCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSubConCode_KeyPress);
            this.TxtSubConCode.Leave += new System.EventHandler(this.TxtSubConCode_Leave);
            // 
            // LblSubConCode
            // 
            this.LblSubConCode.AutoSize = true;
            this.LblSubConCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSubConCode.Location = new System.Drawing.Point(15, 48);
            this.LblSubConCode.Name = "LblSubConCode";
            this.LblSubConCode.Size = new System.Drawing.Size(84, 15);
            this.LblSubConCode.TabIndex = 449;
            this.LblSubConCode.Text = "Branch Code :";
            // 
            // comboBox1
            // 
            this.comboBox1.FormattingEnabled = true;
            this.comboBox1.Items.AddRange(new object[] {
            "StoreTransfer Inward",
            "StoreTransfer Outward"});
            this.comboBox1.Location = new System.Drawing.Point(681, 58);
            this.comboBox1.Name = "comboBox1";
            this.comboBox1.Size = new System.Drawing.Size(84, 21);
            this.comboBox1.TabIndex = 448;
            // 
            // Summary
            // 
            this.Summary.AutoSize = true;
            this.Summary.Location = new System.Drawing.Point(605, 58);
            this.Summary.Name = "Summary";
            this.Summary.Size = new System.Drawing.Size(69, 17);
            this.Summary.TabIndex = 447;
            this.Summary.Text = "Summary";
            this.Summary.UseVisualStyleBackColor = true;
            this.Summary.CheckedChanged += new System.EventHandler(this.Summary_CheckedChanged);
            // 
            // CmbStockType
            // 
            this.CmbStockType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbStockType.FormattingEnabled = true;
            this.CmbStockType.Items.AddRange(new object[] {
            "Item Stock",
            "Part Stock",
            "Final Stock"});
            this.CmbStockType.Location = new System.Drawing.Point(847, 58);
            this.CmbStockType.Name = "CmbStockType";
            this.CmbStockType.Size = new System.Drawing.Size(102, 23);
            this.CmbStockType.TabIndex = 446;
            this.CmbStockType.SelectedIndexChanged += new System.EventHandler(this.CmbStockType_SelectedIndexChanged);
            // 
            // lblStockType
            // 
            this.lblStockType.AutoSize = true;
            this.lblStockType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblStockType.Location = new System.Drawing.Point(772, 58);
            this.lblStockType.Name = "lblStockType";
            this.lblStockType.Size = new System.Drawing.Size(72, 15);
            this.lblStockType.TabIndex = 445;
            this.lblStockType.Text = "Stock Type :";
            // 
            // CmbProcessType
            // 
            this.CmbProcessType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbProcessType.FormattingEnabled = true;
            this.CmbProcessType.Items.AddRange(new object[] {
            "ST&Process",
            "ST"});
            this.CmbProcessType.Location = new System.Drawing.Point(852, 21);
            this.CmbProcessType.Name = "CmbProcessType";
            this.CmbProcessType.Size = new System.Drawing.Size(95, 23);
            this.CmbProcessType.TabIndex = 444;
            this.CmbProcessType.SelectedIndexChanged += new System.EventHandler(this.CmbProcessType_SelectedIndexChanged);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(763, 24);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(86, 15);
            this.label4.TabIndex = 443;
            this.label4.Text = "Process Type :";
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(1043, 58);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(75, 30);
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
            this.BtnExport.Location = new System.Drawing.Point(1043, 18);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 30);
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
            this.BtnRefresh.Location = new System.Drawing.Point(961, 58);
            this.BtnRefresh.Name = "BtnRefresh";
            this.BtnRefresh.Size = new System.Drawing.Size(75, 30);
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
            this.BtnProcess.Location = new System.Drawing.Point(961, 18);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 30);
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
            this.lblItemHelp.Location = new System.Drawing.Point(539, 58);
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
            this.lblinvHelp.Location = new System.Drawing.Point(290, 77);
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
            this.label5.Location = new System.Drawing.Point(341, 58);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(69, 15);
            this.label5.TabIndex = 433;
            this.label5.Text = "Item Code :";
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.AcceptsReturn = true;
            this.TxtItemCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemCode.Location = new System.Drawing.Point(413, 58);
            this.TxtItemCode.MaxLength = 25;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemCode.Size = new System.Drawing.Size(123, 21);
            this.TxtItemCode.TabIndex = 432;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.Enter += new System.EventHandler(this.TxtItemCode_Enter);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            this.TxtItemCode.Leave += new System.EventHandler(this.TxtItemCode_Leave);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(680, 20);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 20);
            this.DTP2.TabIndex = 394;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(502, 20);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(19, 20);
            this.DTP1.TabIndex = 393;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(532, 23);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 392;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(339, 23);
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
            this.TxtTo.Location = new System.Drawing.Point(591, 20);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 390;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            this.TxtTo.Validated += new System.EventHandler(this.TxtTo_Validated);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(413, 20);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 389;
            this.TxtFrom.Tag = "S Location";
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // TxtJobCardNo
            // 
            this.TxtJobCardNo.BackColor = System.Drawing.Color.White;
            this.TxtJobCardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobCardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJobCardNo.Location = new System.Drawing.Point(102, 73);
            this.TxtJobCardNo.Name = "TxtJobCardNo";
            this.TxtJobCardNo.ReadOnly = true;
            this.TxtJobCardNo.Size = new System.Drawing.Size(185, 21);
            this.TxtJobCardNo.TabIndex = 387;
            this.TxtJobCardNo.Tag = "";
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
            this.label3.Location = new System.Drawing.Point(21, 75);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(78, 15);
            this.label3.TabIndex = 388;
            this.label3.Text = "JobCard No :";
            // 
            // GrdInv
            // 
            this.GrdInv.AllowAddNew = true;
            this.GrdInv.AllowEditing = false;
            this.GrdInv.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdInv.AllowMergingFixed = C1.Win.C1FlexGrid.AllowMergingEnum.FixedOnly;
            this.GrdInv.ColumnInfo = resources.GetString("GrdInv.ColumnInfo");
            this.GrdInv.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdInv.Location = new System.Drawing.Point(5, 108);
            this.GrdInv.Name = "GrdInv";
            this.GrdInv.Rows.Count = 2;
            this.GrdInv.Rows.DefaultSize = 20;
            this.GrdInv.Size = new System.Drawing.Size(1131, 355);
            this.GrdInv.StyleInfo = resources.GetString("GrdInv.StyleInfo");
            this.GrdInv.TabIndex = 382;
            this.GrdInv.Tree.Column = 4;
            this.GrdInv.Tree.LineStyle = System.Drawing.Drawing2D.DashStyle.Solid;
            // 
            // FrmSTInOutReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1141, 475);
            this.Controls.Add(this.GrdInv);
            this.Controls.Add(this.groupBox1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSTInOutReport";
            this.Text = "Stock Transfer Inward Vs Outward ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmSTInOutReport_FormClosing);
            this.Load += new System.EventHandler(this.FrmSTInOutReport_Load);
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
        public System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.Label lblItemHelp;
        private System.Windows.Forms.Label lblinvHelp;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox CmbProcessType;
        private System.Windows.Forms.ComboBox CmbStockType;
        private System.Windows.Forms.Label lblStockType;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdInv;
        private System.Windows.Forms.CheckBox Summary;
        private System.Windows.Forms.ComboBox comboBox1;
        private System.Windows.Forms.Label LblSubConCode;
        private System.Windows.Forms.TextBox TxtSubConCode;
        private System.Windows.Forms.TextBox TxtSubConName;
        private System.Windows.Forms.Label lblLocHelp1;
    }
}