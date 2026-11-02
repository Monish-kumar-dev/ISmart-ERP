namespace SWOT_MFG
{
    partial class FrmSCDCVsGRNReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmSCDCVsGRNReport));
            this.lblLocHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label6 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.TxtSCCode = new System.Windows.Forms.TextBox();
            this.LblRetItemHelp = new System.Windows.Forms.Label();
            this.TxtRetItemCode = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnRefresh = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.lblItemHelp = new System.Windows.Forms.Label();
            this.lblinvHelp = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtDCNo = new System.Windows.Forms.TextBox();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtSCName = new System.Windows.Forms.TextBox();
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
            this.lblLocHelp.Location = new System.Drawing.Point(355, 51);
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
            this.TxtLocationName.Location = new System.Drawing.Point(209, 48);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(143, 21);
            this.TxtLocationName.TabIndex = 377;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(121, 48);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(89, 21);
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
            this.LblLoc.Location = new System.Drawing.Point(24, 51);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 378;
            this.LblLoc.Text = "Location Code :";
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label6);
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Controls.Add(this.TxtSCCode);
            this.groupBox1.Controls.Add(this.LblRetItemHelp);
            this.groupBox1.Controls.Add(this.TxtRetItemCode);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnRefresh);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.lblItemHelp);
            this.groupBox1.Controls.Add(this.lblinvHelp);
            this.groupBox1.Controls.Add(this.label5);
            this.groupBox1.Controls.Add(this.TxtDCNo);
            this.groupBox1.Controls.Add(this.DTP2);
            this.groupBox1.Controls.Add(this.DTP1);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtTo);
            this.groupBox1.Controls.Add(this.TxtFrom);
            this.groupBox1.Controls.Add(this.TxtSCName);
            this.groupBox1.Controls.Add(this.LblLoc);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.lblLocHelp);
            this.groupBox1.Controls.Add(this.TxtLocationName);
            this.groupBox1.Controls.Add(this.TxtLocationCode);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1133, 125);
            this.groupBox1.TabIndex = 381;
            this.groupBox1.TabStop = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(80, 23);
            this.label6.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(39, 15);
            this.label6.TabIndex = 447;
            this.label6.Text = "Type :";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "SubContractor Dc Vs Grn Report",
            "Production  Dc Vs Grn Report"});
            this.CmbType.Location = new System.Drawing.Point(121, 19);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(243, 21);
            this.CmbType.TabIndex = 446;
            // 
            // TxtSCCode
            // 
            this.TxtSCCode.BackColor = System.Drawing.Color.White;
            this.TxtSCCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCCode.Location = new System.Drawing.Point(0, 99);
            this.TxtSCCode.Name = "TxtSCCode";
            this.TxtSCCode.ReadOnly = true;
            this.TxtSCCode.Size = new System.Drawing.Size(69, 21);
            this.TxtSCCode.TabIndex = 445;
            this.TxtSCCode.Tag = "";
            this.TxtSCCode.Visible = false;
            // 
            // LblRetItemHelp
            // 
            this.LblRetItemHelp.AutoSize = true;
            this.LblRetItemHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRetItemHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblRetItemHelp.Location = new System.Drawing.Point(727, 76);
            this.LblRetItemHelp.Name = "LblRetItemHelp";
            this.LblRetItemHelp.Size = new System.Drawing.Size(55, 15);
            this.LblRetItemHelp.TabIndex = 444;
            this.LblRetItemHelp.Text = "Press F1";
            this.LblRetItemHelp.Visible = false;
            // 
            // TxtRetItemCode
            // 
            this.TxtRetItemCode.AcceptsReturn = true;
            this.TxtRetItemCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtRetItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtRetItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtRetItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtRetItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtRetItemCode.Location = new System.Drawing.Point(530, 74);
            this.TxtRetItemCode.MaxLength = 25;
            this.TxtRetItemCode.Name = "TxtRetItemCode";
            this.TxtRetItemCode.ReadOnly = true;
            this.TxtRetItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtRetItemCode.Size = new System.Drawing.Size(194, 21);
            this.TxtRetItemCode.TabIndex = 433;
            this.TxtRetItemCode.Tag = "";
            this.TxtRetItemCode.DoubleClick += new System.EventHandler(this.TxtRetItemCode_DoubleClick);
            this.TxtRetItemCode.Enter += new System.EventHandler(this.TxtRetItemCode_Enter);
            this.TxtRetItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtRetItemCode_KeyDown);
            this.TxtRetItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtRetItemCode_KeyPress);
            this.TxtRetItemCode.Leave += new System.EventHandler(this.TxtRetItemCode_Leave);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label4.Cursor = System.Windows.Forms.Cursors.Default;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label4.Location = new System.Drawing.Point(418, 76);
            this.label4.Name = "label4";
            this.label4.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label4.Size = new System.Drawing.Size(109, 15);
            this.label4.TabIndex = 443;
            this.label4.Text = "Return Item Code :";
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(1029, 31);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(87, 45);
            this.BtnPrint.TabIndex = 442;
            this.BtnPrint.Text = "SCPending Report";
            this.BtnPrint.UseVisualStyleBackColor = true;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(948, 40);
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
            this.BtnRefresh.Location = new System.Drawing.Point(867, 40);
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
            this.BtnProcess.Location = new System.Drawing.Point(786, 40);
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
            this.lblItemHelp.Location = new System.Drawing.Point(716, 48);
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
            this.lblinvHelp.Location = new System.Drawing.Point(355, 77);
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
            this.label5.Location = new System.Drawing.Point(467, 48);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(49, 15);
            this.label5.TabIndex = 433;
            this.label5.Text = "DC No :";
            // 
            // TxtDCNo
            // 
            this.TxtDCNo.AcceptsReturn = true;
            this.TxtDCNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtDCNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDCNo.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtDCNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDCNo.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtDCNo.Location = new System.Drawing.Point(519, 45);
            this.TxtDCNo.MaxLength = 25;
            this.TxtDCNo.Name = "TxtDCNo";
            this.TxtDCNo.ReadOnly = true;
            this.TxtDCNo.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtDCNo.Size = new System.Drawing.Size(194, 21);
            this.TxtDCNo.TabIndex = 432;
            this.TxtDCNo.Tag = "";
            this.TxtDCNo.DoubleClick += new System.EventHandler(this.TxtDCNo_DoubleClick);
            this.TxtDCNo.Enter += new System.EventHandler(this.TxtDCNo_Enter);
            this.TxtDCNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtDCNo_KeyDown);
            this.TxtDCNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDCNo_KeyPress);
            this.TxtDCNo.Leave += new System.EventHandler(this.TxtDCNo_Leave);
            // 
            // DTP2
            // 
            this.DTP2.Location = new System.Drawing.Point(786, 19);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(19, 20);
            this.DTP2.TabIndex = 394;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Location = new System.Drawing.Point(608, 19);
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
            this.label2.Location = new System.Drawing.Point(638, 22);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 392;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(445, 22);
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
            this.TxtTo.Location = new System.Drawing.Point(697, 19);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 390;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(519, 19);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 389;
            this.TxtFrom.Tag = "S Location";
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // TxtSCName
            // 
            this.TxtSCName.BackColor = System.Drawing.Color.White;
            this.TxtSCName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSCName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSCName.Location = new System.Drawing.Point(121, 74);
            this.TxtSCName.Name = "TxtSCName";
            this.TxtSCName.ReadOnly = true;
            this.TxtSCName.Size = new System.Drawing.Size(231, 21);
            this.TxtSCName.TabIndex = 387;
            this.TxtSCName.Tag = "";
            this.TxtSCName.DoubleClick += new System.EventHandler(this.TxtSCName_DoubleClick);
            this.TxtSCName.Enter += new System.EventHandler(this.TxtSCName_Enter);
            this.TxtSCName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSCName_KeyDown);
            this.TxtSCName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSCName_KeyPress);
            this.TxtSCName.Leave += new System.EventHandler(this.TxtSCName_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(52, 77);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(66, 15);
            this.label3.TabIndex = 388;
            this.label3.Text = "SC Name :";
            // 
            // GrdInv
            // 
            this.GrdInv.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.Rows;
            this.GrdInv.AllowEditing = false;
            this.GrdInv.AllowResizing = C1.Win.C1FlexGrid.AllowResizingEnum.None;
            this.GrdInv.BackColor = System.Drawing.Color.White;
            this.GrdInv.ColumnInfo = resources.GetString("GrdInv.ColumnInfo");
            this.GrdInv.Dock = System.Windows.Forms.DockStyle.Bottom;
            this.GrdInv.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.GrdInv.ForeColor = System.Drawing.Color.Black;
            this.GrdInv.Location = new System.Drawing.Point(0, 127);
            this.GrdInv.Name = "GrdInv";
            this.GrdInv.Rows.Count = 3;
            this.GrdInv.Rows.DefaultSize = 19;
            this.GrdInv.Rows.Fixed = 2;
            this.GrdInv.Size = new System.Drawing.Size(1133, 435);
            this.GrdInv.StyleInfo = resources.GetString("GrdInv.StyleInfo");
            this.GrdInv.TabIndex = 382;
            this.GrdInv.Tree.Column = 4;
            this.GrdInv.Tree.LineStyle = System.Drawing.Drawing2D.DashStyle.Solid;
            // 
            // FrmSCDCVsGRNReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1133, 562);
            this.Controls.Add(this.GrdInv);
            this.Controls.Add(this.groupBox1);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmSCDCVsGRNReport";
            this.Text = "Subcontractor DC Vs GRN";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmStockTransferInReport_FormClosing);
            this.Load += new System.EventHandler(this.FrmStockTransferInReport_Load);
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
        private System.Windows.Forms.TextBox TxtSCName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox TxtDCNo;
        private System.Windows.Forms.Label lblItemHelp;
        private System.Windows.Forms.Label lblinvHelp;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnRefresh;
        private System.Windows.Forms.Button BtnProcess;
        private C1.Win.C1FlexGrid.C1FlexGrid GrdInv;
        private System.Windows.Forms.Label LblRetItemHelp;
        public System.Windows.Forms.TextBox TxtRetItemCode;
        public System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox TxtSCCode;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox CmbType;
    }
}