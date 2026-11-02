namespace SWOT_MFG
{
    partial class FrmPructSummRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPructSummRpt));
            this.c1FlexGrid1 = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.BtnExport = new System.Windows.Forms.Button();
            this.Dtp2 = new System.Windows.Forms.DateTimePicker();
            this.Dtp1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtProdName = new System.Windows.Forms.TextBox();
            this.TxtProdCode = new System.Windows.Forms.TextBox();
            this.TxtJobCardNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.comboBox1 = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label6 = new System.Windows.Forms.Label();
            this.cboloctype = new System.Windows.Forms.ComboBox();
            this.label7 = new System.Windows.Forms.Label();
            this.lblFg = new System.Windows.Forms.Label();
            this.cmbFGType = new System.Windows.Forms.ComboBox();
            this.ChkStatus = new System.Windows.Forms.CheckBox();
            this.GridSc = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.txtPONO = new System.Windows.Forms.TextBox();
            this.txtSCName = new System.Windows.Forms.TextBox();
            this.txtSCCode = new System.Windows.Forms.TextBox();
            this.lblpo = new System.Windows.Forms.Label();
            this.lblSc = new System.Windows.Forms.Label();
            this.lblF1Po = new System.Windows.Forms.Label();
            this.LblF1Sc = new System.Windows.Forms.Label();
            this.PnlPopup = new System.Windows.Forms.Panel();
            this.BtnClose = new System.Windows.Forms.Button();
            this.GrdPopup = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GridSc)).BeginInit();
            this.PnlPopup.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPopup)).BeginInit();
            this.SuspendLayout();
            // 
            // c1FlexGrid1
            // 
            this.c1FlexGrid1.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.c1FlexGrid1.AllowEditing = false;
            this.c1FlexGrid1.AllowMerging = C1.Win.C1FlexGrid.AllowMergingEnum.Free;
            this.c1FlexGrid1.ColumnInfo = resources.GetString("c1FlexGrid1.ColumnInfo");
            this.c1FlexGrid1.Location = new System.Drawing.Point(8, 131);
            this.c1FlexGrid1.Name = "c1FlexGrid1";
            this.c1FlexGrid1.Rows.DefaultSize = 19;
            this.c1FlexGrid1.Size = new System.Drawing.Size(1181, 424);
            this.c1FlexGrid1.TabIndex = 0;
            this.c1FlexGrid1.OwnerDrawCell += new C1.Win.C1FlexGrid.OwnerDrawCellEventHandler(this.c1FlexGrid1_OwnerDrawCell);
            this.c1FlexGrid1.KeyDown += new System.Windows.Forms.KeyEventHandler(this.c1FlexGrid1_KeyDown);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1028, 66);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(75, 26);
            this.BtnExport.TabIndex = 439;
            this.BtnExport.Text = "&Export To Excel";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // Dtp2
            // 
            this.Dtp2.Location = new System.Drawing.Point(790, 14);
            this.Dtp2.Name = "Dtp2";
            this.Dtp2.Size = new System.Drawing.Size(19, 20);
            this.Dtp2.TabIndex = 437;
            this.Dtp2.ValueChanged += new System.EventHandler(this.Dtp2_ValueChanged);
            this.Dtp2.Validated += new System.EventHandler(this.Dtp2_Validated);
            // 
            // Dtp1
            // 
            this.Dtp1.Location = new System.Drawing.Point(639, 13);
            this.Dtp1.Name = "Dtp1";
            this.Dtp1.Size = new System.Drawing.Size(19, 20);
            this.Dtp1.TabIndex = 436;
            this.Dtp1.ValueChanged += new System.EventHandler(this.Dtp1_ValueChanged);
            this.Dtp1.Validated += new System.EventHandler(this.Dtp1_Validated);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(662, 15);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 435;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(497, 15);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 434;
            this.label1.Text = "From Date :";
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(718, 14);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(92, 21);
            this.TxtTo.TabIndex = 433;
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
            this.TxtFrom.Location = new System.Drawing.Point(573, 13);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(85, 21);
            this.TxtFrom.TabIndex = 432;
            this.TxtFrom.Tag = "S Location";
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(374, 41);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(55, 15);
            this.lblHelp.TabIndex = 431;
            this.lblHelp.Text = "Press F1";
            this.lblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(210, 12);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(175, 21);
            this.TxtLocationName.TabIndex = 428;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(128, 12);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(83, 21);
            this.TxtLocationCode.TabIndex = 427;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(32, 15);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 429;
            this.LblLoc.Text = "Location Code :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(481, 40);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(87, 15);
            this.label5.TabIndex = 444;
            this.label5.Text = "Product Code :";
            // 
            // TxtProdName
            // 
            this.TxtProdName.AcceptsReturn = true;
            this.TxtProdName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtProdName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProdName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtProdName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProdName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtProdName.Location = new System.Drawing.Point(661, 37);
            this.TxtProdName.MaxLength = 75;
            this.TxtProdName.Name = "TxtProdName";
            this.TxtProdName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdName.Size = new System.Drawing.Size(212, 21);
            this.TxtProdName.TabIndex = 442;
            this.TxtProdName.Tag = "";
            this.TxtProdName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProdName_KeyPress);
            // 
            // TxtProdCode
            // 
            this.TxtProdCode.AcceptsReturn = true;
            this.TxtProdCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtProdCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProdCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtProdCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProdCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtProdCode.Location = new System.Drawing.Point(573, 37);
            this.TxtProdCode.MaxLength = 25;
            this.TxtProdCode.Name = "TxtProdCode";
            this.TxtProdCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdCode.Size = new System.Drawing.Size(89, 21);
            this.TxtProdCode.TabIndex = 443;
            this.TxtProdCode.Tag = "";
            this.TxtProdCode.DoubleClick += new System.EventHandler(this.TxtProdCode_DoubleClick);
            this.TxtProdCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProdCode_KeyDown);
            this.TxtProdCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProdCode_KeyPress);
            // 
            // TxtJobCardNo
            // 
            this.TxtJobCardNo.BackColor = System.Drawing.Color.White;
            this.TxtJobCardNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtJobCardNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtJobCardNo.Location = new System.Drawing.Point(128, 38);
            this.TxtJobCardNo.Name = "TxtJobCardNo";
            this.TxtJobCardNo.Size = new System.Drawing.Size(242, 21);
            this.TxtJobCardNo.TabIndex = 440;
            this.TxtJobCardNo.Tag = "";
            this.TxtJobCardNo.DoubleClick += new System.EventHandler(this.TxtJobCardNo_DoubleClick);
            this.TxtJobCardNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtJobCardNo_KeyDown);
            this.TxtJobCardNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtJobCardNo_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(46, 41);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(78, 15);
            this.label3.TabIndex = 441;
            this.label3.Text = "JobCard No :";
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1028, 95);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.BtnPrint.Size = new System.Drawing.Size(75, 26);
            this.BtnPrint.TabIndex = 447;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(1028, 38);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(75, 26);
            this.BtnCancel.TabIndex = 446;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(1028, 8);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(75, 26);
            this.BtnProcess.TabIndex = 445;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // comboBox1
            // 
            this.comboBox1.FormattingEnabled = true;
            this.comboBox1.Items.AddRange(new object[] {
            "Summary",
            "Pending"});
            this.comboBox1.Location = new System.Drawing.Point(572, 85);
            this.comboBox1.Name = "comboBox1";
            this.comboBox1.Size = new System.Drawing.Size(134, 21);
            this.comboBox1.TabIndex = 448;
            this.comboBox1.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.comboBox1_KeyPress);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(388, 15);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 430;
            this.label4.Text = "*";
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.Location = new System.Drawing.Point(489, 87);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(79, 15);
            this.label6.TabIndex = 449;
            this.label6.Text = "Report Type :";
            // 
            // cboloctype
            // 
            this.cboloctype.FormattingEnabled = true;
            this.cboloctype.Items.AddRange(new object[] {
            "Inhouse",
            "Subcontractor"});
            this.cboloctype.Location = new System.Drawing.Point(572, 61);
            this.cboloctype.Name = "cboloctype";
            this.cboloctype.Size = new System.Drawing.Size(134, 21);
            this.cboloctype.TabIndex = 450;
            this.cboloctype.SelectedIndexChanged += new System.EventHandler(this.cboloctype_SelectedIndexChanged);
            this.cboloctype.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.cboloctype_KeyPress);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(479, 63);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(89, 15);
            this.label7.TabIndex = 451;
            this.label7.Text = "Location Type :";
            // 
            // lblFg
            // 
            this.lblFg.AutoSize = true;
            this.lblFg.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblFg.Location = new System.Drawing.Point(815, 15);
            this.lblFg.Name = "lblFg";
            this.lblFg.Size = new System.Drawing.Size(69, 15);
            this.lblFg.TabIndex = 453;
            this.lblFg.Text = "FG /Loose :";
            // 
            // cmbFGType
            // 
            this.cmbFGType.FormattingEnabled = true;
            this.cmbFGType.Items.AddRange(new object[] {
            "FG",
            "Loose"});
            this.cmbFGType.Location = new System.Drawing.Point(887, 13);
            this.cmbFGType.Name = "cmbFGType";
            this.cmbFGType.Size = new System.Drawing.Size(99, 21);
            this.cmbFGType.TabIndex = 452;
            this.cmbFGType.SelectedIndexChanged += new System.EventHandler(this.cmbFGType_SelectedIndexChanged);
            this.cmbFGType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.cmbFGType_KeyPress);
            // 
            // ChkStatus
            // 
            this.ChkStatus.AutoSize = true;
            this.ChkStatus.Location = new System.Drawing.Point(917, 47);
            this.ChkStatus.Name = "ChkStatus";
            this.ChkStatus.Size = new System.Drawing.Size(69, 17);
            this.ChkStatus.TabIndex = 454;
            this.ChkStatus.Text = "WO SFG";
            this.ChkStatus.UseVisualStyleBackColor = true;
            this.ChkStatus.CheckedChanged += new System.EventHandler(this.ChkStatus_CheckedChanged);
            // 
            // GridSc
            // 
            this.GridSc.BackColor = System.Drawing.Color.White;
            this.GridSc.BackColorAlternate = System.Drawing.Color.White;
            this.GridSc.BackColorBkg = System.Drawing.Color.Ivory;
            this.GridSc.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GridSc.BackColorSel = System.Drawing.Color.Wheat;
            this.GridSc.ColumnInfo = "10,1,0,0,0,95,Columns:";
            this.GridSc.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GridSc.ForeColor = System.Drawing.Color.Black;
            this.GridSc.ForeColorFixed = System.Drawing.Color.Black;
            this.GridSc.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GridSc.GridColor = System.Drawing.Color.Wheat;
            this.GridSc.GridColorFixed = System.Drawing.Color.Black;
            this.GridSc.Location = new System.Drawing.Point(8, 131);
            this.GridSc.Name = "GridSc";
            this.GridSc.NodeClosedPicture = null;
            this.GridSc.NodeOpenPicture = null;
            this.GridSc.OutlineCol = -1;
            this.GridSc.Size = new System.Drawing.Size(1045, 423);
            this.GridSc.StyleInfo = resources.GetString("GridSc.StyleInfo");
            this.GridSc.TabIndex = 455;
            this.GridSc.TreeColor = System.Drawing.Color.DarkGray;
            this.GridSc.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GridSc_KeyDown);
            this.GridSc.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtPONO_KeyPress);
            // 
            // txtPONO
            // 
            this.txtPONO.BackColor = System.Drawing.Color.White;
            this.txtPONO.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtPONO.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtPONO.Location = new System.Drawing.Point(128, 63);
            this.txtPONO.Name = "txtPONO";
            this.txtPONO.Size = new System.Drawing.Size(242, 21);
            this.txtPONO.TabIndex = 456;
            this.txtPONO.Tag = "";
            this.txtPONO.DoubleClick += new System.EventHandler(this.txtPONO_DoubleClick);
            this.txtPONO.Enter += new System.EventHandler(this.txtPONO_Enter);
            this.txtPONO.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtPONO_KeyDown);
            this.txtPONO.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtPONO_KeyPress);
            this.txtPONO.Leave += new System.EventHandler(this.txtPONO_Leave);
            // 
            // txtSCName
            // 
            this.txtSCName.BackColor = System.Drawing.Color.White;
            this.txtSCName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSCName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSCName.Location = new System.Drawing.Point(127, 88);
            this.txtSCName.Name = "txtSCName";
            this.txtSCName.Size = new System.Drawing.Size(300, 21);
            this.txtSCName.TabIndex = 457;
            this.txtSCName.Tag = "";
            this.txtSCName.DoubleClick += new System.EventHandler(this.txtSCName_DoubleClick);
            this.txtSCName.Enter += new System.EventHandler(this.txtSCName_Enter);
            this.txtSCName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtSCName_KeyDown);
            this.txtSCName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtSCName_KeyPress);
            this.txtSCName.Leave += new System.EventHandler(this.txtSCName_Leave);
            // 
            // txtSCCode
            // 
            this.txtSCCode.BackColor = System.Drawing.Color.White;
            this.txtSCCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtSCCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtSCCode.Location = new System.Drawing.Point(142, 88);
            this.txtSCCode.Name = "txtSCCode";
            this.txtSCCode.Size = new System.Drawing.Size(112, 21);
            this.txtSCCode.TabIndex = 458;
            this.txtSCCode.Tag = "";
            // 
            // lblpo
            // 
            this.lblpo.AutoSize = true;
            this.lblpo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblpo.Location = new System.Drawing.Point(75, 66);
            this.lblpo.Name = "lblpo";
            this.lblpo.Size = new System.Drawing.Size(49, 15);
            this.lblpo.TabIndex = 459;
            this.lblpo.Text = "PO No :";
            // 
            // lblSc
            // 
            this.lblSc.AutoSize = true;
            this.lblSc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblSc.Location = new System.Drawing.Point(3, 91);
            this.lblSc.Name = "lblSc";
            this.lblSc.Size = new System.Drawing.Size(121, 15);
            this.lblSc.TabIndex = 460;
            this.lblSc.Text = "Subcontractor Code :";
            // 
            // lblF1Po
            // 
            this.lblF1Po.AutoSize = true;
            this.lblF1Po.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblF1Po.ForeColor = System.Drawing.Color.Blue;
            this.lblF1Po.Location = new System.Drawing.Point(374, 66);
            this.lblF1Po.Name = "lblF1Po";
            this.lblF1Po.Size = new System.Drawing.Size(55, 15);
            this.lblF1Po.TabIndex = 461;
            this.lblF1Po.Text = "Press F1";
            this.lblF1Po.Visible = false;
            // 
            // LblF1Sc
            // 
            this.LblF1Sc.AutoSize = true;
            this.LblF1Sc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblF1Sc.ForeColor = System.Drawing.Color.Blue;
            this.LblF1Sc.Location = new System.Drawing.Point(435, 92);
            this.LblF1Sc.Name = "LblF1Sc";
            this.LblF1Sc.Size = new System.Drawing.Size(55, 15);
            this.LblF1Sc.TabIndex = 462;
            this.LblF1Sc.Text = "Press F1";
            this.LblF1Sc.Visible = false;
            // 
            // PnlPopup
            // 
            this.PnlPopup.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(224)))), ((int)(((byte)(192)))));
            this.PnlPopup.Controls.Add(this.BtnClose);
            this.PnlPopup.Controls.Add(this.GrdPopup);
            this.PnlPopup.Location = new System.Drawing.Point(422, 204);
            this.PnlPopup.Name = "PnlPopup";
            this.PnlPopup.Size = new System.Drawing.Size(384, 211);
            this.PnlPopup.TabIndex = 463;
            // 
            // BtnClose
            // 
            this.BtnClose.BackColor = System.Drawing.Color.Gainsboro;
            this.BtnClose.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnClose.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.BtnClose.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnClose.ForeColor = System.Drawing.Color.Black;
            this.BtnClose.Location = new System.Drawing.Point(152, 175);
            this.BtnClose.Margin = new System.Windows.Forms.Padding(4);
            this.BtnClose.Name = "BtnClose";
            this.BtnClose.Size = new System.Drawing.Size(80, 27);
            this.BtnClose.TabIndex = 226;
            this.BtnClose.Text = "&Close";
            this.BtnClose.UseVisualStyleBackColor = false;
            this.BtnClose.Click += new System.EventHandler(this.BtnClose_Click);
            // 
            // GrdPopup
            // 
            this.GrdPopup.BackColor = System.Drawing.Color.White;
            this.GrdPopup.BackColorAlternate = System.Drawing.Color.White;
            this.GrdPopup.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdPopup.BackColorFixed = System.Drawing.Color.Maroon;
            this.GrdPopup.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdPopup.Cols = 9;
            this.GrdPopup.ColumnInfo = "9,1,0,0,0,100,Columns:";
            this.GrdPopup.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdPopup.ForeColor = System.Drawing.Color.Black;
            this.GrdPopup.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdPopup.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdPopup.GridColor = System.Drawing.Color.Wheat;
            this.GrdPopup.GridColorFixed = System.Drawing.Color.Black;
            this.GrdPopup.Location = new System.Drawing.Point(34, 16);
            this.GrdPopup.Name = "GrdPopup";
            this.GrdPopup.NodeClosedPicture = null;
            this.GrdPopup.NodeOpenPicture = null;
            this.GrdPopup.OutlineCol = -1;
            this.GrdPopup.Rows = 2;
            this.GrdPopup.Size = new System.Drawing.Size(317, 149);
            this.GrdPopup.StyleInfo = resources.GetString("GrdPopup.StyleInfo");
            this.GrdPopup.TabIndex = 226;
            this.GrdPopup.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmPructSummRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1193, 559);
            this.Controls.Add(this.LblF1Sc);
            this.Controls.Add(this.lblF1Po);
            this.Controls.Add(this.lblSc);
            this.Controls.Add(this.lblpo);
            this.Controls.Add(this.txtSCName);
            this.Controls.Add(this.txtPONO);
            this.Controls.Add(this.ChkStatus);
            this.Controls.Add(this.lblFg);
            this.Controls.Add(this.cmbFGType);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.cboloctype);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.comboBox1);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.TxtProdName);
            this.Controls.Add(this.TxtProdCode);
            this.Controls.Add(this.TxtJobCardNo);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.lblHelp);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.LblLoc);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.Dtp2);
            this.Controls.Add(this.Dtp1);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.txtSCCode);
            this.Controls.Add(this.GridSc);
            this.Controls.Add(this.c1FlexGrid1);
            this.Controls.Add(this.PnlPopup);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPructSummRpt";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Production Summary Detailed";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPructSummRpt_FormClosing);
            this.Load += new System.EventHandler(this.FrmPructSummRpt_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmPructSummRpt_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.c1FlexGrid1)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GridSc)).EndInit();
            this.PnlPopup.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdPopup)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private C1.Win.C1FlexGrid.C1FlexGrid c1FlexGrid1;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.DateTimePicker Dtp2;
        private System.Windows.Forms.DateTimePicker Dtp1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLoc;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox TxtProdName;
        public System.Windows.Forms.TextBox TxtProdCode;
        private System.Windows.Forms.TextBox TxtJobCardNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.ComboBox comboBox1;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox cboloctype;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label lblFg;
        private System.Windows.Forms.ComboBox cmbFGType;
        private System.Windows.Forms.CheckBox ChkStatus;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GridSc;
        private System.Windows.Forms.TextBox txtPONO;
        private System.Windows.Forms.TextBox txtSCName;
        private System.Windows.Forms.TextBox txtSCCode;
        private System.Windows.Forms.Label lblpo;
        private System.Windows.Forms.Label lblSc;
        private System.Windows.Forms.Label lblF1Po;
        private System.Windows.Forms.Label LblF1Sc;
        private System.Windows.Forms.Panel PnlPopup;
        private System.Windows.Forms.Button BtnClose;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdPopup;
    }
}