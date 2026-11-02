namespace  SWOT_MFG

{
    partial class WorkOrderRpt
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(WorkOrderRpt));
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.TxtInvoiceNo = new System.Windows.Forms.TextBox();
            this.Wo = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtProdName = new System.Windows.Forms.TextBox();
            this.TxtProdCode = new System.Windows.Forms.TextBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.label6 = new System.Windows.Forms.Label();
            this.CmbInvType = new System.Windows.Forms.ComboBox();
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.GrdInv = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.CmbRptType = new System.Windows.Forms.ComboBox();
            this.Woamd = new System.Windows.Forms.Label();
            this.lbeContractType = new System.Windows.Forms.Label();
            this.lblSalesType = new System.Windows.Forms.Label();
            this.CmbContractType = new System.Windows.Forms.ComboBox();
            this.CmbSalesType = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            this.TxtBussinessVertical = new System.Windows.Forms.TextBox();
            this.CmbTypeofMode = new System.Windows.Forms.ComboBox();
            this.label9 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(952, 39);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(80, 25);
            this.BtnProcess.TabIndex = 7;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(1038, 40);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 25);
            this.BtnCancel.TabIndex = 8;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(444, 45);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(105, 15);
            this.lblHelp.TabIndex = 375;
            this.lblHelp.Text = "Press F1 For Help";
            this.lblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(228, 40);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(204, 21);
            this.TxtLocationName.TabIndex = 372;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(139, 40);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(89, 21);
            this.TxtLocationCode.TabIndex = 371;
            this.TxtLocationCode.Tag = "";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(43, 44);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 373;
            this.LblLoc.Text = "Location Code :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(434, 42);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 374;
            this.label4.Text = "*";
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblCustCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCustCode.Location = new System.Drawing.Point(549, 47);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCustCode.Size = new System.Drawing.Size(98, 15);
            this.LblCustCode.TabIndex = 378;
            this.LblCustCode.Text = "Customer Code :";
            // 
            // TxtCustName
            // 
            this.TxtCustName.AcceptsReturn = true;
            this.TxtCustName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCustName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustName.Location = new System.Drawing.Point(732, 44);
            this.TxtCustName.MaxLength = 75;
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustName.Size = new System.Drawing.Size(212, 21);
            this.TxtCustName.TabIndex = 376;
            this.TxtCustName.Tag = "";
            // 
            // TxtCustCode
            // 
            this.TxtCustCode.AcceptsReturn = true;
            this.TxtCustCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCustCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCustCode.Location = new System.Drawing.Point(652, 44);
            this.TxtCustCode.MaxLength = 25;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustCode.Size = new System.Drawing.Size(80, 21);
            this.TxtCustCode.TabIndex = 377;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.TextChanged += new System.EventHandler(this.TxtCustCode_TextChanged);
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.txtCustCode_DoubleClick);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtCustCode_KeyPress);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(652, 13);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(108, 21);
            this.TxtFrom.TabIndex = 379;
            this.TxtFrom.Tag = "S Location";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(830, 13);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.ReadOnly = true;
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 380;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(578, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 381;
            this.label1.Text = "From Date :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(768, 16);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 382;
            this.label2.Text = "To Date :";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(741, 13);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 21);
            this.dateTimePicker1.TabIndex = 383;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(919, 13);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(19, 21);
            this.dateTimePicker2.TabIndex = 384;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // TxtInvoiceNo
            // 
            this.TxtInvoiceNo.BackColor = System.Drawing.Color.White;
            this.TxtInvoiceNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInvoiceNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInvoiceNo.Location = new System.Drawing.Point(139, 96);
            this.TxtInvoiceNo.Name = "TxtInvoiceNo";
            this.TxtInvoiceNo.ReadOnly = true;
            this.TxtInvoiceNo.Size = new System.Drawing.Size(234, 21);
            this.TxtInvoiceNo.TabIndex = 385;
            this.TxtInvoiceNo.Tag = "";
            this.TxtInvoiceNo.DoubleClick += new System.EventHandler(this.TxtInvoiceNo_DoubleClick);
            this.TxtInvoiceNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInvoiceNo_KeyDown);
            this.TxtInvoiceNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInvoiceNo_KeyPress);
            // 
            // Wo
            // 
            this.Wo.AutoSize = true;
            this.Wo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Wo.Location = new System.Drawing.Point(38, 98);
            this.Wo.Name = "Wo";
            this.Wo.Size = new System.Drawing.Size(97, 15);
            this.Wo.TabIndex = 386;
            this.Wo.Text = "Work Order  No :";
            this.Wo.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(560, 101);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(87, 15);
            this.label5.TabIndex = 389;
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
            this.TxtProdName.Location = new System.Drawing.Point(741, 98);
            this.TxtProdName.MaxLength = 75;
            this.TxtProdName.Name = "TxtProdName";
            this.TxtProdName.ReadOnly = true;
            this.TxtProdName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdName.Size = new System.Drawing.Size(203, 21);
            this.TxtProdName.TabIndex = 387;
            this.TxtProdName.Tag = "";
            // 
            // TxtProdCode
            // 
            this.TxtProdCode.AcceptsReturn = true;
            this.TxtProdCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtProdCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtProdCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtProdCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtProdCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtProdCode.Location = new System.Drawing.Point(652, 98);
            this.TxtProdCode.MaxLength = 25;
            this.TxtProdCode.Name = "TxtProdCode";
            this.TxtProdCode.ReadOnly = true;
            this.TxtProdCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdCode.Size = new System.Drawing.Size(89, 21);
            this.TxtProdCode.TabIndex = 388;
            this.TxtProdCode.Tag = "";
            this.TxtProdCode.TextChanged += new System.EventHandler(this.TxtProdCode_TextChanged);
            this.TxtProdCode.DoubleClick += new System.EventHandler(this.TxtProdCode_DoubleClick);
            this.TxtProdCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProdCode_KeyDown);
            this.TxtProdCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProdCode_KeyPress);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1124, 40);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 392;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(31, 13);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(104, 15);
            this.label6.TabIndex = 393;
            this.label6.Text = "Work Order Type :";
            // 
            // CmbInvType
            // 
            this.CmbInvType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbInvType.FormattingEnabled = true;
            this.CmbInvType.Items.AddRange(new object[] {
            "Manufacturing",
            "Labour",
            "Trading",
            "Service",
            "Tool",
            "NPD"});
            this.CmbInvType.Location = new System.Drawing.Point(139, 10);
            this.CmbInvType.Name = "CmbInvType";
            this.CmbInvType.Size = new System.Drawing.Size(143, 23);
            this.CmbInvType.TabIndex = 394;
            this.CmbInvType.SelectedIndexChanged += new System.EventHandler(this.CmbInvType_SelectedIndexChanged);
            this.CmbInvType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbInvType_KeyDown);
            this.CmbInvType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbInvType_KeyPress);
            // 
            // CmbPrint
            // 
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(952, 8);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(121, 23);
            this.CmbPrint.TabIndex = 425;
            this.CmbPrint.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbPrint_KeyDown);
            this.CmbPrint.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbPrint_KeyPress);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1079, 9);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 25);
            this.BtnExport.TabIndex = 426;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // GrdInv
            // 
            this.GrdInv.BackColor = System.Drawing.Color.White;
            this.GrdInv.BackColorAlternate = System.Drawing.Color.White;
            this.GrdInv.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdInv.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdInv.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdInv.ColumnInfo = "10,1,0,0,0,100,Columns:1{AllowDragging:False;}\t";
            this.GrdInv.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdInv.ForeColor = System.Drawing.Color.Black;
            this.GrdInv.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdInv.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdInv.GridColor = System.Drawing.Color.Wheat;
            this.GrdInv.GridColorFixed = System.Drawing.Color.Black;
            this.GrdInv.Location = new System.Drawing.Point(12, 160);
            this.GrdInv.Name = "GrdInv";
            this.GrdInv.NodeClosedPicture = null;
            this.GrdInv.NodeOpenPicture = null;
            this.GrdInv.OutlineCol = -1;
            this.GrdInv.Size = new System.Drawing.Size(1329, 395);
            this.GrdInv.StyleInfo = resources.GetString("GrdInv.StyleInfo");
            this.GrdInv.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdInv.TabIndex = 428;
            this.GrdInv.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.AcceptsReturn = true;
            this.TxtAccYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtAccYear.Location = new System.Drawing.Point(1182, 12);
            this.TxtAccYear.MaxLength = 25;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtAccYear.Size = new System.Drawing.Size(89, 21);
            this.TxtAccYear.TabIndex = 429;
            this.TxtAccYear.Tag = "";
            this.TxtAccYear.Visible = false;
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Summary",
            "Detailed"});
            this.CmbType.Location = new System.Drawing.Point(1106, 98);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(121, 23);
            this.CmbType.TabIndex = 430;
            this.CmbType.Visible = false;
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label7.Cursor = System.Windows.Forms.Cursors.Default;
            this.label7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label7.Location = new System.Drawing.Point(1022, 101);
            this.label7.Name = "label7";
            this.label7.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label7.Size = new System.Drawing.Size(79, 15);
            this.label7.TabIndex = 431;
            this.label7.Text = "Report Type :";
            this.label7.Visible = false;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(301, 13);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(79, 15);
            this.label8.TabIndex = 432;
            this.label8.Text = "Report Type :";
            // 
            // CmbRptType
            // 
            this.CmbRptType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbRptType.FormattingEnabled = true;
            this.CmbRptType.Items.AddRange(new object[] {
            "WorkOrder",
            "WorkOrderAmendment"});
            this.CmbRptType.Location = new System.Drawing.Point(386, 11);
            this.CmbRptType.Name = "CmbRptType";
            this.CmbRptType.Size = new System.Drawing.Size(186, 23);
            this.CmbRptType.TabIndex = 433;
            this.CmbRptType.SelectedIndexChanged += new System.EventHandler(this.CmbRptType_SelectedIndexChanged);
            // 
            // Woamd
            // 
            this.Woamd.AutoSize = true;
            this.Woamd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Woamd.Location = new System.Drawing.Point(13, 98);
            this.Woamd.Name = "Woamd";
            this.Woamd.Size = new System.Drawing.Size(122, 15);
            this.Woamd.TabIndex = 434;
            this.Woamd.Text = "WO Amendment No :";
            this.Woamd.Visible = false;
            // 
            // lbeContractType
            // 
            this.lbeContractType.AutoSize = true;
            this.lbeContractType.Location = new System.Drawing.Point(48, 68);
            this.lbeContractType.Name = "lbeContractType";
            this.lbeContractType.Size = new System.Drawing.Size(87, 15);
            this.lbeContractType.TabIndex = 435;
            this.lbeContractType.Text = "Contract Type :";
            // 
            // lblSalesType
            // 
            this.lblSalesType.AutoSize = true;
            this.lblSalesType.Location = new System.Drawing.Point(574, 74);
            this.lblSalesType.Name = "lblSalesType";
            this.lblSalesType.Size = new System.Drawing.Size(73, 15);
            this.lblSalesType.TabIndex = 436;
            this.lblSalesType.Text = "Sales Type :";
            // 
            // CmbContractType
            // 
            this.CmbContractType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbContractType.FormattingEnabled = true;
            this.CmbContractType.Items.AddRange(new object[] {
            "Purchase Order",
            "Purchase Contract"});
            this.CmbContractType.Location = new System.Drawing.Point(139, 68);
            this.CmbContractType.Name = "CmbContractType";
            this.CmbContractType.Size = new System.Drawing.Size(143, 23);
            this.CmbContractType.TabIndex = 437;
            // 
            // CmbSalesType
            // 
            this.CmbSalesType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSalesType.FormattingEnabled = true;
            this.CmbSalesType.Items.AddRange(new object[] {
            "NPD",
            "Regular",
            "Discrete"});
            this.CmbSalesType.Location = new System.Drawing.Point(652, 71);
            this.CmbSalesType.Name = "CmbSalesType";
            this.CmbSalesType.Size = new System.Drawing.Size(152, 23);
            this.CmbSalesType.TabIndex = 438;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label3.Cursor = System.Windows.Forms.Cursors.Default;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(537, 130);
            this.label3.Name = "label3";
            this.label3.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label3.Size = new System.Drawing.Size(112, 15);
            this.label3.TabIndex = 439;
            this.label3.Text = "Bussiness Vertical :";
            // 
            // TxtBussinessVertical
            // 
            this.TxtBussinessVertical.AcceptsReturn = true;
            this.TxtBussinessVertical.BackColor = System.Drawing.SystemColors.Window;
            this.TxtBussinessVertical.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBussinessVertical.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtBussinessVertical.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBussinessVertical.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtBussinessVertical.Location = new System.Drawing.Point(652, 128);
            this.TxtBussinessVertical.MaxLength = 75;
            this.TxtBussinessVertical.Name = "TxtBussinessVertical";
            this.TxtBussinessVertical.ReadOnly = true;
            this.TxtBussinessVertical.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtBussinessVertical.Size = new System.Drawing.Size(203, 21);
            this.TxtBussinessVertical.TabIndex = 440;
            this.TxtBussinessVertical.Tag = "";
            this.TxtBussinessVertical.DoubleClick += new System.EventHandler(this.TxtBussinessVertical_DoubleClick);
            this.TxtBussinessVertical.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtBussinessVertical_KeyDown);
            this.TxtBussinessVertical.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBussinessVertical_KeyPress);
            // 
            // CmbTypeofMode
            // 
            this.CmbTypeofMode.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbTypeofMode.FormattingEnabled = true;
            this.CmbTypeofMode.Items.AddRange(new object[] {
            "Domestic",
            "Export"});
            this.CmbTypeofMode.Location = new System.Drawing.Point(139, 123);
            this.CmbTypeofMode.Name = "CmbTypeofMode";
            this.CmbTypeofMode.Size = new System.Drawing.Size(152, 23);
            this.CmbTypeofMode.TabIndex = 442;
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.Location = new System.Drawing.Point(43, 126);
            this.label9.Name = "label9";
            this.label9.Size = new System.Drawing.Size(90, 15);
            this.label9.TabIndex = 441;
            this.label9.Text = "Type of  Mode :";
            // 
            // WorkOrderRpt
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1347, 560);
            this.Controls.Add(this.CmbTypeofMode);
            this.Controls.Add(this.label9);
            this.Controls.Add(this.TxtBussinessVertical);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.CmbSalesType);
            this.Controls.Add(this.CmbContractType);
            this.Controls.Add(this.lblSalesType);
            this.Controls.Add(this.lbeContractType);
            this.Controls.Add(this.CmbRptType);
            this.Controls.Add(this.label8);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.TxtAccYear);
            this.Controls.Add(this.GrdInv);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.CmbInvType);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.TxtProdName);
            this.Controls.Add(this.TxtProdCode);
            this.Controls.Add(this.TxtInvoiceNo);
            this.Controls.Add(this.Wo);
            this.Controls.Add(this.dateTimePicker2);
            this.Controls.Add(this.dateTimePicker1);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.LblCustCode);
            this.Controls.Add(this.TxtCustName);
            this.Controls.Add(this.TxtCustCode);
            this.Controls.Add(this.lblHelp);
            this.Controls.Add(this.TxtLocationName);
            this.Controls.Add(this.TxtLocationCode);
            this.Controls.Add(this.LblLoc);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.Woamd);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "WorkOrderRpt";
            this.Text = "Work Order GST";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.InvoiceReport_FormClosing);
            this.Load += new System.EventHandler(this.InvoiceReport_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.InvoiceReport_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLoc;
        private System.Windows.Forms.Label label4;
        public System.Windows.Forms.Label LblCustCode;
        public System.Windows.Forms.TextBox TxtCustName;
        public System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.TextBox TxtInvoiceNo;
        private System.Windows.Forms.Label Wo;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox TxtProdName;
        public System.Windows.Forms.TextBox TxtProdCode;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox CmbInvType;
        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.Button BtnExport;
        private C1FlexDataTree _flex;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdInv;
        public System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.ComboBox CmbType;
        public System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.ComboBox CmbRptType;
        private System.Windows.Forms.Label Woamd;
        private System.Windows.Forms.Label lbeContractType;
        private System.Windows.Forms.Label lblSalesType;
        private System.Windows.Forms.ComboBox CmbContractType;
        private System.Windows.Forms.ComboBox CmbSalesType;
        public System.Windows.Forms.Label label3;
        public System.Windows.Forms.TextBox TxtBussinessVertical;
        private System.Windows.Forms.ComboBox CmbTypeofMode;
        private System.Windows.Forms.Label label9;

    }
}