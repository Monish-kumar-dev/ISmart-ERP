namespace  SWOT_MFG

{
    partial class InvoiceReportNew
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(InvoiceReportNew));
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
            this.label3 = new System.Windows.Forms.Label();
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
            this.CmbTally = new System.Windows.Forms.CheckBox();
            this.TxtCatCode = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.TxtCatName = new System.Windows.Forms.TextBox();
            this.label9 = new System.Windows.Forms.Label();
            this.TxtSalesType = new System.Windows.Forms.TextBox();
            this.TxtContractType = new System.Windows.Forms.TextBox();
            this.label10 = new System.Windows.Forms.Label();
            this.CmpItemType = new System.Windows.Forms.ComboBox();
            this.label11 = new System.Windows.Forms.Label();
            this.label12 = new System.Windows.Forms.Label();
            this.TxtCostCenter = new System.Windows.Forms.TextBox();
            this.label13 = new System.Windows.Forms.Label();
            this.TxtBussinessVertical = new System.Windows.Forms.TextBox();
            this.ChkCancel = new System.Windows.Forms.CheckBox();
            this._flex = new SWOT_MFG.C1FlexDataTree();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(957, 5);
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
            this.BtnCancel.Location = new System.Drawing.Point(1043, 5);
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
            this.lblHelp.Location = new System.Drawing.Point(408, 45);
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
            this.TxtLocationName.Location = new System.Drawing.Point(192, 40);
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
            this.TxtLocationCode.Location = new System.Drawing.Point(103, 40);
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
            this.LblLoc.Location = new System.Drawing.Point(8, 44);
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
            this.label4.Location = new System.Drawing.Point(398, 42);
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
            this.LblCustCode.Location = new System.Drawing.Point(2, 74);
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
            this.TxtCustName.Location = new System.Drawing.Point(185, 71);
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
            this.TxtCustCode.Location = new System.Drawing.Point(105, 71);
            this.TxtCustCode.MaxLength = 25;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustCode.Size = new System.Drawing.Size(80, 21);
            this.TxtCustCode.TabIndex = 377;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.txtCustCode_DoubleClick);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtCustCode_KeyPress);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(507, 5);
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
            this.TxtTo.Location = new System.Drawing.Point(685, 5);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(108, 21);
            this.TxtTo.TabIndex = 380;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(433, 8);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 381;
            this.label1.Text = "From Date :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(623, 8);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 382;
            this.label2.Text = "To Date :";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(596, 5);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 21);
            this.dateTimePicker1.TabIndex = 383;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(774, 5);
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
            this.TxtInvoiceNo.Location = new System.Drawing.Point(105, 98);
            this.TxtInvoiceNo.Name = "TxtInvoiceNo";
            this.TxtInvoiceNo.ReadOnly = true;
            this.TxtInvoiceNo.Size = new System.Drawing.Size(234, 21);
            this.TxtInvoiceNo.TabIndex = 385;
            this.TxtInvoiceNo.Tag = "";
            this.TxtInvoiceNo.DoubleClick += new System.EventHandler(this.TxtInvoiceNo_DoubleClick);
            this.TxtInvoiceNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInvoiceNo_KeyDown);
            this.TxtInvoiceNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInvoiceNo_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(32, 101);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(70, 15);
            this.label3.TabIndex = 386;
            this.label3.Text = "Invoice No :";
            this.label3.Visible = false;
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(528, 42);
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
            this.TxtProdName.Location = new System.Drawing.Point(707, 39);
            this.TxtProdName.MaxLength = 75;
            this.TxtProdName.Name = "TxtProdName";
            this.TxtProdName.ReadOnly = true;
            this.TxtProdName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdName.Size = new System.Drawing.Size(181, 21);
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
            this.TxtProdCode.Location = new System.Drawing.Point(618, 39);
            this.TxtProdCode.MaxLength = 25;
            this.TxtProdCode.Name = "TxtProdCode";
            this.TxtProdCode.ReadOnly = true;
            this.TxtProdCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdCode.Size = new System.Drawing.Size(89, 21);
            this.TxtProdCode.TabIndex = 388;
            this.TxtProdCode.Tag = "";
            this.TxtProdCode.DoubleClick += new System.EventHandler(this.TxtProdCode_DoubleClick);
            this.TxtProdCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProdCode_KeyDown);
            this.TxtProdCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProdCode_KeyPress);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1216, 5);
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
            this.label6.Location = new System.Drawing.Point(22, 13);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(80, 15);
            this.label6.TabIndex = 393;
            this.label6.Text = "Invoice Type :";
            // 
            // CmbInvType
            // 
            this.CmbInvType.FormattingEnabled = true;
            this.CmbInvType.Items.AddRange(new object[] {
            "Manufacturing",
            "Labour",
            "Scrap",
            "Supplementary",
            "Purchase Return",
            "General",
            "RM Sales",
            "Trading",
            "Service",
            "Tool",
            "Npd",
            "Export Invoice",
            "Credit Note"});
            this.CmbInvType.Location = new System.Drawing.Point(105, 10);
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
            "Export To Pdf",
            "Export To CSV"});
            this.CmbPrint.Location = new System.Drawing.Point(823, 5);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(114, 23);
            this.CmbPrint.TabIndex = 425;
            this.CmbPrint.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbPrint_KeyDown);
            this.CmbPrint.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbPrint_KeyPress);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1131, 5);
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
            this.GrdInv.ExplorerBar = C1.Win.C1FlexGrid.Classic.ExplorerBarSettings.flexExSortShow;
            this.GrdInv.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdInv.ForeColor = System.Drawing.Color.Black;
            this.GrdInv.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdInv.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdInv.GridColor = System.Drawing.Color.Wheat;
            this.GrdInv.GridColorFixed = System.Drawing.Color.Black;
            this.GrdInv.Location = new System.Drawing.Point(2, 151);
            this.GrdInv.Name = "GrdInv";
            this.GrdInv.NodeClosedPicture = null;
            this.GrdInv.NodeOpenPicture = null;
            this.GrdInv.OutlineCol = -1;
            this.GrdInv.Size = new System.Drawing.Size(1325, 423);
            this.GrdInv.StyleInfo = resources.GetString("GrdInv.StyleInfo");
            this.GrdInv.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdInv.TabIndex = 428;
            this.GrdInv.TreeColor = System.Drawing.Color.DarkGray;
            this.GrdInv.Click += new System.EventHandler(this.GrdInv_Click);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.AcceptsReturn = true;
            this.TxtAccYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtAccYear.Location = new System.Drawing.Point(1210, 44);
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
            this.CmbType.Location = new System.Drawing.Point(1257, 74);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(43, 23);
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
            this.label7.Location = new System.Drawing.Point(1172, 76);
            this.label7.Name = "label7";
            this.label7.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label7.Size = new System.Drawing.Size(79, 15);
            this.label7.TabIndex = 431;
            this.label7.Text = "Report Type :";
            this.label7.Visible = false;
            // 
            // CmbTally
            // 
            this.CmbTally.AutoSize = true;
            this.CmbTally.Location = new System.Drawing.Point(260, 11);
            this.CmbTally.Name = "CmbTally";
            this.CmbTally.Size = new System.Drawing.Size(91, 19);
            this.CmbTally.TabIndex = 432;
            this.CmbTally.Text = "Tally Report";
            this.CmbTally.UseVisualStyleBackColor = true;
            this.CmbTally.CheckedChanged += new System.EventHandler(this.CmbTally_CheckedChanged);
            // 
            // TxtCatCode
            // 
            this.TxtCatCode.AcceptsReturn = true;
            this.TxtCatCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCatCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCatCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCatCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCatCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCatCode.Location = new System.Drawing.Point(618, 71);
            this.TxtCatCode.MaxLength = 25;
            this.TxtCatCode.Name = "TxtCatCode";
            this.TxtCatCode.ReadOnly = true;
            this.TxtCatCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCatCode.Size = new System.Drawing.Size(89, 21);
            this.TxtCatCode.TabIndex = 433;
            this.TxtCatCode.Tag = "";
            this.TxtCatCode.DoubleClick += new System.EventHandler(this.TxtCatCode_DoubleClick);
            this.TxtCatCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCatCode_KeyDown);
            this.TxtCatCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCatCode_KeyPress);
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label8.Cursor = System.Windows.Forms.Cursors.Default;
            this.label8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label8.Location = new System.Drawing.Point(553, 74);
            this.label8.Name = "label8";
            this.label8.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label8.Size = new System.Drawing.Size(61, 15);
            this.label8.TabIndex = 434;
            this.label8.Text = "Category :";
            // 
            // TxtCatName
            // 
            this.TxtCatName.AcceptsReturn = true;
            this.TxtCatName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCatName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCatName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtCatName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCatName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtCatName.Location = new System.Drawing.Point(707, 71);
            this.TxtCatName.MaxLength = 25;
            this.TxtCatName.Name = "TxtCatName";
            this.TxtCatName.ReadOnly = true;
            this.TxtCatName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCatName.Size = new System.Drawing.Size(181, 21);
            this.TxtCatName.TabIndex = 435;
            this.TxtCatName.Tag = "";
            // 
            // label9
            // 
            this.label9.AutoSize = true;
            this.label9.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label9.Cursor = System.Windows.Forms.Cursors.Default;
            this.label9.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label9.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label9.Location = new System.Drawing.Point(541, 100);
            this.label9.Name = "label9";
            this.label9.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label9.Size = new System.Drawing.Size(73, 15);
            this.label9.TabIndex = 436;
            this.label9.Text = "Sales Type :";
            // 
            // TxtSalesType
            // 
            this.TxtSalesType.AcceptsReturn = true;
            this.TxtSalesType.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSalesType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSalesType.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtSalesType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSalesType.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtSalesType.Location = new System.Drawing.Point(618, 99);
            this.TxtSalesType.MaxLength = 25;
            this.TxtSalesType.Name = "TxtSalesType";
            this.TxtSalesType.ReadOnly = true;
            this.TxtSalesType.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtSalesType.Size = new System.Drawing.Size(173, 21);
            this.TxtSalesType.TabIndex = 437;
            this.TxtSalesType.Tag = "";
            this.TxtSalesType.DoubleClick += new System.EventHandler(this.TxtSalesType_DoubleClick);
            this.TxtSalesType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSalesType_KeyDown);
            this.TxtSalesType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSalesType_KeyPress);
            // 
            // TxtContractType
            // 
            this.TxtContractType.AcceptsReturn = true;
            this.TxtContractType.BackColor = System.Drawing.SystemColors.Window;
            this.TxtContractType.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtContractType.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtContractType.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtContractType.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtContractType.Location = new System.Drawing.Point(1003, 40);
            this.TxtContractType.MaxLength = 25;
            this.TxtContractType.Name = "TxtContractType";
            this.TxtContractType.ReadOnly = true;
            this.TxtContractType.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtContractType.Size = new System.Drawing.Size(173, 21);
            this.TxtContractType.TabIndex = 439;
            this.TxtContractType.Tag = "";
            this.TxtContractType.DoubleClick += new System.EventHandler(this.TxtContractType_DoubleClick);
            this.TxtContractType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtContractType_KeyDown);
            this.TxtContractType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtContractType_KeyPress);
            // 
            // label10
            // 
            this.label10.AutoSize = true;
            this.label10.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label10.Cursor = System.Windows.Forms.Cursors.Default;
            this.label10.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label10.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label10.Location = new System.Drawing.Point(912, 42);
            this.label10.Name = "label10";
            this.label10.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label10.Size = new System.Drawing.Size(87, 15);
            this.label10.TabIndex = 438;
            this.label10.Text = "Contract Type :";
            // 
            // CmpItemType
            // 
            this.CmpItemType.FormattingEnabled = true;
            this.CmpItemType.Items.AddRange(new object[] {
            "Select",
            "Runner",
            "Repeater",
            "Stranger",
            "Mould",
            "Hose",
            "Cutting",
            "silicon",
            "Extrusion",
            "Boc",
            "Anabond"});
            this.CmpItemType.Location = new System.Drawing.Point(1003, 74);
            this.CmpItemType.Name = "CmpItemType";
            this.CmpItemType.Size = new System.Drawing.Size(143, 23);
            this.CmpItemType.TabIndex = 443;
            // 
            // label11
            // 
            this.label11.AutoSize = true;
            this.label11.Location = new System.Drawing.Point(932, 78);
            this.label11.Name = "label11";
            this.label11.Size = new System.Drawing.Size(66, 15);
            this.label11.TabIndex = 442;
            this.label11.Text = "Item Type :";
            // 
            // label12
            // 
            this.label12.AutoSize = true;
            this.label12.Location = new System.Drawing.Point(922, 100);
            this.label12.Name = "label12";
            this.label12.Size = new System.Drawing.Size(76, 15);
            this.label12.TabIndex = 444;
            this.label12.Text = "Cost Center :";
            // 
            // TxtCostCenter
            // 
            this.TxtCostCenter.Location = new System.Drawing.Point(1004, 99);
            this.TxtCostCenter.Name = "TxtCostCenter";
            this.TxtCostCenter.Size = new System.Drawing.Size(172, 21);
            this.TxtCostCenter.TabIndex = 445;
            this.TxtCostCenter.DoubleClick += new System.EventHandler(this.TxtCostCenter_DoubleClick);
            this.TxtCostCenter.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCostCenter_KeyDown);
            this.TxtCostCenter.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCostCenter_KeyPress);
            // 
            // label13
            // 
            this.label13.AutoSize = true;
            this.label13.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label13.Location = new System.Drawing.Point(509, 128);
            this.label13.Name = "label13";
            this.label13.Size = new System.Drawing.Size(106, 15);
            this.label13.TabIndex = 446;
            this.label13.Text = "Business Vertical :";
            // 
            // TxtBussinessVertical
            // 
            this.TxtBussinessVertical.BackColor = System.Drawing.Color.White;
            this.TxtBussinessVertical.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBussinessVertical.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBussinessVertical.Location = new System.Drawing.Point(618, 126);
            this.TxtBussinessVertical.Name = "TxtBussinessVertical";
            this.TxtBussinessVertical.ReadOnly = true;
            this.TxtBussinessVertical.Size = new System.Drawing.Size(234, 21);
            this.TxtBussinessVertical.TabIndex = 447;
            this.TxtBussinessVertical.Tag = "";
            this.TxtBussinessVertical.DoubleClick += new System.EventHandler(this.TxtB_DoubleClick);
            this.TxtBussinessVertical.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtBussinessVertical_KeyDown);
            this.TxtBussinessVertical.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBussinessVertical_KeyPress);
            // 
            // ChkCancel
            // 
            this.ChkCancel.AutoSize = true;
            this.ChkCancel.Location = new System.Drawing.Point(358, 12);
            this.ChkCancel.Name = "ChkCancel";
            this.ChkCancel.Size = new System.Drawing.Size(64, 19);
            this.ChkCancel.TabIndex = 448;
            this.ChkCancel.Text = "Cancel";
            this.ChkCancel.UseVisualStyleBackColor = true;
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
            this._flex.Location = new System.Drawing.Point(241, 242);
            this._flex.Name = "_flex";
            this._flex.Rows.DefaultSize = 26;
            this._flex.ShowCursor = true;
            this._flex.Size = new System.Drawing.Size(364, 105);
            this._flex.StyleInfo = resources.GetString("_flex.StyleInfo");
            this._flex.TabIndex = 427;
            this._flex.Visible = false;
            this._flex.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2010Black;
            // 
            // InvoiceReportNew
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1347, 585);
            this.Controls.Add(this.ChkCancel);
            this.Controls.Add(this.TxtBussinessVertical);
            this.Controls.Add(this.label13);
            this.Controls.Add(this.TxtCostCenter);
            this.Controls.Add(this.label12);
            this.Controls.Add(this.CmpItemType);
            this.Controls.Add(this.label11);
            this.Controls.Add(this.TxtContractType);
            this.Controls.Add(this.label10);
            this.Controls.Add(this.TxtSalesType);
            this.Controls.Add(this.label9);
            this.Controls.Add(this.TxtCatName);
            this.Controls.Add(this.label8);
            this.Controls.Add(this.TxtCatCode);
            this.Controls.Add(this.CmbTally);
            this.Controls.Add(this.label7);
            this.Controls.Add(this.CmbType);
            this.Controls.Add(this.TxtAccYear);
            this.Controls.Add(this.GrdInv);
            this.Controls.Add(this._flex);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.CmbInvType);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.TxtProdName);
            this.Controls.Add(this.TxtProdCode);
            this.Controls.Add(this.TxtInvoiceNo);
            this.Controls.Add(this.label3);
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
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "InvoiceReportNew";
            this.Text = "Invoice ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.InvoiceReport_FormClosing);
            this.Load += new System.EventHandler(this.InvoiceReport_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.InvoiceReport_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).EndInit();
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
        private System.Windows.Forms.Label label3;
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
        private System.Windows.Forms.CheckBox CmbTally;
        public System.Windows.Forms.TextBox TxtCatCode;
        public System.Windows.Forms.Label label8;
        public System.Windows.Forms.TextBox TxtCatName;
        public System.Windows.Forms.Label label9;
        public System.Windows.Forms.TextBox TxtSalesType;
        public System.Windows.Forms.TextBox TxtContractType;
        public System.Windows.Forms.Label label10;
        private System.Windows.Forms.ComboBox CmpItemType;
        private System.Windows.Forms.Label label11;
        private System.Windows.Forms.Label label12;
        private System.Windows.Forms.TextBox TxtCostCenter;
        private System.Windows.Forms.Label label13;
        private System.Windows.Forms.TextBox TxtBussinessVertical;
        private System.Windows.Forms.CheckBox ChkCancel;

    }
}