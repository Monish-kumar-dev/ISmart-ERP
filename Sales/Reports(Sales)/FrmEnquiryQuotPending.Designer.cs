namespace SWOT_MFG
{
    partial class EnquiryQuotPending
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(EnquiryQuotPending));
            this.CmbPrint = new System.Windows.Forms.ComboBox();
            this.CmbInvType = new System.Windows.Forms.ComboBox();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtProdName = new System.Windows.Forms.TextBox();
            this.TxtProdCode = new System.Windows.Forms.TextBox();
            this.TxtInvoiceNo = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblCustCode = new System.Windows.Forms.Label();
            this.TxtCustName = new System.Windows.Forms.TextBox();
            this.TxtCustCode = new System.Windows.Forms.TextBox();
            this.lblHelp = new System.Windows.Forms.Label();
            this.TxtLocationName = new System.Windows.Forms.TextBox();
            this.TxtLocationCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.GrdInv = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this._flex = new SWOT_MFG.C1FlexDataTree();
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).BeginInit();
            this.SuspendLayout();
            // 
            // CmbPrint
            // 
            this.CmbPrint.FormattingEnabled = true;
            this.CmbPrint.Items.AddRange(new object[] {
            "Export To Excel",
            "Export To Pdf"});
            this.CmbPrint.Location = new System.Drawing.Point(1026, 12);
            this.CmbPrint.Name = "CmbPrint";
            this.CmbPrint.Size = new System.Drawing.Size(140, 23);
            this.CmbPrint.TabIndex = 452;
            // 
            // CmbInvType
            // 
            this.CmbInvType.FormattingEnabled = true;
            this.CmbInvType.Items.AddRange(new object[] {
            "Manufacturing",
            "Labour"});
            this.CmbInvType.Location = new System.Drawing.Point(117, 44);
            this.CmbInvType.Name = "CmbInvType";
            this.CmbInvType.Size = new System.Drawing.Size(166, 23);
            this.CmbInvType.TabIndex = 451;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Location = new System.Drawing.Point(34, 47);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(80, 15);
            this.label6.TabIndex = 450;
            this.label6.Text = "EnquiryType :";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(587, 85);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(87, 15);
            this.label5.TabIndex = 449;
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
            this.TxtProdName.Location = new System.Drawing.Point(779, 82);
            this.TxtProdName.MaxLength = 75;
            this.TxtProdName.Name = "TxtProdName";
            this.TxtProdName.ReadOnly = true;
            this.TxtProdName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdName.Size = new System.Drawing.Size(236, 21);
            this.TxtProdName.TabIndex = 447;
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
            this.TxtProdCode.Location = new System.Drawing.Point(676, 82);
            this.TxtProdCode.MaxLength = 25;
            this.TxtProdCode.Name = "TxtProdCode";
            this.TxtProdCode.ReadOnly = true;
            this.TxtProdCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtProdCode.Size = new System.Drawing.Size(103, 21);
            this.TxtProdCode.TabIndex = 448;
            this.TxtProdCode.Tag = "";
            this.TxtProdCode.DoubleClick += new System.EventHandler(this.TxtProdCode_DoubleClick);
            this.TxtProdCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtProdCode_KeyDown);
            this.TxtProdCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtProdCode_KeyPress);
            // 
            // TxtInvoiceNo
            // 
            this.TxtInvoiceNo.BackColor = System.Drawing.Color.White;
            this.TxtInvoiceNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInvoiceNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInvoiceNo.Location = new System.Drawing.Point(117, 78);
            this.TxtInvoiceNo.Name = "TxtInvoiceNo";
            this.TxtInvoiceNo.ReadOnly = true;
            this.TxtInvoiceNo.Size = new System.Drawing.Size(273, 21);
            this.TxtInvoiceNo.TabIndex = 445;
            this.TxtInvoiceNo.Tag = "S Location";
            this.TxtInvoiceNo.DoubleClick += new System.EventHandler(this.TxtInvoiceNo_DoubleClick);
            this.TxtInvoiceNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtInvoiceNo_KeyDown);
            this.TxtInvoiceNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInvoiceNo_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(41, 82);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(73, 15);
            this.label3.TabIndex = 446;
            this.label3.Text = "Enquiry No :";
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(987, 13);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(21, 21);
            this.dateTimePicker2.TabIndex = 444;
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(780, 13);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(21, 21);
            this.dateTimePicker1.TabIndex = 443;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(811, 16);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 442;
            this.label2.Text = "To Date :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(603, 16);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 441;
            this.label1.Text = "From Date :";
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.Color.White;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(883, 13);
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(126, 21);
            this.TxtTo.TabIndex = 440;
            this.TxtTo.Tag = "S Location";
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(676, 13);
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(126, 21);
            this.TxtFrom.TabIndex = 439;
            this.TxtFrom.Tag = "S Location";
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            // 
            // LblCustCode
            // 
            this.LblCustCode.AutoSize = true;
            this.LblCustCode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.LblCustCode.Cursor = System.Windows.Forms.Cursors.Default;
            this.LblCustCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCustCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblCustCode.Location = new System.Drawing.Point(576, 52);
            this.LblCustCode.Name = "LblCustCode";
            this.LblCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.LblCustCode.Size = new System.Drawing.Size(98, 15);
            this.LblCustCode.TabIndex = 438;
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
            this.TxtCustName.Location = new System.Drawing.Point(769, 48);
            this.TxtCustName.MaxLength = 75;
            this.TxtCustName.Name = "TxtCustName";
            this.TxtCustName.ReadOnly = true;
            this.TxtCustName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustName.Size = new System.Drawing.Size(247, 21);
            this.TxtCustName.TabIndex = 436;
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
            this.TxtCustCode.Location = new System.Drawing.Point(676, 48);
            this.TxtCustCode.MaxLength = 25;
            this.TxtCustCode.Name = "TxtCustCode";
            this.TxtCustCode.ReadOnly = true;
            this.TxtCustCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtCustCode.Size = new System.Drawing.Size(93, 21);
            this.TxtCustCode.TabIndex = 437;
            this.TxtCustCode.Tag = "";
            this.TxtCustCode.DoubleClick += new System.EventHandler(this.TxtCustCode_DoubleClick);
            this.TxtCustCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustCode_KeyDown);
            this.TxtCustCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustCode_KeyPress);
            // 
            // lblHelp
            // 
            this.lblHelp.AutoSize = true;
            this.lblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblHelp.ForeColor = System.Drawing.Color.Blue;
            this.lblHelp.Location = new System.Drawing.Point(484, 16);
            this.lblHelp.Name = "lblHelp";
            this.lblHelp.Size = new System.Drawing.Size(105, 15);
            this.lblHelp.TabIndex = 435;
            this.lblHelp.Text = "Press F1 For Help";
            this.lblHelp.Visible = false;
            // 
            // TxtLocationName
            // 
            this.TxtLocationName.BackColor = System.Drawing.Color.White;
            this.TxtLocationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationName.Location = new System.Drawing.Point(221, 13);
            this.TxtLocationName.Name = "TxtLocationName";
            this.TxtLocationName.ReadOnly = true;
            this.TxtLocationName.Size = new System.Drawing.Size(238, 21);
            this.TxtLocationName.TabIndex = 432;
            // 
            // TxtLocationCode
            // 
            this.TxtLocationCode.BackColor = System.Drawing.Color.White;
            this.TxtLocationCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtLocationCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtLocationCode.Location = new System.Drawing.Point(118, 13);
            this.TxtLocationCode.Name = "TxtLocationCode";
            this.TxtLocationCode.ReadOnly = true;
            this.TxtLocationCode.Size = new System.Drawing.Size(103, 21);
            this.TxtLocationCode.TabIndex = 431;
            this.TxtLocationCode.Tag = "S Location";
            this.TxtLocationCode.DoubleClick += new System.EventHandler(this.TxtLocationCode_DoubleClick);
            this.TxtLocationCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtLocationCode_KeyDown);
            this.TxtLocationCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtLocationCode_KeyPress);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(22, 16);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(92, 15);
            this.LblLoc.TabIndex = 433;
            this.LblLoc.Text = "Location Code :";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(464, 16);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(12, 15);
            this.label4.TabIndex = 434;
            this.label4.Text = "*";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(1126, 46);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(93, 29);
            this.BtnCancel.TabIndex = 430;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(1026, 46);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(93, 29);
            this.BtnProcess.TabIndex = 429;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.AcceptsReturn = true;
            this.TxtAccYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtAccYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtAccYear.Location = new System.Drawing.Point(1468, 16);
            this.TxtAccYear.MaxLength = 25;
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtAccYear.Size = new System.Drawing.Size(103, 21);
            this.TxtAccYear.TabIndex = 455;
            this.TxtAccYear.Tag = "";
            this.TxtAccYear.Visible = false;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1174, 10);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(93, 29);
            this.BtnExport.TabIndex = 457;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1226, 46);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(93, 29);
            this.BtnPrint.TabIndex = 456;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            // 
            // GrdInv
            // 
            this.GrdInv.ColumnInfo = "10,1,0,0,0,100,Columns:";
            this.GrdInv.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdInv.GridColorFixed = System.Drawing.SystemColors.ControlDark;
            this.GrdInv.Location = new System.Drawing.Point(15, 125);
            this.GrdInv.Name = "GrdInv";
            this.GrdInv.NodeClosedPicture = null;
            this.GrdInv.NodeOpenPicture = null;
            this.GrdInv.OutlineCol = -1;
            this.GrdInv.Size = new System.Drawing.Size(1110, 516);
            this.GrdInv.StyleInfo = resources.GetString("GrdInv.StyleInfo");
            this.GrdInv.TabIndex = 454;
            this.GrdInv.TreeColor = System.Drawing.Color.DarkGray;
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
            this._flex.Location = new System.Drawing.Point(282, 264);
            this._flex.Name = "_flex";
            this._flex.Rows.DefaultSize = 26;
            this._flex.ShowCursor = true;
            this._flex.Size = new System.Drawing.Size(424, 121);
            this._flex.StyleInfo = resources.GetString("_flex.StyleInfo");
            this._flex.TabIndex = 453;
            this._flex.Visible = false;
            this._flex.VisualStyle = C1.Win.C1FlexGrid.VisualStyle.Office2010Black;
            // 
            // EnquiryQuotPending
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1321, 647);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.TxtAccYear);
            this.Controls.Add(this.GrdInv);
            this.Controls.Add(this._flex);
            this.Controls.Add(this.CmbPrint);
            this.Controls.Add(this.CmbInvType);
            this.Controls.Add(this.label6);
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
            this.Name = "EnquiryQuotPending";
            this.Text = "Enquiry Vs Quotation Pending ";
            ((System.ComponentModel.ISupportInitialize)(this.GrdInv)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this._flex)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.ComboBox CmbPrint;
        private System.Windows.Forms.ComboBox CmbInvType;
        private System.Windows.Forms.Label label6;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox TxtProdName;
        public System.Windows.Forms.TextBox TxtProdCode;
        private System.Windows.Forms.TextBox TxtInvoiceNo;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        public System.Windows.Forms.Label LblCustCode;
        public System.Windows.Forms.TextBox TxtCustName;
        public System.Windows.Forms.TextBox TxtCustCode;
        private System.Windows.Forms.Label lblHelp;
        private System.Windows.Forms.TextBox TxtLocationName;
        private System.Windows.Forms.TextBox TxtLocationCode;
        private System.Windows.Forms.Label LblLoc;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnProcess;
        public System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnPrint;
        private C1FlexDataTree _flex;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdInv;
    }
}