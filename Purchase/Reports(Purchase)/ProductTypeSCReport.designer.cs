namespace  SWOT_MFG

{
    partial class ProductTypeSCReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(ProductTypeSCReport));
            this.BtnProcess = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtSubcName = new System.Windows.Forms.TextBox();
            this.TxtSubCode = new System.Windows.Forms.TextBox();
            this.LblLoc = new System.Windows.Forms.Label();
            this.Lblitemcode = new System.Windows.Forms.Label();
            this.TxtItemName = new System.Windows.Forms.TextBox();
            this.TxtItemCode = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.label5 = new System.Windows.Forms.Label();
            this.TxtOperationName = new System.Windows.Forms.TextBox();
            this.TxtOprecode = new System.Windows.Forms.TextBox();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.label6 = new System.Windows.Forms.Label();
            this.CmbInvType = new System.Windows.Forms.ComboBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.GrdSub = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.Cmbtypes = new System.Windows.Forms.ComboBox();
            this.label3 = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSub)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(878, 5);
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
            this.BtnCancel.Location = new System.Drawing.Point(964, 5);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 25);
            this.BtnCancel.TabIndex = 8;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtSubcName
            // 
            this.TxtSubcName.BackColor = System.Drawing.Color.White;
            this.TxtSubcName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubcName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubcName.Location = new System.Drawing.Point(692, 14);
            this.TxtSubcName.Name = "TxtSubcName";
            this.TxtSubcName.ReadOnly = true;
            this.TxtSubcName.Size = new System.Drawing.Size(168, 21);
            this.TxtSubcName.TabIndex = 372;
            this.TxtSubcName.Visible = false;
            // 
            // TxtSubCode
            // 
            this.TxtSubCode.BackColor = System.Drawing.Color.White;
            this.TxtSubCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSubCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSubCode.Location = new System.Drawing.Point(603, 14);
            this.TxtSubCode.Name = "TxtSubCode";
            this.TxtSubCode.ReadOnly = true;
            this.TxtSubCode.Size = new System.Drawing.Size(89, 21);
            this.TxtSubCode.TabIndex = 371;
            this.TxtSubCode.Tag = "";
            this.TxtSubCode.Visible = false;
            this.TxtSubCode.DoubleClick += new System.EventHandler(this.TxtSubCode_DoubleClick);
            this.TxtSubCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSubCode_KeyDown);
            this.TxtSubCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSubCode_KeyPress);
            // 
            // LblLoc
            // 
            this.LblLoc.AutoSize = true;
            this.LblLoc.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoc.Location = new System.Drawing.Point(476, 17);
            this.LblLoc.Name = "LblLoc";
            this.LblLoc.Size = new System.Drawing.Size(121, 15);
            this.LblLoc.TabIndex = 373;
            this.LblLoc.Text = "Subcontractor Code :";
            this.LblLoc.Visible = false;
            // 
            // Lblitemcode
            // 
            this.Lblitemcode.AutoSize = true;
            this.Lblitemcode.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Lblitemcode.Cursor = System.Windows.Forms.Cursors.Default;
            this.Lblitemcode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Lblitemcode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.Lblitemcode.Location = new System.Drawing.Point(32, 50);
            this.Lblitemcode.Name = "Lblitemcode";
            this.Lblitemcode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.Lblitemcode.Size = new System.Drawing.Size(69, 15);
            this.Lblitemcode.TabIndex = 378;
            this.Lblitemcode.Text = "Item Code :";
            this.Lblitemcode.Visible = false;
            // 
            // TxtItemName
            // 
            this.TxtItemName.AcceptsReturn = true;
            this.TxtItemName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemName.Location = new System.Drawing.Point(187, 47);
            this.TxtItemName.MaxLength = 75;
            this.TxtItemName.Name = "TxtItemName";
            this.TxtItemName.ReadOnly = true;
            this.TxtItemName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemName.Size = new System.Drawing.Size(212, 21);
            this.TxtItemName.TabIndex = 376;
            this.TxtItemName.Tag = "";
            this.TxtItemName.Visible = false;
            // 
            // TxtItemCode
            // 
            this.TxtItemCode.AcceptsReturn = true;
            this.TxtItemCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtItemCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtItemCode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtItemCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtItemCode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtItemCode.Location = new System.Drawing.Point(107, 47);
            this.TxtItemCode.MaxLength = 25;
            this.TxtItemCode.Name = "TxtItemCode";
            this.TxtItemCode.ReadOnly = true;
            this.TxtItemCode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtItemCode.Size = new System.Drawing.Size(80, 21);
            this.TxtItemCode.TabIndex = 377;
            this.TxtItemCode.Tag = "";
            this.TxtItemCode.Visible = false;
            this.TxtItemCode.DoubleClick += new System.EventHandler(this.TxtItemCode_DoubleClick);
            this.TxtItemCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtItemCode_KeyDown);
            this.TxtItemCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtItemCode_KeyPress);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.Color.White;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(944, 47);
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
            this.TxtTo.Location = new System.Drawing.Point(1122, 47);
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
            this.label1.Location = new System.Drawing.Point(870, 50);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(71, 15);
            this.label1.TabIndex = 381;
            this.label1.Text = "From Date :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(1060, 50);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(56, 15);
            this.label2.TabIndex = 382;
            this.label2.Text = "To Date :";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(1033, 47);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 21);
            this.dateTimePicker1.TabIndex = 383;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Location = new System.Drawing.Point(1211, 47);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(19, 21);
            this.dateTimePicker2.TabIndex = 384;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.label5.Cursor = System.Windows.Forms.Cursors.Default;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(486, 49);
            this.label5.Name = "label5";
            this.label5.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.label5.Size = new System.Drawing.Size(99, 15);
            this.label5.TabIndex = 389;
            this.label5.Text = "Operation Code :";
            this.label5.Visible = false;
            // 
            // TxtOperationName
            // 
            this.TxtOperationName.AcceptsReturn = true;
            this.TxtOperationName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOperationName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOperationName.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtOperationName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOperationName.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtOperationName.Location = new System.Drawing.Point(680, 44);
            this.TxtOperationName.MaxLength = 75;
            this.TxtOperationName.Name = "TxtOperationName";
            this.TxtOperationName.ReadOnly = true;
            this.TxtOperationName.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtOperationName.Size = new System.Drawing.Size(181, 21);
            this.TxtOperationName.TabIndex = 387;
            this.TxtOperationName.Tag = "";
            this.TxtOperationName.Visible = false;
            // 
            // TxtOprecode
            // 
            this.TxtOprecode.AcceptsReturn = true;
            this.TxtOprecode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtOprecode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtOprecode.Cursor = System.Windows.Forms.Cursors.IBeam;
            this.TxtOprecode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtOprecode.ForeColor = System.Drawing.SystemColors.WindowText;
            this.TxtOprecode.Location = new System.Drawing.Point(591, 44);
            this.TxtOprecode.MaxLength = 25;
            this.TxtOprecode.Name = "TxtOprecode";
            this.TxtOprecode.ReadOnly = true;
            this.TxtOprecode.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.TxtOprecode.Size = new System.Drawing.Size(89, 21);
            this.TxtOprecode.TabIndex = 388;
            this.TxtOprecode.Tag = "";
            this.TxtOprecode.Visible = false;
            this.TxtOprecode.DoubleClick += new System.EventHandler(this.TxtOprecode_DoubleClick);
            this.TxtOprecode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtOprecode_KeyDown);
            this.TxtOprecode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtOprecode_KeyPress);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(1137, 5);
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
            this.label6.Size = new System.Drawing.Size(84, 15);
            this.label6.TabIndex = 393;
            this.label6.Text = "Product Type :";
            this.label6.Visible = false;
            // 
            // CmbInvType
            // 
            this.CmbInvType.FormattingEnabled = true;
            this.CmbInvType.Items.AddRange(new object[] {
            "Runner",
            "Repeater",
            "Stranger",
            "Mould",
            "Hose",
            "Cutting",
            "silicon",
            "Extrusion",
            "Boc"});
            this.CmbInvType.Location = new System.Drawing.Point(112, 12);
            this.CmbInvType.Name = "CmbInvType";
            this.CmbInvType.Size = new System.Drawing.Size(143, 23);
            this.CmbInvType.TabIndex = 394;
            this.CmbInvType.Visible = false;
            this.CmbInvType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbInvType_KeyDown);
            this.CmbInvType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbInvType_KeyPress);
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(1052, 5);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 25);
            this.BtnExport.TabIndex = 426;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // GrdSub
            // 
            this.GrdSub.BackColor = System.Drawing.Color.White;
            this.GrdSub.BackColorAlternate = System.Drawing.Color.White;
            this.GrdSub.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdSub.BackColorFixed = System.Drawing.Color.CadetBlue;
            this.GrdSub.BackColorSel = System.Drawing.SystemColors.Window;
            this.GrdSub.Cols = 12;
            this.GrdSub.ColumnInfo = "12,0,0,0,0,100,Columns:1{AllowDragging:False;}\t10{Style:\"Format:\"\"N2\"\";DataType:S" +
    "ystem.Decimal;TextAlign:GeneralCenter;\";}\t11{Style:\"Format:\"\"N2\"\";DataType:Syste" +
    "m.Decimal;TextAlign:GeneralCenter;\";}\t";
            this.GrdSub.ExplorerBar = C1.Win.C1FlexGrid.Classic.ExplorerBarSettings.flexExSortShow;
            this.GrdSub.FixedCols = 0;
            this.GrdSub.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdSub.ForeColor = System.Drawing.Color.Black;
            this.GrdSub.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdSub.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdSub.GridColor = System.Drawing.Color.Wheat;
            this.GrdSub.GridColorFixed = System.Drawing.Color.Black;
            this.GrdSub.Location = new System.Drawing.Point(18, 85);
            this.GrdSub.Name = "GrdSub";
            this.GrdSub.NodeClosedPicture = null;
            this.GrdSub.NodeOpenPicture = null;
            this.GrdSub.OutlineCol = -1;
            this.GrdSub.Size = new System.Drawing.Size(1199, 485);
            this.GrdSub.StyleInfo = resources.GetString("GrdSub.StyleInfo");
            this.GrdSub.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdSub.TabIndex = 428;
            this.GrdSub.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // Cmbtypes
            // 
            this.Cmbtypes.FormattingEnabled = true;
            this.Cmbtypes.Items.AddRange(new object[] {
            "Product Type Wise",
            "SubContractor Wise"});
            this.Cmbtypes.Location = new System.Drawing.Point(321, 5);
            this.Cmbtypes.Name = "Cmbtypes";
            this.Cmbtypes.Size = new System.Drawing.Size(146, 23);
            this.Cmbtypes.TabIndex = 430;
            this.Cmbtypes.SelectedIndexChanged += new System.EventHandler(this.Cmbtypes_SelectedIndexChanged);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(274, 6);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(42, 15);
            this.label3.TabIndex = 429;
            this.label3.Text = " Type :";
            // 
            // ProductTypeSCReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1238, 585);
            this.Controls.Add(this.Cmbtypes);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.GrdSub);
            this.Controls.Add(this.BtnExport);
            this.Controls.Add(this.CmbInvType);
            this.Controls.Add(this.label6);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.label5);
            this.Controls.Add(this.TxtOperationName);
            this.Controls.Add(this.TxtOprecode);
            this.Controls.Add(this.dateTimePicker2);
            this.Controls.Add(this.dateTimePicker1);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.TxtTo);
            this.Controls.Add(this.TxtFrom);
            this.Controls.Add(this.Lblitemcode);
            this.Controls.Add(this.TxtItemName);
            this.Controls.Add(this.TxtItemCode);
            this.Controls.Add(this.TxtSubcName);
            this.Controls.Add(this.TxtSubCode);
            this.Controls.Add(this.LblLoc);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnProcess);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "ProductTypeSCReport";
            this.Tag = "Product Type Report";
            this.Text = "Product Type Summary ";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.InvoiceReport_FormClosing);
            this.Load += new System.EventHandler(this.InvoiceReport_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.InvoiceReport_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSub)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox TxtSubcName;
        private System.Windows.Forms.TextBox TxtSubCode;
        private System.Windows.Forms.Label LblLoc;
        public System.Windows.Forms.Label Lblitemcode;
        public System.Windows.Forms.TextBox TxtItemName;
        public System.Windows.Forms.TextBox TxtItemCode;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        public System.Windows.Forms.Label label5;
        public System.Windows.Forms.TextBox TxtOperationName;
        public System.Windows.Forms.TextBox TxtOprecode;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.ComboBox CmbInvType;
        private System.Windows.Forms.Button BtnExport;
        private C1FlexDataTree _flex;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdSub;
        private System.Windows.Forms.ComboBox Cmbtypes;
        private System.Windows.Forms.Label label3;

    }
}