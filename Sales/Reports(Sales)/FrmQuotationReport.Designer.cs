namespace SWOT_MFG
{
    partial class FrmQuotationReport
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmQuotationReport));
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.label1 = new System.Windows.Forms.Label();
            this.TxtStatus = new System.Windows.Forms.TextBox();
            this.TxtBusinessvertical = new System.Windows.Forms.TextBox();
            this.LblType = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.TxtCustomerName = new System.Windows.Forms.TextBox();
            this.TxtCustomerCode = new System.Windows.Forms.TextBox();
            this.LblEnquiryNo = new System.Windows.Forms.Label();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TxtPreparedBy = new System.Windows.Forms.TextBox();
            this.LblStatus = new System.Windows.Forms.Label();
            this.LblPreparedBy = new System.Windows.Forms.Label();
            this.LblCustomerCode = new System.Windows.Forms.Label();
            this.TxtQuotationNo = new System.Windows.Forms.TextBox();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.LblToDate = new System.Windows.Forms.Label();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.CmbEnquiryType = new System.Windows.Forms.ComboBox();
            this.LblEnquiryType = new System.Windows.Forms.Label();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.GrdEnquiry = new C1.Win.C1FlexGrid.Classic.C1FlexGridClassic();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEnquiry)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.TxtStatus);
            this.groupBox1.Controls.Add(this.TxtBusinessvertical);
            this.groupBox1.Controls.Add(this.LblType);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.CmbType);
            this.groupBox1.Controls.Add(this.TxtCustomerName);
            this.groupBox1.Controls.Add(this.TxtCustomerCode);
            this.groupBox1.Controls.Add(this.LblEnquiryNo);
            this.groupBox1.Controls.Add(this.BtnExport);
            this.groupBox1.Controls.Add(this.BtnPrint);
            this.groupBox1.Controls.Add(this.BtnProcess);
            this.groupBox1.Controls.Add(this.TxtPreparedBy);
            this.groupBox1.Controls.Add(this.LblStatus);
            this.groupBox1.Controls.Add(this.LblPreparedBy);
            this.groupBox1.Controls.Add(this.LblCustomerCode);
            this.groupBox1.Controls.Add(this.TxtQuotationNo);
            this.groupBox1.Controls.Add(this.dateTimePicker2);
            this.groupBox1.Controls.Add(this.dateTimePicker1);
            this.groupBox1.Controls.Add(this.LblToDate);
            this.groupBox1.Controls.Add(this.LblFromDate);
            this.groupBox1.Controls.Add(this.CmbEnquiryType);
            this.groupBox1.Controls.Add(this.LblEnquiryType);
            this.groupBox1.Location = new System.Drawing.Point(1, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1043, 136);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(-1, 107);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(98, 13);
            this.label1.TabIndex = 6825;
            this.label1.Text = "Bussiness Vertical :";
            // 
            // TxtStatus
            // 
            this.TxtStatus.BackColor = System.Drawing.Color.White;
            this.TxtStatus.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtStatus.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtStatus.Location = new System.Drawing.Point(511, 77);
            this.TxtStatus.Name = "TxtStatus";
            this.TxtStatus.ReadOnly = true;
            this.TxtStatus.Size = new System.Drawing.Size(204, 21);
            this.TxtStatus.TabIndex = 6824;
            this.TxtStatus.DoubleClick += new System.EventHandler(this.TxtStatus_DoubleClick);
            this.TxtStatus.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtStatus_KeyDown);
            this.TxtStatus.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtStatus_KeyPress);
            // 
            // TxtBusinessvertical
            // 
            this.TxtBusinessvertical.Location = new System.Drawing.Point(101, 104);
            this.TxtBusinessvertical.Name = "TxtBusinessvertical";
            this.TxtBusinessvertical.Size = new System.Drawing.Size(204, 20);
            this.TxtBusinessvertical.TabIndex = 6823;
            this.TxtBusinessvertical.DoubleClick += new System.EventHandler(this.TxtBusinessvertical_DoubleClick);
            this.TxtBusinessvertical.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtBusinessvertical_KeyDown);
            this.TxtBusinessvertical.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBusinessvertical_KeyPress);
            // 
            // LblType
            // 
            this.LblType.AutoSize = true;
            this.LblType.Location = new System.Drawing.Point(58, 21);
            this.LblType.Name = "LblType";
            this.LblType.Size = new System.Drawing.Size(37, 13);
            this.LblType.TabIndex = 435;
            this.LblType.Text = "Type :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.SystemColors.Control;
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.Black;
            this.BtnCancel.Location = new System.Drawing.Point(856, 74);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(80, 25);
            this.BtnCancel.TabIndex = 428;
            this.BtnCancel.Text = "&Refresh";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // CmbType
            // 
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "Summary Report",
            "Detailed Report"});
            this.CmbType.Location = new System.Drawing.Point(101, 16);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(204, 21);
            this.CmbType.TabIndex = 434;
            // 
            // TxtCustomerName
            // 
            this.TxtCustomerName.BackColor = System.Drawing.Color.White;
            this.TxtCustomerName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerName.Location = new System.Drawing.Point(189, 77);
            this.TxtCustomerName.Name = "TxtCustomerName";
            this.TxtCustomerName.ReadOnly = true;
            this.TxtCustomerName.Size = new System.Drawing.Size(204, 21);
            this.TxtCustomerName.TabIndex = 433;
            // 
            // TxtCustomerCode
            // 
            this.TxtCustomerCode.BackColor = System.Drawing.Color.White;
            this.TxtCustomerCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCustomerCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCustomerCode.Location = new System.Drawing.Point(101, 77);
            this.TxtCustomerCode.Name = "TxtCustomerCode";
            this.TxtCustomerCode.ReadOnly = true;
            this.TxtCustomerCode.Size = new System.Drawing.Size(89, 21);
            this.TxtCustomerCode.TabIndex = 432;
            this.TxtCustomerCode.Tag = "";
            this.TxtCustomerCode.DoubleClick += new System.EventHandler(this.TxtCustomerCode_DoubleClick);
            this.TxtCustomerCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtCustomerCode_KeyDown);
            this.TxtCustomerCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtCustomerCode_KeyPress);
            // 
            // LblEnquiryNo
            // 
            this.LblEnquiryNo.AutoSize = true;
            this.LblEnquiryNo.Location = new System.Drawing.Point(19, 51);
            this.LblEnquiryNo.Name = "LblEnquiryNo";
            this.LblEnquiryNo.Size = new System.Drawing.Size(76, 13);
            this.LblEnquiryNo.TabIndex = 431;
            this.LblEnquiryNo.Text = "Quotation No :";
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.SystemColors.Control;
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.Black;
            this.BtnExport.Location = new System.Drawing.Point(945, 74);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(80, 25);
            this.BtnExport.TabIndex = 430;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.SystemColors.Control;
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.ForeColor = System.Drawing.Color.Black;
            this.BtnPrint.Location = new System.Drawing.Point(945, 43);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(80, 25);
            this.BtnPrint.TabIndex = 429;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.SystemColors.Control;
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.Black;
            this.BtnProcess.Location = new System.Drawing.Point(856, 42);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(80, 25);
            this.BtnProcess.TabIndex = 427;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TxtPreparedBy
            // 
            this.TxtPreparedBy.BackColor = System.Drawing.Color.White;
            this.TxtPreparedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPreparedBy.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPreparedBy.Location = new System.Drawing.Point(511, 47);
            this.TxtPreparedBy.Name = "TxtPreparedBy";
            this.TxtPreparedBy.ReadOnly = true;
            this.TxtPreparedBy.Size = new System.Drawing.Size(204, 21);
            this.TxtPreparedBy.TabIndex = 408;
            this.TxtPreparedBy.DoubleClick += new System.EventHandler(this.TxtPreparedBy_DoubleClick);
            this.TxtPreparedBy.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtPreparedBy_KeyDown);
            this.TxtPreparedBy.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPreparedBy_KeyPress);
            // 
            // LblStatus
            // 
            this.LblStatus.AutoSize = true;
            this.LblStatus.Location = new System.Drawing.Point(462, 81);
            this.LblStatus.Name = "LblStatus";
            this.LblStatus.Size = new System.Drawing.Size(43, 13);
            this.LblStatus.TabIndex = 407;
            this.LblStatus.Text = "Status :";
            // 
            // LblPreparedBy
            // 
            this.LblPreparedBy.AutoSize = true;
            this.LblPreparedBy.Location = new System.Drawing.Point(434, 51);
            this.LblPreparedBy.Name = "LblPreparedBy";
            this.LblPreparedBy.Size = new System.Drawing.Size(71, 13);
            this.LblPreparedBy.TabIndex = 406;
            this.LblPreparedBy.Text = "Prepared By :";
            // 
            // LblCustomerCode
            // 
            this.LblCustomerCode.AutoSize = true;
            this.LblCustomerCode.Location = new System.Drawing.Point(10, 81);
            this.LblCustomerCode.Name = "LblCustomerCode";
            this.LblCustomerCode.Size = new System.Drawing.Size(85, 13);
            this.LblCustomerCode.TabIndex = 405;
            this.LblCustomerCode.Text = "Customer Code :";
            // 
            // TxtQuotationNo
            // 
            this.TxtQuotationNo.BackColor = System.Drawing.Color.White;
            this.TxtQuotationNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtQuotationNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtQuotationNo.Location = new System.Drawing.Point(101, 48);
            this.TxtQuotationNo.Name = "TxtQuotationNo";
            this.TxtQuotationNo.ReadOnly = true;
            this.TxtQuotationNo.Size = new System.Drawing.Size(292, 21);
            this.TxtQuotationNo.TabIndex = 403;
            this.TxtQuotationNo.Tag = "";
            this.TxtQuotationNo.DoubleClick += new System.EventHandler(this.TxtEnquiryNo_DoubleClick);
            this.TxtQuotationNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEnquiryNo_KeyDown);
            this.TxtQuotationNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEnquiryNo_KeyPress);
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.dateTimePicker2.Location = new System.Drawing.Point(930, 15);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(108, 20);
            this.dateTimePicker2.TabIndex = 402;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.dateTimePicker1.Location = new System.Drawing.Point(732, 17);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(121, 20);
            this.dateTimePicker1.TabIndex = 401;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            // 
            // LblToDate
            // 
            this.LblToDate.AutoSize = true;
            this.LblToDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblToDate.Location = new System.Drawing.Point(868, 17);
            this.LblToDate.Name = "LblToDate";
            this.LblToDate.Size = new System.Drawing.Size(56, 15);
            this.LblToDate.TabIndex = 400;
            this.LblToDate.Text = "To Date :";
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromDate.Location = new System.Drawing.Point(655, 19);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(71, 15);
            this.LblFromDate.TabIndex = 399;
            this.LblFromDate.Text = "From Date :";
            // 
            // CmbEnquiryType
            // 
            this.CmbEnquiryType.FormattingEnabled = true;
            this.CmbEnquiryType.Items.AddRange(new object[] {
            "Manufacturing",
            "Labour"});
            this.CmbEnquiryType.Location = new System.Drawing.Point(511, 19);
            this.CmbEnquiryType.Name = "CmbEnquiryType";
            this.CmbEnquiryType.Size = new System.Drawing.Size(143, 21);
            this.CmbEnquiryType.TabIndex = 396;
            // 
            // LblEnquiryType
            // 
            this.LblEnquiryType.AutoSize = true;
            this.LblEnquiryType.Location = new System.Drawing.Point(430, 22);
            this.LblEnquiryType.Name = "LblEnquiryType";
            this.LblEnquiryType.Size = new System.Drawing.Size(75, 13);
            this.LblEnquiryType.TabIndex = 395;
            this.LblEnquiryType.Text = "Enquiry Type :";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.GrdEnquiry);
            this.groupBox2.Location = new System.Drawing.Point(1, 145);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1043, 471);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            // 
            // GrdEnquiry
            // 
            this.GrdEnquiry.BackColor = System.Drawing.Color.White;
            this.GrdEnquiry.BackColorAlternate = System.Drawing.Color.White;
            this.GrdEnquiry.BackColorBkg = System.Drawing.Color.Ivory;
            this.GrdEnquiry.BackColorFixed = System.Drawing.Color.LightSkyBlue;
            this.GrdEnquiry.BackColorSel = System.Drawing.Color.Wheat;
            this.GrdEnquiry.ColumnInfo = "10,1,0,0,0,100,Columns:1{AllowDragging:False;}\t";
            this.GrdEnquiry.ExplorerBar = C1.Win.C1FlexGrid.Classic.ExplorerBarSettings.flexExSortShow;
            this.GrdEnquiry.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F);
            this.GrdEnquiry.ForeColor = System.Drawing.Color.Black;
            this.GrdEnquiry.ForeColorFixed = System.Drawing.Color.Black;
            this.GrdEnquiry.ForeColorSel = System.Drawing.Color.DarkSlateBlue;
            this.GrdEnquiry.GridColor = System.Drawing.Color.Wheat;
            this.GrdEnquiry.GridColorFixed = System.Drawing.Color.Black;
            this.GrdEnquiry.Location = new System.Drawing.Point(6, 19);
            this.GrdEnquiry.Name = "GrdEnquiry";
            this.GrdEnquiry.NodeClosedPicture = null;
            this.GrdEnquiry.NodeOpenPicture = null;
            this.GrdEnquiry.OutlineCol = -1;
            this.GrdEnquiry.Size = new System.Drawing.Size(1030, 459);
            this.GrdEnquiry.StyleInfo = resources.GetString("GrdEnquiry.StyleInfo");
            this.GrdEnquiry.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.GrdEnquiry.TabIndex = 429;
            this.GrdEnquiry.TreeColor = System.Drawing.Color.DarkGray;
            // 
            // FrmQuotationReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1049, 634);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmQuotationReport";
            this.Text = "Quotation Summary";
            this.Load += new System.EventHandler(this.FrmQuotationReport_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdEnquiry)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.ComboBox CmbEnquiryType;
        private System.Windows.Forms.Label LblEnquiryType;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.Label LblToDate;
        private System.Windows.Forms.Label LblFromDate;
        private System.Windows.Forms.TextBox TxtQuotationNo;
        private System.Windows.Forms.TextBox TxtPreparedBy;
        private System.Windows.Forms.Label LblStatus;
        private System.Windows.Forms.Label LblPreparedBy;
        private System.Windows.Forms.Label LblCustomerCode;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.GroupBox groupBox2;
        private C1.Win.C1FlexGrid.Classic.C1FlexGridClassic GrdEnquiry;
        private System.Windows.Forms.Label LblType;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.TextBox TxtCustomerName;
        private System.Windows.Forms.TextBox TxtCustomerCode;
        private System.Windows.Forms.Label LblEnquiryNo;
        private System.Windows.Forms.TextBox TxtBusinessvertical;
        private System.Windows.Forms.TextBox TxtStatus;
        private System.Windows.Forms.Label label1;

    }
}