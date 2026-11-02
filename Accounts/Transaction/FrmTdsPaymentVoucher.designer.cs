namespace SWOT_MFG
{
    partial class FrmTdsPaymentVoucher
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmTdsPaymentVoucher));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TbCtrlTDSPaymentVoucher = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbTDSType = new System.Windows.Forms.ComboBox();
            this.TxtAccYear = new System.Windows.Forms.TextBox();
            this.LblTotalInWords = new System.Windows.Forms.Label();
            this.TxtTotalInWords = new System.Windows.Forms.TextBox();
            this.LblInterest = new System.Windows.Forms.Label();
            this.LblDate = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtToDate = new System.Windows.Forms.TextBox();
            this.TxtFromDate = new System.Windows.Forms.TextBox();
            this.LblToDate = new System.Windows.Forms.Label();
            this.LblFromDate = new System.Windows.Forms.Label();
            this.LblTDSType = new System.Windows.Forms.Label();
            this.LblPenalty = new System.Windows.Forms.Label();
            this.TxtPenalty = new System.Windows.Forms.TextBox();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.TxtTotal = new System.Windows.Forms.TextBox();
            this.TxtEducationCess = new System.Windows.Forms.TextBox();
            this.TxtServiceCharge = new System.Windows.Forms.TextBox();
            this.TxtIncomeTax = new System.Windows.Forms.TextBox();
            this.TxtCode = new System.Windows.Forms.TextBox();
            this.LblTotal = new System.Windows.Forms.Label();
            this.LblServiceCharge = new System.Windows.Forms.Label();
            this.LblEducationCess = new System.Windows.Forms.Label();
            this.LblIncomeTax = new System.Windows.Forms.Label();
            this.LblCode = new System.Windows.Forms.Label();
            this.TxtVoucherDate = new System.Windows.Forms.TextBox();
            this.LblVoucherDate = new System.Windows.Forms.Label();
            this.TxtVoucherNo = new System.Windows.Forms.TextBox();
            this.LblInvocieNo = new System.Windows.Forms.Label();
            this.TxtInterest = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.GrdTDSPaymentVoucher = new SWOT_MFG.DataGridViewEx();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn4 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn5 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.LblSHelp = new System.Windows.Forms.Label();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TxtSVoucherDate = new System.Windows.Forms.TextBox();
            this.LblSVoucherDate = new System.Windows.Forms.Label();
            this.TxtSVoucherNo = new System.Windows.Forms.TextBox();
            this.LblSInvoiceNo = new System.Windows.Forms.Label();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.VoucherNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.VoucherDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TDSType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.FromDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ToDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbCtrlTDSPaymentVoucher.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTDSPaymentVoucher)).BeginInit();
            this.SuspendLayout();
            // 
            // TbCtrlTDSPaymentVoucher
            // 
            this.TbCtrlTDSPaymentVoucher.Controls.Add(this.Add);
            this.TbCtrlTDSPaymentVoucher.Controls.Add(this.Edit);
            this.TbCtrlTDSPaymentVoucher.Location = new System.Drawing.Point(-2, -1);
            this.TbCtrlTDSPaymentVoucher.Name = "TbCtrlTDSPaymentVoucher";
            this.TbCtrlTDSPaymentVoucher.SelectedIndex = 0;
            this.TbCtrlTDSPaymentVoucher.Size = new System.Drawing.Size(775, 324);
            this.TbCtrlTDSPaymentVoucher.TabIndex = 0;
            this.TbCtrlTDSPaymentVoucher.SelectedIndexChanged += new System.EventHandler(this.TpTDSPaymentVoucher_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.CmbTDSType);
            this.Add.Controls.Add(this.TxtAccYear);
            this.Add.Controls.Add(this.LblTotalInWords);
            this.Add.Controls.Add(this.TxtTotalInWords);
            this.Add.Controls.Add(this.LblInterest);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.LblS3);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.DTP2);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.TxtToDate);
            this.Add.Controls.Add(this.TxtFromDate);
            this.Add.Controls.Add(this.LblToDate);
            this.Add.Controls.Add(this.LblFromDate);
            this.Add.Controls.Add(this.LblTDSType);
            this.Add.Controls.Add(this.LblPenalty);
            this.Add.Controls.Add(this.TxtPenalty);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.TxtTotal);
            this.Add.Controls.Add(this.TxtEducationCess);
            this.Add.Controls.Add(this.TxtServiceCharge);
            this.Add.Controls.Add(this.TxtIncomeTax);
            this.Add.Controls.Add(this.TxtCode);
            this.Add.Controls.Add(this.LblTotal);
            this.Add.Controls.Add(this.LblServiceCharge);
            this.Add.Controls.Add(this.LblEducationCess);
            this.Add.Controls.Add(this.LblIncomeTax);
            this.Add.Controls.Add(this.LblCode);
            this.Add.Controls.Add(this.TxtVoucherDate);
            this.Add.Controls.Add(this.LblVoucherDate);
            this.Add.Controls.Add(this.TxtVoucherNo);
            this.Add.Controls.Add(this.LblInvocieNo);
            this.Add.Controls.Add(this.TxtInterest);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(767, 293);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(318, 82);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(15, 18);
            this.label1.TabIndex = 125;
            this.label1.Text = "*";
            // 
            // CmbTDSType
            // 
            this.CmbTDSType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbTDSType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbTDSType.FormattingEnabled = true;
            this.CmbTDSType.Items.AddRange(new object[] {
            "TDS PAYABLE ON RENT",
            "TDS PAYABLE ON PROFESSIONAL",
            "TDS PAYABLE ON SUBCONTRACTOR"});
            this.CmbTDSType.Location = new System.Drawing.Point(146, 76);
            this.CmbTDSType.Name = "CmbTDSType";
            this.CmbTDSType.Size = new System.Drawing.Size(166, 26);
            this.CmbTDSType.TabIndex = 7;
            this.CmbTDSType.Tag = "S TDS Type";
            this.CmbTDSType.SelectedIndexChanged += new System.EventHandler(this.CmbTDSType_SelectedIndexChanged);
            this.CmbTDSType.KeyDown += new System.Windows.Forms.KeyEventHandler(this.CmbTDSType_KeyDown);
            this.CmbTDSType.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.CmbTDSType_KeyPress);
            // 
            // TxtAccYear
            // 
            this.TxtAccYear.BackColor = System.Drawing.Color.White;
            this.TxtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccYear.Location = new System.Drawing.Point(196, 17);
            this.TxtAccYear.Name = "TxtAccYear";
            this.TxtAccYear.ReadOnly = true;
            this.TxtAccYear.Size = new System.Drawing.Size(75, 26);
            this.TxtAccYear.TabIndex = 1;
            this.TxtAccYear.Tag = "S Account Year";
            // 
            // LblTotalInWords
            // 
            this.LblTotalInWords.AutoSize = true;
            this.LblTotalInWords.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTotalInWords.Location = new System.Drawing.Point(30, 209);
            this.LblTotalInWords.Name = "LblTotalInWords";
            this.LblTotalInWords.Size = new System.Drawing.Size(105, 18);
            this.LblTotalInWords.TabIndex = 122;
            this.LblTotalInWords.Text = "Total In Words : ";
            // 
            // TxtTotalInWords
            // 
            this.TxtTotalInWords.BackColor = System.Drawing.Color.White;
            this.TxtTotalInWords.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotalInWords.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotalInWords.Location = new System.Drawing.Point(146, 205);
            this.TxtTotalInWords.Name = "TxtTotalInWords";
            this.TxtTotalInWords.ReadOnly = true;
            this.TxtTotalInWords.Size = new System.Drawing.Size(547, 26);
            this.TxtTotalInWords.TabIndex = 15;
            this.TxtTotalInWords.Tag = "S Total Amount In Words";
            // 
            // LblInterest
            // 
            this.LblInterest.AutoSize = true;
            this.LblInterest.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInterest.Location = new System.Drawing.Point(550, 144);
            this.LblInterest.Name = "LblInterest";
            this.LblInterest.Size = new System.Drawing.Size(67, 18);
            this.LblInterest.TabIndex = 120;
            this.LblInterest.Text = "Interest : ";
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(267, 51);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(98, 18);
            this.LblDate.TabIndex = 119;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(725, 51);
            this.LblS3.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 118;
            this.LblS3.Text = "*";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(250, 51);
            this.LblS2.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 117;
            this.LblS2.Text = "*";
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(702, 47);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(20, 26);
            this.DTP2.TabIndex = 6;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(226, 47);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 26);
            this.DTP1.TabIndex = 4;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtToDate
            // 
            this.TxtToDate.BackColor = System.Drawing.Color.White;
            this.TxtToDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDate.Location = new System.Drawing.Point(622, 47);
            this.TxtToDate.Name = "TxtToDate";
            this.TxtToDate.ReadOnly = true;
            this.TxtToDate.Size = new System.Drawing.Size(100, 26);
            this.TxtToDate.TabIndex = 5;
            this.TxtToDate.Tag = "D To Date";
            this.TxtToDate.Enter += new System.EventHandler(this.TxtToDate_Enter);
            this.TxtToDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDate_KeyPress);
            this.TxtToDate.Leave += new System.EventHandler(this.TxtToDate_Leave);
            // 
            // TxtFromDate
            // 
            this.TxtFromDate.BackColor = System.Drawing.Color.White;
            this.TxtFromDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDate.Location = new System.Drawing.Point(146, 47);
            this.TxtFromDate.Name = "TxtFromDate";
            this.TxtFromDate.ReadOnly = true;
            this.TxtFromDate.Size = new System.Drawing.Size(100, 26);
            this.TxtFromDate.TabIndex = 3;
            this.TxtFromDate.Tag = "D From Date";
            this.TxtFromDate.Enter += new System.EventHandler(this.TxtFromDate_Enter);
            this.TxtFromDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDate_KeyPress);
            this.TxtFromDate.Leave += new System.EventHandler(this.TxtFromDate_Leave);
            // 
            // LblToDate
            // 
            this.LblToDate.AutoSize = true;
            this.LblToDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblToDate.Location = new System.Drawing.Point(552, 52);
            this.LblToDate.Name = "LblToDate";
            this.LblToDate.Size = new System.Drawing.Size(61, 18);
            this.LblToDate.TabIndex = 112;
            this.LblToDate.Text = "To Date :";
            // 
            // LblFromDate
            // 
            this.LblFromDate.AutoSize = true;
            this.LblFromDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFromDate.Location = new System.Drawing.Point(60, 51);
            this.LblFromDate.Name = "LblFromDate";
            this.LblFromDate.Size = new System.Drawing.Size(79, 18);
            this.LblFromDate.TabIndex = 111;
            this.LblFromDate.Text = "From Date :";
            // 
            // LblTDSType
            // 
            this.LblTDSType.AutoSize = true;
            this.LblTDSType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTDSType.Location = new System.Drawing.Point(65, 81);
            this.LblTDSType.Name = "LblTDSType";
            this.LblTDSType.Size = new System.Drawing.Size(70, 18);
            this.LblTDSType.TabIndex = 109;
            this.LblTDSType.Text = "TDS Type :";
            // 
            // LblPenalty
            // 
            this.LblPenalty.AutoSize = true;
            this.LblPenalty.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPenalty.Location = new System.Drawing.Point(553, 177);
            this.LblPenalty.Name = "LblPenalty";
            this.LblPenalty.Size = new System.Drawing.Size(62, 18);
            this.LblPenalty.TabIndex = 105;
            this.LblPenalty.Text = "Penalty :";
            // 
            // TxtPenalty
            // 
            this.TxtPenalty.BackColor = System.Drawing.Color.White;
            this.TxtPenalty.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPenalty.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPenalty.Location = new System.Drawing.Point(622, 172);
            this.TxtPenalty.MaxLength = 15;
            this.TxtPenalty.Name = "TxtPenalty";
            this.TxtPenalty.Size = new System.Drawing.Size(71, 26);
            this.TxtPenalty.TabIndex = 13;
            this.TxtPenalty.Tag = "";
            this.TxtPenalty.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtPenalty.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtPenalty_KeyPress);
            this.TxtPenalty.Validated += new System.EventHandler(this.TxtPenalty_Validated);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(553, 252);
            this.LblMandatory.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(125, 18);
            this.LblMandatory.TabIndex = 73;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(391, 244);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(101, 34);
            this.BtnCancel.TabIndex = 17;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(289, 244);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(4);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(101, 34);
            this.BtnSubmit.TabIndex = 16;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // TxtTotal
            // 
            this.TxtTotal.BackColor = System.Drawing.Color.White;
            this.TxtTotal.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotal.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotal.Location = new System.Drawing.Point(146, 172);
            this.TxtTotal.Name = "TxtTotal";
            this.TxtTotal.ReadOnly = true;
            this.TxtTotal.Size = new System.Drawing.Size(100, 26);
            this.TxtTotal.TabIndex = 14;
            this.TxtTotal.Tag = "S Total";
            this.TxtTotal.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtTotal.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTotal_KeyPress);
            this.TxtTotal.Validated += new System.EventHandler(this.TxtTotal_Validated);
            // 
            // TxtEducationCess
            // 
            this.TxtEducationCess.BackColor = System.Drawing.Color.White;
            this.TxtEducationCess.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEducationCess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEducationCess.Location = new System.Drawing.Point(622, 109);
            this.TxtEducationCess.MaxLength = 15;
            this.TxtEducationCess.Name = "TxtEducationCess";
            this.TxtEducationCess.Size = new System.Drawing.Size(71, 26);
            this.TxtEducationCess.TabIndex = 11;
            this.TxtEducationCess.Tag = "";
            this.TxtEducationCess.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtEducationCess.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEducationCess_KeyPress);
            this.TxtEducationCess.Validated += new System.EventHandler(this.TxtEducationCess_Validated);
            // 
            // TxtServiceCharge
            // 
            this.TxtServiceCharge.BackColor = System.Drawing.Color.White;
            this.TxtServiceCharge.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtServiceCharge.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtServiceCharge.Location = new System.Drawing.Point(622, 79);
            this.TxtServiceCharge.MaxLength = 15;
            this.TxtServiceCharge.Name = "TxtServiceCharge";
            this.TxtServiceCharge.Size = new System.Drawing.Size(71, 26);
            this.TxtServiceCharge.TabIndex = 10;
            this.TxtServiceCharge.Tag = "";
            this.TxtServiceCharge.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtServiceCharge.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtServiceCharge_KeyPress);
            this.TxtServiceCharge.Validated += new System.EventHandler(this.TxtServiceCharge_Validated);
            // 
            // TxtIncomeTax
            // 
            this.TxtIncomeTax.BackColor = System.Drawing.Color.White;
            this.TxtIncomeTax.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtIncomeTax.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtIncomeTax.Location = new System.Drawing.Point(146, 141);
            this.TxtIncomeTax.MaxLength = 15;
            this.TxtIncomeTax.Name = "TxtIncomeTax";
            this.TxtIncomeTax.ReadOnly = true;
            this.TxtIncomeTax.Size = new System.Drawing.Size(100, 26);
            this.TxtIncomeTax.TabIndex = 9;
            this.TxtIncomeTax.Tag = "";
            this.TxtIncomeTax.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtIncomeTax.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtIncomeTax_KeyPress);
            this.TxtIncomeTax.Validated += new System.EventHandler(this.TxtIncomeTax_Validated);
            // 
            // TxtCode
            // 
            this.TxtCode.BackColor = System.Drawing.Color.White;
            this.TxtCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCode.Location = new System.Drawing.Point(146, 109);
            this.TxtCode.Name = "TxtCode";
            this.TxtCode.ReadOnly = true;
            this.TxtCode.Size = new System.Drawing.Size(100, 26);
            this.TxtCode.TabIndex = 8;
            this.TxtCode.Tag = "S  Code";
            // 
            // LblTotal
            // 
            this.LblTotal.AutoSize = true;
            this.LblTotal.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTotal.Location = new System.Drawing.Point(94, 177);
            this.LblTotal.Name = "LblTotal";
            this.LblTotal.Size = new System.Drawing.Size(45, 18);
            this.LblTotal.TabIndex = 13;
            this.LblTotal.Text = "Total :";
            // 
            // LblServiceCharge
            // 
            this.LblServiceCharge.AutoSize = true;
            this.LblServiceCharge.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblServiceCharge.Location = new System.Drawing.Point(499, 82);
            this.LblServiceCharge.Name = "LblServiceCharge";
            this.LblServiceCharge.Size = new System.Drawing.Size(109, 18);
            this.LblServiceCharge.TabIndex = 12;
            this.LblServiceCharge.Text = "Service Charge : ";
            // 
            // LblEducationCess
            // 
            this.LblEducationCess.AutoSize = true;
            this.LblEducationCess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEducationCess.Location = new System.Drawing.Point(505, 112);
            this.LblEducationCess.Name = "LblEducationCess";
            this.LblEducationCess.Size = new System.Drawing.Size(106, 18);
            this.LblEducationCess.TabIndex = 11;
            this.LblEducationCess.Text = "Education Cess :";
            // 
            // LblIncomeTax
            // 
            this.LblIncomeTax.AutoSize = true;
            this.LblIncomeTax.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblIncomeTax.Location = new System.Drawing.Point(51, 144);
            this.LblIncomeTax.Name = "LblIncomeTax";
            this.LblIncomeTax.Size = new System.Drawing.Size(84, 18);
            this.LblIncomeTax.TabIndex = 9;
            this.LblIncomeTax.Text = "Income Tax :";
            // 
            // LblCode
            // 
            this.LblCode.AutoSize = true;
            this.LblCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCode.Location = new System.Drawing.Point(89, 112);
            this.LblCode.Name = "LblCode";
            this.LblCode.Size = new System.Drawing.Size(50, 18);
            this.LblCode.TabIndex = 8;
            this.LblCode.Text = " Code :";
            // 
            // TxtVoucherDate
            // 
            this.TxtVoucherDate.BackColor = System.Drawing.Color.White;
            this.TxtVoucherDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVoucherDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVoucherDate.Location = new System.Drawing.Point(622, 17);
            this.TxtVoucherDate.Name = "TxtVoucherDate";
            this.TxtVoucherDate.ReadOnly = true;
            this.TxtVoucherDate.Size = new System.Drawing.Size(100, 26);
            this.TxtVoucherDate.TabIndex = 2;
            this.TxtVoucherDate.Tag = "D Voucher Date";
            // 
            // LblVoucherDate
            // 
            this.LblVoucherDate.AutoSize = true;
            this.LblVoucherDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblVoucherDate.Location = new System.Drawing.Point(515, 20);
            this.LblVoucherDate.Name = "LblVoucherDate";
            this.LblVoucherDate.Size = new System.Drawing.Size(98, 18);
            this.LblVoucherDate.TabIndex = 6;
            this.LblVoucherDate.Text = "Voucher Date :";
            // 
            // TxtVoucherNo
            // 
            this.TxtVoucherNo.BackColor = System.Drawing.Color.White;
            this.TxtVoucherNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVoucherNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVoucherNo.Location = new System.Drawing.Point(146, 17);
            this.TxtVoucherNo.Name = "TxtVoucherNo";
            this.TxtVoucherNo.ReadOnly = true;
            this.TxtVoucherNo.Size = new System.Drawing.Size(51, 26);
            this.TxtVoucherNo.TabIndex = 0;
            this.TxtVoucherNo.Tag = "S Voucher No";
            // 
            // LblInvocieNo
            // 
            this.LblInvocieNo.AutoSize = true;
            this.LblInvocieNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInvocieNo.Location = new System.Drawing.Point(48, 20);
            this.LblInvocieNo.Name = "LblInvocieNo";
            this.LblInvocieNo.Size = new System.Drawing.Size(90, 18);
            this.LblInvocieNo.TabIndex = 4;
            this.LblInvocieNo.Text = " Voucher No :";
            // 
            // TxtInterest
            // 
            this.TxtInterest.BackColor = System.Drawing.Color.White;
            this.TxtInterest.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInterest.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInterest.Location = new System.Drawing.Point(622, 141);
            this.TxtInterest.MaxLength = 15;
            this.TxtInterest.Name = "TxtInterest";
            this.TxtInterest.Size = new System.Drawing.Size(71, 26);
            this.TxtInterest.TabIndex = 12;
            this.TxtInterest.Tag = "";
            this.TxtInterest.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtInterest.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInterest_KeyPress);
            this.TxtInterest.Validated += new System.EventHandler(this.TxtInterest_Validated);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblS4);
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.DTP5);
            this.Edit.Controls.Add(this.DTP4);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.TxtFrom);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.GrdTDSPaymentVoucher);
            this.Edit.Controls.Add(this.LblSHelp);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.TxtSVoucherDate);
            this.Edit.Controls.Add(this.LblSVoucherDate);
            this.Edit.Controls.Add(this.TxtSVoucherNo);
            this.Edit.Controls.Add(this.LblSInvoiceNo);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(767, 293);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(258, 50);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 69;
            this.LblS4.Text = "*";
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(235, 15);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(98, 18);
            this.LblSDate.TabIndex = 68;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(585, 11);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(20, 26);
            this.DTP5.TabIndex = 67;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            this.DTP5.Validated += new System.EventHandler(this.DTP5_Validated);
            // 
            // DTP4
            // 
            this.DTP4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP4.Location = new System.Drawing.Point(210, 11);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(20, 26);
            this.DTP4.TabIndex = 66;
            this.DTP4.ValueChanged += new System.EventHandler(this.DTP4_ValueChanged);
            this.DTP4.Validated += new System.EventHandler(this.DTP4_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(505, 11);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(100, 26);
            this.TxtTo.TabIndex = 65;
            this.TxtTo.Tag = "";
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(130, 11);
            this.TxtFrom.MaxLength = 100;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(100, 26);
            this.TxtFrom.TabIndex = 64;
            this.TxtFrom.Tag = "";
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(436, 15);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(61, 18);
            this.LblTo.TabIndex = 63;
            this.LblTo.Text = "To Date :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFrom.Location = new System.Drawing.Point(44, 15);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(79, 18);
            this.LblFrom.TabIndex = 62;
            this.LblFrom.Text = "From Date :";
            // 
            // GrdTDSPaymentVoucher
            // 
            this.GrdTDSPaymentVoucher.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdTDSPaymentVoucher.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdTDSPaymentVoucher.ColumnHeadersHeight = 40;
            this.GrdTDSPaymentVoucher.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdTDSPaymentVoucher.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.dataGridViewTextBoxColumn2,
            this.dataGridViewTextBoxColumn3,
            this.dataGridViewTextBoxColumn4,
            this.dataGridViewTextBoxColumn5,
            this.dataGridViewImageColumn1,
            this.dataGridViewImageColumn2});
            this.GrdTDSPaymentVoucher.GridColor = System.Drawing.Color.Black;
            this.GrdTDSPaymentVoucher.Location = new System.Drawing.Point(4, 96);
            this.GrdTDSPaymentVoucher.Name = "GrdTDSPaymentVoucher";
            this.GrdTDSPaymentVoucher.RowHeadersWidth = 70;
            this.GrdTDSPaymentVoucher.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdTDSPaymentVoucher.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdTDSPaymentVoucher.Size = new System.Drawing.Size(756, 188);
            this.GrdTDSPaymentVoucher.TabIndex = 57;
            this.GrdTDSPaymentVoucher.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdTDSPaymentVoucher_CellContentClick);
            this.GrdTDSPaymentVoucher.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdTDSPaymentVoucher_RowsAdded);
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "Voucher No";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            this.dataGridViewTextBoxColumn1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn1.Width = 150;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Voucher Date";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            this.dataGridViewTextBoxColumn2.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn2.Width = 125;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "TDS Type";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            this.dataGridViewTextBoxColumn3.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn3.Visible = false;
            // 
            // dataGridViewTextBoxColumn4
            // 
            this.dataGridViewTextBoxColumn4.HeaderText = "From Date";
            this.dataGridViewTextBoxColumn4.Name = "dataGridViewTextBoxColumn4";
            this.dataGridViewTextBoxColumn4.ReadOnly = true;
            this.dataGridViewTextBoxColumn4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.dataGridViewTextBoxColumn4.Width = 200;
            // 
            // dataGridViewTextBoxColumn5
            // 
            this.dataGridViewTextBoxColumn5.HeaderText = "To Date";
            this.dataGridViewTextBoxColumn5.Name = "dataGridViewTextBoxColumn5";
            this.dataGridViewTextBoxColumn5.ReadOnly = true;
            this.dataGridViewTextBoxColumn5.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Width = 50;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Width = 50;
            // 
            // LblSHelp
            // 
            this.LblSHelp.AutoSize = true;
            this.LblSHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp.Location = new System.Drawing.Point(273, 50);
            this.LblSHelp.Name = "LblSHelp";
            this.LblSHelp.Size = new System.Drawing.Size(113, 18);
            this.LblSHelp.TabIndex = 56;
            this.LblSHelp.Text = "Press F1 For Help";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(631, 6);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(101, 34);
            this.BtnShowAll.TabIndex = 55;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // TxtSVoucherDate
            // 
            this.TxtSVoucherDate.BackColor = System.Drawing.Color.White;
            this.TxtSVoucherDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSVoucherDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSVoucherDate.Location = new System.Drawing.Point(505, 46);
            this.TxtSVoucherDate.Name = "TxtSVoucherDate";
            this.TxtSVoucherDate.ReadOnly = true;
            this.TxtSVoucherDate.Size = new System.Drawing.Size(125, 26);
            this.TxtSVoucherDate.TabIndex = 27;
            this.TxtSVoucherDate.Tag = "";
            // 
            // LblSVoucherDate
            // 
            this.LblSVoucherDate.AutoSize = true;
            this.LblSVoucherDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSVoucherDate.Location = new System.Drawing.Point(399, 50);
            this.LblSVoucherDate.Name = "LblSVoucherDate";
            this.LblSVoucherDate.Size = new System.Drawing.Size(98, 18);
            this.LblSVoucherDate.TabIndex = 23;
            this.LblSVoucherDate.Text = "Voucher Date :";
            // 
            // TxtSVoucherNo
            // 
            this.TxtSVoucherNo.BackColor = System.Drawing.Color.White;
            this.TxtSVoucherNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSVoucherNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSVoucherNo.Location = new System.Drawing.Point(130, 46);
            this.TxtSVoucherNo.Name = "TxtSVoucherNo";
            this.TxtSVoucherNo.ReadOnly = true;
            this.TxtSVoucherNo.Size = new System.Drawing.Size(125, 26);
            this.TxtSVoucherNo.TabIndex = 21;
            this.TxtSVoucherNo.TextChanged += new System.EventHandler(this.TxtSVoucherNo_TextChanged);
            this.TxtSVoucherNo.DoubleClick += new System.EventHandler(this.TxtSVoucherNo_DoubleClick);
            this.TxtSVoucherNo.Enter += new System.EventHandler(this.TxtSVoucherNo_Enter);
            this.TxtSVoucherNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSVoucherNo_KeyDown);
            this.TxtSVoucherNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSVoucherNo_KeyPress);
            this.TxtSVoucherNo.Leave += new System.EventHandler(this.TxtSVoucherNo_Leave);
            // 
            // LblSInvoiceNo
            // 
            this.LblSInvoiceNo.AutoSize = true;
            this.LblSInvoiceNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSInvoiceNo.Location = new System.Drawing.Point(36, 50);
            this.LblSInvoiceNo.Name = "LblSInvoiceNo";
            this.LblSInvoiceNo.Size = new System.Drawing.Size(87, 18);
            this.LblSInvoiceNo.TabIndex = 22;
            this.LblSInvoiceNo.Text = "Voucher No :";
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 50;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 50;
            // 
            // VoucherNo
            // 
            this.VoucherNo.HeaderText = "Voucher No";
            this.VoucherNo.Name = "VoucherNo";
            this.VoucherNo.ReadOnly = true;
            this.VoucherNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.VoucherNo.Width = 150;
            // 
            // VoucherDate
            // 
            this.VoucherDate.HeaderText = "Voucher Date";
            this.VoucherDate.Name = "VoucherDate";
            this.VoucherDate.ReadOnly = true;
            this.VoucherDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.VoucherDate.Width = 125;
            // 
            // TDSType
            // 
            this.TDSType.HeaderText = "TDS Type";
            this.TDSType.Name = "TDSType";
            this.TDSType.ReadOnly = true;
            this.TDSType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.TDSType.Visible = false;
            // 
            // FromDate
            // 
            this.FromDate.HeaderText = "From Date";
            this.FromDate.Name = "FromDate";
            this.FromDate.ReadOnly = true;
            this.FromDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.FromDate.Width = 200;
            // 
            // ToDate
            // 
            this.ToDate.HeaderText = "To Date";
            this.ToDate.Name = "ToDate";
            this.ToDate.ReadOnly = true;
            this.ToDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // FrmTdsPaymentVoucher
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(770, 320);
            this.Controls.Add(this.TbCtrlTDSPaymentVoucher);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmTdsPaymentVoucher";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "TDS Payment Voucher";
            this.Activated += new System.EventHandler(this.FrmTdsPaymentVoucher_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmTDSPaymentVoucher_FormClosing);
            this.Load += new System.EventHandler(this.FrmTDSPaymentVoucher_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmTDSPaymentVoucher_KeyPress);
            this.TbCtrlTDSPaymentVoucher.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdTDSPaymentVoucher)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TbCtrlTDSPaymentVoucher;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TextBox TxtVoucherDate;
        private System.Windows.Forms.Label LblVoucherDate;
        private System.Windows.Forms.TextBox TxtVoucherNo;
        private System.Windows.Forms.Label LblInvocieNo;
        private System.Windows.Forms.Label LblCode;
        private System.Windows.Forms.Label LblIncomeTax;
        private System.Windows.Forms.Label LblTotal;
        private System.Windows.Forms.Label LblServiceCharge;
        private System.Windows.Forms.Label LblEducationCess;
        private System.Windows.Forms.TextBox TxtServiceCharge;
        private System.Windows.Forms.TextBox TxtIncomeTax;
        private System.Windows.Forms.TextBox TxtCode;
        private System.Windows.Forms.TextBox TxtEducationCess;
        private System.Windows.Forms.TextBox TxtInterest;
        private System.Windows.Forms.TextBox TxtTotal;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.TextBox TxtSVoucherDate;
        private System.Windows.Forms.Label LblSVoucherDate;
        private System.Windows.Forms.TextBox TxtSVoucherNo;
        private System.Windows.Forms.Label LblSInvoiceNo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblSHelp;
        private DataGridViewEx GrdTDSPaymentVoucher;
        private System.Windows.Forms.Label LblPenalty;
        private System.Windows.Forms.TextBox TxtPenalty;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtToDate;
        private System.Windows.Forms.TextBox TxtFromDate;
        private System.Windows.Forms.Label LblToDate;
        private System.Windows.Forms.Label LblFromDate;
        private System.Windows.Forms.Label LblTDSType;
        private System.Windows.Forms.Label LblInterest;
        private System.Windows.Forms.Label LblTotalInWords;
        private System.Windows.Forms.TextBox TxtTotalInWords;
        private System.Windows.Forms.DataGridViewTextBoxColumn VoucherNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn VoucherDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn TDSType;
        private System.Windows.Forms.DataGridViewTextBoxColumn FromDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn ToDate;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn4;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn5;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.TextBox TxtAccYear;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbTDSType;
    }
}