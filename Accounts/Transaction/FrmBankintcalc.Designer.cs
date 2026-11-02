namespace SWOT_MFG
{
    partial class FrmBankintcalc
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmBankintcalc));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpLoanRequest = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.txtTotBalance = new System.Windows.Forms.TextBox();
            this.label8 = new System.Windows.Forms.Label();
            this.txtTotalUpBalance = new System.Windows.Forms.TextBox();
            this.label7 = new System.Windows.Forms.Label();
            this.txtintcalc = new System.Windows.Forms.TextBox();
            this.lblcal = new System.Windows.Forms.Label();
            this.BtnCalc = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.GrdBankint = new SWOT_MFG.DataGridViewEx();
            this.Column1 = new SWOT_MFG.CalendarColumn();
            this.Column2 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column3 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.label6 = new System.Windows.Forms.Label();
            this.label5 = new System.Windows.Forms.Label();
            this.label4 = new System.Windows.Forms.Label();
            this.dateTimePicker2 = new System.Windows.Forms.DateTimePicker();
            this.TxtToDt = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.TxtFromDt = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtInterest = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtBalance = new System.Windows.Forms.TextBox();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.LblLoanRequestNo = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.TxtAccName = new System.Windows.Forms.TextBox();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.TxtAccNo = new System.Windows.Forms.TextBox();
            this.LblLoanAmount = new System.Windows.Forms.Label();
            this.LblLoanRequestDate = new System.Windows.Forms.Label();
            this.TxtSINo = new System.Windows.Forms.TextBox();
            this.TxtSIDate = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP2 = new System.Windows.Forms.DateTimePicker();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblSLoanRequestNo = new System.Windows.Forms.Label();
            this.TxtSSno = new System.Windows.Forms.TextBox();
            this.GrdEditInt = new SWOT_MFG.DataGridViewEx();
            this.LoanRequestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LoanRequestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TpLoanRequest.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBankint)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditInt)).BeginInit();
            this.SuspendLayout();
            // 
            // TpLoanRequest
            // 
            this.TpLoanRequest.Controls.Add(this.Add);
            this.TpLoanRequest.Controls.Add(this.Edit);
            this.TpLoanRequest.Location = new System.Drawing.Point(-1, -1);
            this.TpLoanRequest.Name = "TpLoanRequest";
            this.TpLoanRequest.SelectedIndex = 0;
            this.TpLoanRequest.Size = new System.Drawing.Size(812, 590);
            this.TpLoanRequest.TabIndex = 25;
            this.TpLoanRequest.SelectedIndexChanged += new System.EventHandler(this.TpLoanRequest_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.txtTotBalance);
            this.Add.Controls.Add(this.label8);
            this.Add.Controls.Add(this.txtTotalUpBalance);
            this.Add.Controls.Add(this.label7);
            this.Add.Controls.Add(this.txtintcalc);
            this.Add.Controls.Add(this.lblcal);
            this.Add.Controls.Add(this.BtnCalc);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.GrdBankint);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.dateTimePicker2);
            this.Add.Controls.Add(this.TxtToDt);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.TxtFromDt);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.TxtInterest);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.TxtBalance);
            this.Add.Controls.Add(this.TxtAccountYear);
            this.Add.Controls.Add(this.LblLoanRequestNo);
            this.Add.Controls.Add(this.LblEmployeeName);
            this.Add.Controls.Add(this.TxtAccName);
            this.Add.Controls.Add(this.LblEmployeeCode);
            this.Add.Controls.Add(this.TxtAccNo);
            this.Add.Controls.Add(this.LblLoanAmount);
            this.Add.Controls.Add(this.LblLoanRequestDate);
            this.Add.Controls.Add(this.TxtSINo);
            this.Add.Controls.Add(this.TxtSIDate);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(804, 559);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // txtTotBalance
            // 
            this.txtTotBalance.BackColor = System.Drawing.SystemColors.Window;
            this.txtTotBalance.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtTotBalance.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtTotBalance.Location = new System.Drawing.Point(325, 437);
            this.txtTotBalance.MaxLength = 100;
            this.txtTotBalance.Name = "txtTotBalance";
            this.txtTotBalance.Size = new System.Drawing.Size(123, 26);
            this.txtTotBalance.TabIndex = 82;
            this.txtTotBalance.Tag = "";
            this.txtTotBalance.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Location = new System.Drawing.Point(126, 437);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(162, 18);
            this.label8.TabIndex = 81;
            this.label8.Text = "Total Balance  && Update :";
            this.label8.Visible = false;
            // 
            // txtTotalUpBalance
            // 
            this.txtTotalUpBalance.BackColor = System.Drawing.SystemColors.Window;
            this.txtTotalUpBalance.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtTotalUpBalance.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtTotalUpBalance.Location = new System.Drawing.Point(499, 435);
            this.txtTotalUpBalance.MaxLength = 100;
            this.txtTotalUpBalance.Name = "txtTotalUpBalance";
            this.txtTotalUpBalance.Size = new System.Drawing.Size(123, 26);
            this.txtTotalUpBalance.TabIndex = 80;
            this.txtTotalUpBalance.Tag = "";
            this.txtTotalUpBalance.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label7.Location = new System.Drawing.Point(670, 108);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(19, 18);
            this.label7.TabIndex = 79;
            this.label7.Text = "%";
            // 
            // txtintcalc
            // 
            this.txtintcalc.BackColor = System.Drawing.SystemColors.Window;
            this.txtintcalc.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtintcalc.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtintcalc.Location = new System.Drawing.Point(499, 487);
            this.txtintcalc.MaxLength = 100;
            this.txtintcalc.Name = "txtintcalc";
            this.txtintcalc.Size = new System.Drawing.Size(123, 26);
            this.txtintcalc.TabIndex = 78;
            this.txtintcalc.Tag = "";
            this.txtintcalc.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.txtintcalc.Visible = false;
            this.txtintcalc.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtintcalc_KeyPress);
            // 
            // lblcal
            // 
            this.lblcal.AutoSize = true;
            this.lblcal.Location = new System.Drawing.Point(155, 489);
            this.lblcal.Name = "lblcal";
            this.lblcal.Size = new System.Drawing.Size(65, 18);
            this.lblcal.TabIndex = 77;
            this.lblcal.Text = "INTEREST";
            this.lblcal.Visible = false;
            // 
            // BtnCalc
            // 
            this.BtnCalc.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCalc.BackgroundImage")));
            this.BtnCalc.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCalc.ForeColor = System.Drawing.Color.White;
            this.BtnCalc.Location = new System.Drawing.Point(8, 479);
            this.BtnCalc.Name = "BtnCalc";
            this.BtnCalc.Size = new System.Drawing.Size(137, 36);
            this.BtnCalc.TabIndex = 13;
            this.BtnCalc.Text = "I&nterest Calculation";
            this.BtnCalc.UseVisualStyleBackColor = true;
            this.BtnCalc.Click += new System.EventHandler(this.BtnCalc_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(704, 100);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 11;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // GrdBankint
            // 
            this.GrdBankint.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdBankint.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdBankint.ColumnHeadersHeight = 40;
            this.GrdBankint.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdBankint.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Column1,
            this.Column2,
            this.Column3});
            this.GrdBankint.GridColor = System.Drawing.Color.Black;
            this.GrdBankint.Location = new System.Drawing.Point(112, 138);
            this.GrdBankint.Name = "GrdBankint";
            this.GrdBankint.RowHeadersWidth = 70;
            this.GrdBankint.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdBankint.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdBankint.Size = new System.Drawing.Size(555, 238);
            this.GrdBankint.TabIndex = 12;
            this.GrdBankint.Tag = "SOO";
            this.GrdBankint.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdBankint_RowsAdded);
            this.GrdBankint.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdBankint_KeyDown);
            this.GrdBankint.Validated += new System.EventHandler(this.GrdBankint_Validated);
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Date";
            this.Column1.Name = "Column1";
            this.Column1.ReadOnly = true;
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.Automatic;
            // 
            // Column2
            // 
            this.Column2.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            this.Column2.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column2.HeaderText = "Balance";
            this.Column2.Name = "Column2";
            this.Column2.ReadOnly = true;
            this.Column2.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column2.Width = 175;
            // 
            // Column3
            // 
            this.Column3.DecimalLength = 2;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            this.Column3.DefaultCellStyle = dataGridViewCellStyle3;
            this.Column3.HeaderText = "Update Balance";
            this.Column3.Name = "Column3";
            this.Column3.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column3.Width = 175;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(695, 110);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(15, 18);
            this.label6.TabIndex = 53;
            this.label6.Text = "*";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.Color.Blue;
            this.label5.Location = new System.Drawing.Point(783, 77);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(15, 18);
            this.label5.TabIndex = 52;
            this.label5.Text = "*";
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(278, 76);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(15, 18);
            this.label4.TabIndex = 51;
            this.label4.Text = "*";
            // 
            // dateTimePicker2
            // 
            this.dateTimePicker2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker2.Location = new System.Drawing.Point(621, 40);
            this.dateTimePicker2.Name = "dateTimePicker2";
            this.dateTimePicker2.Size = new System.Drawing.Size(20, 26);
            this.dateTimePicker2.TabIndex = 6;
            this.dateTimePicker2.ValueChanged += new System.EventHandler(this.dateTimePicker2_ValueChanged);
            this.dateTimePicker2.Validated += new System.EventHandler(this.dateTimePicker2_Validated);
            // 
            // TxtToDt
            // 
            this.TxtToDt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtToDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtToDt.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtToDt.Location = new System.Drawing.Point(542, 40);
            this.TxtToDt.MaxLength = 100;
            this.TxtToDt.Name = "TxtToDt";
            this.TxtToDt.Size = new System.Drawing.Size(100, 26);
            this.TxtToDt.TabIndex = 49;
            this.TxtToDt.Tag = "D To Date";
            this.TxtToDt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtToDt_KeyPress);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(478, 44);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(61, 18);
            this.label3.TabIndex = 48;
            this.label3.Text = "To Date :";
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.dateTimePicker1.Location = new System.Drawing.Point(230, 42);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(20, 26);
            this.dateTimePicker1.TabIndex = 5;
            this.dateTimePicker1.ValueChanged += new System.EventHandler(this.dateTimePicker1_ValueChanged);
            this.dateTimePicker1.Validated += new System.EventHandler(this.dateTimePicker1_Validated);
            // 
            // TxtFromDt
            // 
            this.TxtFromDt.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFromDt.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFromDt.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFromDt.Location = new System.Drawing.Point(149, 42);
            this.TxtFromDt.MaxLength = 100;
            this.TxtFromDt.Name = "TxtFromDt";
            this.TxtFromDt.Size = new System.Drawing.Size(100, 26);
            this.TxtFromDt.TabIndex = 46;
            this.TxtFromDt.Tag = "D From Date";
            this.TxtFromDt.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFromDt_KeyPress);
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label2.Location = new System.Drawing.Point(69, 45);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(79, 18);
            this.label2.TabIndex = 45;
            this.label2.Text = "From Date :";
            // 
            // TxtInterest
            // 
            this.TxtInterest.BackColor = System.Drawing.SystemColors.Window;
            this.TxtInterest.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtInterest.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtInterest.Location = new System.Drawing.Point(542, 106);
            this.TxtInterest.MaxLength = 100;
            this.TxtInterest.Name = "TxtInterest";
            this.TxtInterest.Size = new System.Drawing.Size(125, 26);
            this.TxtInterest.TabIndex = 10;
            this.TxtInterest.Tag = "N Interest Rate";
            this.TxtInterest.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtInterest.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtInterest_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(444, 110);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(95, 18);
            this.label1.TabIndex = 43;
            this.label1.Text = "Interest Rate :";
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(528, 526);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 42;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(298, 518);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 0;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(399, 518);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 1;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtBalance
            // 
            this.TxtBalance.BackColor = System.Drawing.SystemColors.Window;
            this.TxtBalance.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtBalance.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtBalance.Location = new System.Drawing.Point(149, 106);
            this.TxtBalance.MaxLength = 100;
            this.TxtBalance.Name = "TxtBalance";
            this.TxtBalance.Size = new System.Drawing.Size(125, 26);
            this.TxtBalance.TabIndex = 9;
            this.TxtBalance.Tag = "";
            this.TxtBalance.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            this.TxtBalance.Visible = false;
            this.TxtBalance.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtBalance_KeyPress);
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccountYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(206, 9);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(68, 26);
            this.TxtAccountYear.TabIndex = 3;
            this.TxtAccountYear.Tag = "S Acc Year";
            this.TxtAccountYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAccountYear_KeyPress);
            // 
            // LblLoanRequestNo
            // 
            this.LblLoanRequestNo.AutoSize = true;
            this.LblLoanRequestNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoanRequestNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblLoanRequestNo.Location = new System.Drawing.Point(99, 12);
            this.LblLoanRequestNo.Name = "LblLoanRequestNo";
            this.LblLoanRequestNo.Size = new System.Drawing.Size(47, 18);
            this.LblLoanRequestNo.TabIndex = 17;
            this.LblLoanRequestNo.Text = "SI No :";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(407, 77);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(132, 18);
            this.LblEmployeeName.TabIndex = 14;
            this.LblEmployeeName.Text = "Bank Acount Name :";
            // 
            // TxtAccName
            // 
            this.TxtAccName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccName.Location = new System.Drawing.Point(542, 73);
            this.TxtAccName.MaxLength = 100;
            this.TxtAccName.Name = "TxtAccName";
            this.TxtAccName.ReadOnly = true;
            this.TxtAccName.Size = new System.Drawing.Size(236, 26);
            this.TxtAccName.TabIndex = 8;
            this.TxtAccName.Tag = "S Account Name";
            this.TxtAccName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAccName_KeyPress);
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeCode.Location = new System.Drawing.Point(30, 75);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(119, 18);
            this.LblEmployeeCode.TabIndex = 13;
            this.LblEmployeeCode.Text = "Bank Account No :";
            // 
            // TxtAccNo
            // 
            this.TxtAccNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAccNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccNo.Location = new System.Drawing.Point(149, 73);
            this.TxtAccNo.MaxLength = 50;
            this.TxtAccNo.Name = "TxtAccNo";
            this.TxtAccNo.ReadOnly = true;
            this.TxtAccNo.Size = new System.Drawing.Size(125, 26);
            this.TxtAccNo.TabIndex = 7;
            this.TxtAccNo.Tag = "S Account No";
            this.TxtAccNo.DoubleClick += new System.EventHandler(this.TxtAccNo_DoubleClick);
            this.TxtAccNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtAccNo_KeyDown);
            this.TxtAccNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtAccNo_KeyPress);
            // 
            // LblLoanAmount
            // 
            this.LblLoanAmount.AutoSize = true;
            this.LblLoanAmount.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoanAmount.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblLoanAmount.Location = new System.Drawing.Point(8, 110);
            this.LblLoanAmount.Name = "LblLoanAmount";
            this.LblLoanAmount.Size = new System.Drawing.Size(138, 18);
            this.LblLoanAmount.TabIndex = 19;
            this.LblLoanAmount.Text = "Balance As per Bank :";
            this.LblLoanAmount.Visible = false;
            // 
            // LblLoanRequestDate
            // 
            this.LblLoanRequestDate.AutoSize = true;
            this.LblLoanRequestDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblLoanRequestDate.Location = new System.Drawing.Point(481, 12);
            this.LblLoanRequestDate.Name = "LblLoanRequestDate";
            this.LblLoanRequestDate.Size = new System.Drawing.Size(58, 18);
            this.LblLoanRequestDate.TabIndex = 18;
            this.LblLoanRequestDate.Text = "SI Date :";
            // 
            // TxtSINo
            // 
            this.TxtSINo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSINo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSINo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSINo.Location = new System.Drawing.Point(149, 9);
            this.TxtSINo.MaxLength = 50;
            this.TxtSINo.Name = "TxtSINo";
            this.TxtSINo.ReadOnly = true;
            this.TxtSINo.Size = new System.Drawing.Size(57, 26);
            this.TxtSINo.TabIndex = 2;
            this.TxtSINo.Tag = "S SI No";
            this.TxtSINo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSINo_KeyPress);
            // 
            // TxtSIDate
            // 
            this.TxtSIDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSIDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSIDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSIDate.Location = new System.Drawing.Point(542, 8);
            this.TxtSIDate.MaxLength = 100;
            this.TxtSIDate.Name = "TxtSIDate";
            this.TxtSIDate.ReadOnly = true;
            this.TxtSIDate.Size = new System.Drawing.Size(100, 26);
            this.TxtSIDate.TabIndex = 4;
            this.TxtSIDate.Tag = "D SI Date";
            this.TxtSIDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSIDate_KeyPress);
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.DTP2);
            this.Edit.Controls.Add(this.DTP1);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.TxtFrom);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.LblHelp);
            this.Edit.Controls.Add(this.LblSLoanRequestNo);
            this.Edit.Controls.Add(this.TxtSSno);
            this.Edit.Controls.Add(this.GrdEditInt);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(804, 559);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(276, 19);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(98, 18);
            this.LblSDate.TabIndex = 46;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP2
            // 
            this.DTP2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP2.Location = new System.Drawing.Point(597, 20);
            this.DTP2.Name = "DTP2";
            this.DTP2.Size = new System.Drawing.Size(20, 26);
            this.DTP2.TabIndex = 1;
            this.DTP2.ValueChanged += new System.EventHandler(this.DTP2_ValueChanged);
            this.DTP2.Validated += new System.EventHandler(this.DTP2_Validated);
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(247, 17);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 26);
            this.DTP1.TabIndex = 0;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Validated += new System.EventHandler(this.DTP1_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(518, 20);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(100, 26);
            this.TxtTo.TabIndex = 43;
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
            this.TxtFrom.Location = new System.Drawing.Point(168, 17);
            this.TxtFrom.MaxLength = 100;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(100, 26);
            this.TxtFrom.TabIndex = 0;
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
            this.LblTo.Location = new System.Drawing.Point(483, 24);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(29, 18);
            this.LblTo.TabIndex = 41;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFrom.Location = new System.Drawing.Point(116, 20);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(47, 18);
            this.LblFrom.TabIndex = 40;
            this.LblFrom.Text = "From :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(300, 55);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(113, 18);
            this.LblHelp.TabIndex = 38;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblSLoanRequestNo
            // 
            this.LblSLoanRequestNo.AutoSize = true;
            this.LblSLoanRequestNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSLoanRequestNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSLoanRequestNo.Location = new System.Drawing.Point(118, 57);
            this.LblSLoanRequestNo.Name = "LblSLoanRequestNo";
            this.LblSLoanRequestNo.Size = new System.Drawing.Size(47, 18);
            this.LblSLoanRequestNo.TabIndex = 37;
            this.LblSLoanRequestNo.Text = "SI No :";
            // 
            // TxtSSno
            // 
            this.TxtSSno.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSSno.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSSno.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSSno.Location = new System.Drawing.Point(168, 53);
            this.TxtSSno.MaxLength = 50;
            this.TxtSSno.Name = "TxtSSno";
            this.TxtSSno.Size = new System.Drawing.Size(125, 26);
            this.TxtSSno.TabIndex = 2;
            this.TxtSSno.Tag = "";
            this.TxtSSno.TextChanged += new System.EventHandler(this.TxtSLoanRequestNo_TextChanged);
            this.TxtSSno.DoubleClick += new System.EventHandler(this.TxtSSno_DoubleClick);
            this.TxtSSno.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSSno_KeyDown);
            this.TxtSSno.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSSno_KeyPress);
            // 
            // GrdEditInt
            // 
            this.GrdEditInt.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle4.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle4.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle4.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle4.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle4.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEditInt.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle4;
            this.GrdEditInt.ColumnHeadersHeight = 40;
            this.GrdEditInt.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdEditInt.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.LoanRequestNo,
            this.LoanRequestDate,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdEditInt.GridColor = System.Drawing.Color.Black;
            this.GrdEditInt.Location = new System.Drawing.Point(154, 93);
            this.GrdEditInt.Name = "GrdEditInt";
            this.GrdEditInt.RowHeadersWidth = 70;
            this.GrdEditInt.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdEditInt.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdEditInt.Size = new System.Drawing.Size(497, 385);
            this.GrdEditInt.TabIndex = 4;
            this.GrdEditInt.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEditInt_CellContentClick);
            this.GrdEditInt.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLoanRequest_RowsAdded);
            this.GrdEditInt.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdLoanRequest_RowsRemoved);
            // 
            // LoanRequestNo
            // 
            this.LoanRequestNo.HeaderText = "SI No";
            this.LoanRequestNo.Name = "LoanRequestNo";
            this.LoanRequestNo.ReadOnly = true;
            this.LoanRequestNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanRequestNo.Width = 175;
            // 
            // LoanRequestDate
            // 
            this.LoanRequestDate.HeaderText = "SI Date";
            this.LoanRequestDate.Name = "LoanRequestDate";
            this.LoanRequestDate.ReadOnly = true;
            this.LoanRequestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanRequestDate.Width = 150;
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
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(655, 45);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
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
            // FrmBankintcalc
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(808, 590);
            this.Controls.Add(this.TpLoanRequest);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmBankintcalc";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Bank Interest Calculation";
            this.Activated += new System.EventHandler(this.FrmLoanRequest_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLoanRequest_FormClosing);
            this.Load += new System.EventHandler(this.FrmLoanRequest_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLoanRequest_KeyPress);
            this.TpLoanRequest.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdBankint)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEditInt)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpLoanRequest;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox TxtBalance;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.Label LblLoanRequestNo;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtAccName;
        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.TextBox TxtAccNo;
        private System.Windows.Forms.Label LblLoanAmount;
        private System.Windows.Forms.Label LblLoanRequestDate;
        private System.Windows.Forms.TextBox TxtSINo;
        private System.Windows.Forms.TextBox TxtSIDate;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP2;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblSLoanRequestNo;
        private System.Windows.Forms.TextBox TxtSSno;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdEditInt;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.DateTimePicker dateTimePicker2;
        private System.Windows.Forms.TextBox TxtToDt;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox TxtFromDt;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtInterest;
        private System.Windows.Forms.Label label1;
        private DataGridViewEx GrdBankint;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.Button BtnCalc;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label lblcal;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanRequestNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanRequestDate;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.TextBox txtintcalc;
        private CalendarColumn Column1;
        private TNumEditDataGridViewColumn Column2;
        private TNumEditDataGridViewColumn Column3;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox txtTotalUpBalance;
        private System.Windows.Forms.TextBox txtTotBalance;
    }
}