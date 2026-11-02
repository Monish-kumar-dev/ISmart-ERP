namespace SWOT_MFG
{
    partial class FrmLoanCalculation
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle16 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle17 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle18 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle19 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle20 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle21 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLoanCalculation));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle15 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TpLoanCalculation = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.fgfd = new System.Windows.Forms.Label();
            this.txtLoanNo = new System.Windows.Forms.TextBox();
            this.label4 = new System.Windows.Forms.Label();
            this.TxtEmpName = new System.Windows.Forms.TextBox();
            this.label3 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.CmbType = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrdLoanCalculation = new SWOT_MFG.DataGridViewEx();
            this.LoanRequestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LoanRequestDate = new SWOT_MFG.CalendarColumn();
            this.EmployeeCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LoanAmount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Balance = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.EMI = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.CurrentMonthPay = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.CurrentBalance = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Remarks = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.LblYear = new System.Windows.Forms.Label();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.LblTotal = new System.Windows.Forms.Label();
            this.TxtTotalLoan = new System.Windows.Forms.TextBox();
            this.TxtPreparedBy = new System.Windows.Forms.TextBox();
            this.LblPreparedBy = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.LblMonth = new System.Windows.Forms.Label();
            this.TxtempCode = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlexLoanCal = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.Bprocess = new System.Windows.Forms.Button();
            this.CmbEditType = new System.Windows.Forms.ComboBox();
            this.label5 = new System.Windows.Forms.Label();
            this.CmbSMonth = new System.Windows.Forms.ComboBox();
            this.LblSYear = new System.Windows.Forms.Label();
            this.TxtSYear = new System.Windows.Forms.TextBox();
            this.LblSMonth = new System.Windows.Forms.Label();
            this.GrdSLoanCalculation = new SWOT_MFG.DataGridViewEx();
            this.Month = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Year = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Type = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmpName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.dataGridViewImageColumn1 = new System.Windows.Forms.DataGridViewImageColumn();
            this.dataGridViewImageColumn2 = new System.Windows.Forms.DataGridViewImageColumn();
            this.TpLoanCalculation.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanCalculation)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexLoanCal)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSLoanCalculation)).BeginInit();
            this.SuspendLayout();
            // 
            // TpLoanCalculation
            // 
            this.TpLoanCalculation.Controls.Add(this.Add);
            this.TpLoanCalculation.Controls.Add(this.Edit);
            this.TpLoanCalculation.Location = new System.Drawing.Point(2, 2);
            this.TpLoanCalculation.Name = "TpLoanCalculation";
            this.TpLoanCalculation.SelectedIndex = 0;
            this.TpLoanCalculation.Size = new System.Drawing.Size(956, 511);
            this.TpLoanCalculation.TabIndex = 0;
            this.TpLoanCalculation.SelectedIndexChanged += new System.EventHandler(this.TpLoanCalculation_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.fgfd);
            this.Add.Controls.Add(this.txtLoanNo);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.TxtEmpName);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.CmbType);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.GrdLoanCalculation);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.CmbMonth);
            this.Add.Controls.Add(this.LblYear);
            this.Add.Controls.Add(this.TxtYear);
            this.Add.Controls.Add(this.LblTotal);
            this.Add.Controls.Add(this.TxtTotalLoan);
            this.Add.Controls.Add(this.TxtPreparedBy);
            this.Add.Controls.Add(this.LblPreparedBy);
            this.Add.Controls.Add(this.TxtEmployeeCode);
            this.Add.Controls.Add(this.LblMonth);
            this.Add.Controls.Add(this.TxtempCode);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(948, 480);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // fgfd
            // 
            this.fgfd.AutoSize = true;
            this.fgfd.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.fgfd.ForeColor = System.Drawing.SystemColors.ControlText;
            this.fgfd.Location = new System.Drawing.Point(566, 47);
            this.fgfd.Name = "fgfd";
            this.fgfd.Size = new System.Drawing.Size(63, 18);
            this.fgfd.TabIndex = 87;
            this.fgfd.Text = "Loan no :";
            this.fgfd.Visible = false;
            // 
            // txtLoanNo
            // 
            this.txtLoanNo.BackColor = System.Drawing.SystemColors.Window;
            this.txtLoanNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtLoanNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtLoanNo.Location = new System.Drawing.Point(633, 42);
            this.txtLoanNo.MaxLength = 4;
            this.txtLoanNo.Name = "txtLoanNo";
            this.txtLoanNo.Size = new System.Drawing.Size(80, 26);
            this.txtLoanNo.TabIndex = 86;
            this.txtLoanNo.Tag = "";
            this.txtLoanNo.Visible = false;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.ForeColor = System.Drawing.Color.Blue;
            this.label4.Location = new System.Drawing.Point(736, 9);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(58, 18);
            this.label4.TabIndex = 85;
            this.label4.Text = "Press F1";
            // 
            // TxtEmpName
            // 
            this.TxtEmpName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmpName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmpName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmpName.Location = new System.Drawing.Point(510, 6);
            this.TxtEmpName.MaxLength = 4;
            this.TxtEmpName.Name = "TxtEmpName";
            this.TxtEmpName.Size = new System.Drawing.Size(220, 26);
            this.TxtEmpName.TabIndex = 83;
            this.TxtEmpName.Tag = "";
            this.TxtEmpName.DoubleClick += new System.EventHandler(this.TxtEmpName_DoubleClick);
            this.TxtEmpName.Enter += new System.EventHandler(this.TxtEmpName_Enter);
            this.TxtEmpName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmpName_KeyDown);
            this.TxtEmpName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmpName_KeyPress);
            this.TxtEmpName.Leave += new System.EventHandler(this.TxtEmpName_Leave);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label3.Location = new System.Drawing.Point(387, 10);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(117, 18);
            this.label3.TabIndex = 82;
            this.label3.Text = "Employee Name :";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.Blue;
            this.label2.Location = new System.Drawing.Point(307, 11);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(15, 18);
            this.label2.TabIndex = 81;
            this.label2.Text = "*";
            // 
            // CmbType
            // 
            this.CmbType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbType.FormattingEnabled = true;
            this.CmbType.Items.AddRange(new object[] {
            "SALARY EMI",
            "LOAN ADJUSTMENT"});
            this.CmbType.Location = new System.Drawing.Point(121, 6);
            this.CmbType.Name = "CmbType";
            this.CmbType.Size = new System.Drawing.Size(180, 26);
            this.CmbType.TabIndex = 80;
            this.CmbType.Tag = "";
            this.CmbType.SelectedIndexChanged += new System.EventHandler(this.CmbType_SelectedIndexChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(71, 11);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(47, 18);
            this.label1.TabIndex = 79;
            this.label1.Text = "Type  :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(364, 433);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 76;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(800, 457);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 78;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(464, 433);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 77;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrdLoanCalculation
            // 
            this.GrdLoanCalculation.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle16.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle16.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle16.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle16.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle16.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle16.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle16.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLoanCalculation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle16;
            this.GrdLoanCalculation.ColumnHeadersHeight = 40;
            this.GrdLoanCalculation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLoanCalculation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.LoanRequestNo,
            this.LoanRequestDate,
            this.EmployeeCode,
            this.EmployeeName,
            this.LoanAmount,
            this.Balance,
            this.EMI,
            this.CurrentMonthPay,
            this.CurrentBalance,
            this.Remarks});
            this.GrdLoanCalculation.GridColor = System.Drawing.Color.Black;
            this.GrdLoanCalculation.Location = new System.Drawing.Point(21, 87);
            this.GrdLoanCalculation.Name = "GrdLoanCalculation";
            this.GrdLoanCalculation.RowHeadersWidth = 70;
            this.GrdLoanCalculation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLoanCalculation.Size = new System.Drawing.Size(916, 299);
            this.GrdLoanCalculation.TabIndex = 75;
            this.GrdLoanCalculation.Tag = "SOOSNNNOOO";
            this.GrdLoanCalculation.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLoanCalculation_CellEnter);
            this.GrdLoanCalculation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLoanCalculation_RowsAdded);
            this.GrdLoanCalculation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdLoanCalculation_RowsRemoved);
            // 
            // LoanRequestNo
            // 
            this.LoanRequestNo.HeaderText = "Loan Request No";
            this.LoanRequestNo.Name = "LoanRequestNo";
            this.LoanRequestNo.ReadOnly = true;
            this.LoanRequestNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanRequestNo.Width = 125;
            // 
            // LoanRequestDate
            // 
            this.LoanRequestDate.HeaderText = "Loan Request Date";
            this.LoanRequestDate.Name = "LoanRequestDate";
            this.LoanRequestDate.ReadOnly = true;
            this.LoanRequestDate.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.LoanRequestDate.Width = 125;
            // 
            // EmployeeCode
            // 
            this.EmployeeCode.HeaderText = "Employee Code";
            this.EmployeeCode.Name = "EmployeeCode";
            this.EmployeeCode.ReadOnly = true;
            this.EmployeeCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeCode.Visible = false;
            // 
            // EmployeeName
            // 
            this.EmployeeName.HeaderText = "Employee Name";
            this.EmployeeName.Name = "EmployeeName";
            this.EmployeeName.ReadOnly = true;
            this.EmployeeName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeName.Width = 200;
            // 
            // LoanAmount
            // 
            this.LoanAmount.DecimalLength = 2;
            dataGridViewCellStyle17.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle17.Format = "F2";
            this.LoanAmount.DefaultCellStyle = dataGridViewCellStyle17;
            this.LoanAmount.HeaderText = "Loan Amount";
            this.LoanAmount.Name = "LoanAmount";
            this.LoanAmount.ReadOnly = true;
            this.LoanAmount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Balance
            // 
            this.Balance.AllowNegative = false;
            this.Balance.DecimalLength = 2;
            dataGridViewCellStyle18.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle18.Format = "F2";
            this.Balance.DefaultCellStyle = dataGridViewCellStyle18;
            this.Balance.HeaderText = "Balance";
            this.Balance.Name = "Balance";
            this.Balance.ReadOnly = true;
            this.Balance.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Balance.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // EMI
            // 
            this.EMI.DecimalLength = 2;
            dataGridViewCellStyle19.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle19.Format = "F2";
            this.EMI.DefaultCellStyle = dataGridViewCellStyle19;
            this.EMI.HeaderText = "EMI";
            this.EMI.Name = "EMI";
            this.EMI.ReadOnly = true;
            this.EMI.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // CurrentMonthPay
            // 
            this.CurrentMonthPay.AllowNegative = false;
            this.CurrentMonthPay.DecimalLength = 2;
            dataGridViewCellStyle20.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle20.Format = "F2";
            this.CurrentMonthPay.DefaultCellStyle = dataGridViewCellStyle20;
            this.CurrentMonthPay.HeaderText = "Current Month Pay";
            this.CurrentMonthPay.MaxInputLength = 11;
            this.CurrentMonthPay.Name = "CurrentMonthPay";
            this.CurrentMonthPay.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.CurrentMonthPay.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // CurrentBalance
            // 
            dataGridViewCellStyle21.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle21.Format = "F0";
            this.CurrentBalance.DefaultCellStyle = dataGridViewCellStyle21;
            this.CurrentBalance.HeaderText = "Current Balance";
            this.CurrentBalance.Name = "CurrentBalance";
            this.CurrentBalance.ReadOnly = true;
            this.CurrentBalance.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Remarks
            // 
            this.Remarks.HeaderText = "Remarks";
            this.Remarks.MaxInputLength = 200;
            this.Remarks.Name = "Remarks";
            this.Remarks.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Remarks.Width = 150;
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(799, 42);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 74;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(550, 50);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 73;
            this.LblS2.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(251, 49);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 72;
            this.LblS1.Text = "*";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY ",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV ",
            "DEC"});
            this.CmbMonth.Location = new System.Drawing.Point(121, 45);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(125, 26);
            this.CmbMonth.TabIndex = 37;
            this.CmbMonth.Tag = "S Month";
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblYear.Location = new System.Drawing.Point(416, 50);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(41, 18);
            this.LblYear.TabIndex = 36;
            this.LblYear.Text = "Year :";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(464, 47);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(80, 26);
            this.TxtYear.TabIndex = 35;
            this.TxtYear.Tag = "N Year";
            this.TxtYear.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtYear_KeyDown);
            this.TxtYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtYear_KeyPress);
            this.TxtYear.Validated += new System.EventHandler(this.TxtYear_Validated);
            // 
            // LblTotal
            // 
            this.LblTotal.AutoSize = true;
            this.LblTotal.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTotal.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTotal.Location = new System.Drawing.Point(686, 406);
            this.LblTotal.Name = "LblTotal";
            this.LblTotal.Size = new System.Drawing.Size(77, 18);
            this.LblTotal.TabIndex = 34;
            this.LblTotal.Text = "Total Loan :";
            // 
            // TxtTotalLoan
            // 
            this.TxtTotalLoan.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTotalLoan.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotalLoan.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotalLoan.Location = new System.Drawing.Point(774, 403);
            this.TxtTotalLoan.MaxLength = 100;
            this.TxtTotalLoan.Name = "TxtTotalLoan";
            this.TxtTotalLoan.ReadOnly = true;
            this.TxtTotalLoan.Size = new System.Drawing.Size(125, 26);
            this.TxtTotalLoan.TabIndex = 33;
            this.TxtTotalLoan.Tag = "";
            // 
            // TxtPreparedBy
            // 
            this.TxtPreparedBy.BackColor = System.Drawing.SystemColors.Window;
            this.TxtPreparedBy.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPreparedBy.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPreparedBy.Location = new System.Drawing.Point(121, 400);
            this.TxtPreparedBy.MaxLength = 100;
            this.TxtPreparedBy.Name = "TxtPreparedBy";
            this.TxtPreparedBy.ReadOnly = true;
            this.TxtPreparedBy.Size = new System.Drawing.Size(200, 26);
            this.TxtPreparedBy.TabIndex = 30;
            this.TxtPreparedBy.Tag = "";
            this.TxtPreparedBy.Visible = false;
            // 
            // LblPreparedBy
            // 
            this.LblPreparedBy.AutoSize = true;
            this.LblPreparedBy.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblPreparedBy.Location = new System.Drawing.Point(23, 403);
            this.LblPreparedBy.Name = "LblPreparedBy";
            this.LblPreparedBy.Size = new System.Drawing.Size(90, 18);
            this.LblPreparedBy.TabIndex = 32;
            this.LblPreparedBy.Text = "Prepared By :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Location = new System.Drawing.Point(121, 400);
            this.TxtEmployeeCode.MaxLength = 100;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.ReadOnly = true;
            this.TxtEmployeeCode.Size = new System.Drawing.Size(125, 26);
            this.TxtEmployeeCode.TabIndex = 29;
            this.TxtEmployeeCode.Tag = "";
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblMonth.Location = new System.Drawing.Point(63, 50);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(56, 18);
            this.LblMonth.TabIndex = 31;
            this.LblMonth.Text = "Month :";
            // 
            // TxtempCode
            // 
            this.TxtempCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtempCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtempCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtempCode.Location = new System.Drawing.Point(510, 6);
            this.TxtempCode.MaxLength = 4;
            this.TxtempCode.Name = "TxtempCode";
            this.TxtempCode.Size = new System.Drawing.Size(162, 26);
            this.TxtempCode.TabIndex = 84;
            this.TxtempCode.Tag = "";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.FlexLoanCal);
            this.Edit.Controls.Add(this.Bprocess);
            this.Edit.Controls.Add(this.CmbEditType);
            this.Edit.Controls.Add(this.label5);
            this.Edit.Controls.Add(this.CmbSMonth);
            this.Edit.Controls.Add(this.LblSYear);
            this.Edit.Controls.Add(this.TxtSYear);
            this.Edit.Controls.Add(this.LblSMonth);
            this.Edit.Controls.Add(this.GrdSLoanCalculation);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(948, 480);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlexLoanCal
            // 
            this.FlexLoanCal.AllowFiltering = true;
            this.FlexLoanCal.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlexLoanCal.ColumnInfo = resources.GetString("FlexLoanCal.ColumnInfo");
            this.FlexLoanCal.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F);
            this.FlexLoanCal.Location = new System.Drawing.Point(28, 58);
            this.FlexLoanCal.Name = "FlexLoanCal";
            this.FlexLoanCal.Rows.Count = 2;
            this.FlexLoanCal.Rows.DefaultSize = 19;
            this.FlexLoanCal.Size = new System.Drawing.Size(897, 345);
            this.FlexLoanCal.StyleInfo = resources.GetString("FlexLoanCal.StyleInfo");
            this.FlexLoanCal.TabIndex = 440;
            this.FlexLoanCal.TabStop = false;
            this.FlexLoanCal.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlexLoanCal_MouseClick);
            // 
            // Bprocess
            // 
            this.Bprocess.BackColor = System.Drawing.Color.White;
            this.Bprocess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("Bprocess.BackgroundImage")));
            this.Bprocess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.Bprocess.ForeColor = System.Drawing.Color.White;
            this.Bprocess.Location = new System.Drawing.Point(680, 18);
            this.Bprocess.Name = "Bprocess";
            this.Bprocess.Size = new System.Drawing.Size(101, 34);
            this.Bprocess.TabIndex = 83;
            this.Bprocess.Text = "Process";
            this.Bprocess.UseVisualStyleBackColor = false;
            this.Bprocess.Visible = false;
            this.Bprocess.Click += new System.EventHandler(this.Bprocess_Click);
            // 
            // CmbEditType
            // 
            this.CmbEditType.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbEditType.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbEditType.FormattingEnabled = true;
            this.CmbEditType.Items.AddRange(new object[] {
            "SALARY EMI",
            "LOAN ADJUSTMENT"});
            this.CmbEditType.Location = new System.Drawing.Point(92, 23);
            this.CmbEditType.Name = "CmbEditType";
            this.CmbEditType.Size = new System.Drawing.Size(180, 26);
            this.CmbEditType.TabIndex = 82;
            this.CmbEditType.Tag = "";
            this.CmbEditType.SelectedIndexChanged += new System.EventHandler(this.CmbEditType_SelectedIndexChanged);
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label5.Location = new System.Drawing.Point(42, 28);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(47, 18);
            this.label5.TabIndex = 81;
            this.label5.Text = "Type  :";
            // 
            // CmbSMonth
            // 
            this.CmbSMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbSMonth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbSMonth.FormattingEnabled = true;
            this.CmbSMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY ",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV ",
            "DEC"});
            this.CmbSMonth.Location = new System.Drawing.Point(385, 23);
            this.CmbSMonth.Name = "CmbSMonth";
            this.CmbSMonth.Size = new System.Drawing.Size(125, 26);
            this.CmbSMonth.TabIndex = 44;
            this.CmbSMonth.Tag = "";
            this.CmbSMonth.SelectedIndexChanged += new System.EventHandler(this.CmbSMonth_SelectedIndexChanged);
            // 
            // LblSYear
            // 
            this.LblSYear.AutoSize = true;
            this.LblSYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSYear.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSYear.Location = new System.Drawing.Point(527, 26);
            this.LblSYear.Name = "LblSYear";
            this.LblSYear.Size = new System.Drawing.Size(41, 18);
            this.LblSYear.TabIndex = 43;
            this.LblSYear.Text = "Year :";
            // 
            // TxtSYear
            // 
            this.TxtSYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSYear.Location = new System.Drawing.Point(575, 22);
            this.TxtSYear.MaxLength = 4;
            this.TxtSYear.Name = "TxtSYear";
            this.TxtSYear.Size = new System.Drawing.Size(80, 26);
            this.TxtSYear.TabIndex = 42;
            this.TxtSYear.Tag = "";
            this.TxtSYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSYear_KeyPress);
            this.TxtSYear.Validated += new System.EventHandler(this.TxtSYear_Validated);
            // 
            // LblSMonth
            // 
            this.LblSMonth.AutoSize = true;
            this.LblSMonth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSMonth.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSMonth.Location = new System.Drawing.Point(327, 28);
            this.LblSMonth.Name = "LblSMonth";
            this.LblSMonth.Size = new System.Drawing.Size(56, 18);
            this.LblSMonth.TabIndex = 41;
            this.LblSMonth.Text = "Month :";
            // 
            // GrdSLoanCalculation
            // 
            this.GrdSLoanCalculation.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle15.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle15.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle15.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle15.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle15.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle15.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle15.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSLoanCalculation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle15;
            this.GrdSLoanCalculation.ColumnHeadersHeight = 40;
            this.GrdSLoanCalculation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSLoanCalculation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.Month,
            this.Year,
            this.Type,
            this.EmpName,
            this.GrdEdit,
            this.GrdDelete,
            this.Column1});
            this.GrdSLoanCalculation.GridColor = System.Drawing.Color.Black;
            this.GrdSLoanCalculation.Location = new System.Drawing.Point(104, 427);
            this.GrdSLoanCalculation.Name = "GrdSLoanCalculation";
            this.GrdSLoanCalculation.RowHeadersWidth = 70;
            this.GrdSLoanCalculation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSLoanCalculation.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSLoanCalculation.Size = new System.Drawing.Size(355, 44);
            this.GrdSLoanCalculation.TabIndex = 40;
            this.GrdSLoanCalculation.Visible = false;
            this.GrdSLoanCalculation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSLoanCalculation_RowsAdded);
            this.GrdSLoanCalculation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSLoanCalculation_RowsRemoved);
            // 
            // Month
            // 
            this.Month.HeaderText = "Month";
            this.Month.Name = "Month";
            this.Month.ReadOnly = true;
            this.Month.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Month.Width = 150;
            // 
            // Year
            // 
            this.Year.HeaderText = "Year";
            this.Year.Name = "Year";
            this.Year.ReadOnly = true;
            this.Year.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Year.Width = 150;
            // 
            // Type
            // 
            this.Type.HeaderText = "Type";
            this.Type.Name = "Type";
            this.Type.Width = 200;
            // 
            // EmpName
            // 
            this.EmpName.HeaderText = "Employee Name";
            this.EmpName.Name = "EmpName";
            this.EmpName.Width = 200;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 75;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 75;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "LoanNo";
            this.Column1.Name = "Column1";
            this.Column1.Visible = false;
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(796, 17);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(101, 34);
            this.BtnShowAll.TabIndex = 39;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // dataGridViewImageColumn1
            // 
            this.dataGridViewImageColumn1.HeaderText = "Edit";
            this.dataGridViewImageColumn1.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn1.Image")));
            this.dataGridViewImageColumn1.Name = "dataGridViewImageColumn1";
            this.dataGridViewImageColumn1.Width = 75;
            // 
            // dataGridViewImageColumn2
            // 
            this.dataGridViewImageColumn2.HeaderText = "Delete";
            this.dataGridViewImageColumn2.Image = ((System.Drawing.Image)(resources.GetObject("dataGridViewImageColumn2.Image")));
            this.dataGridViewImageColumn2.Name = "dataGridViewImageColumn2";
            this.dataGridViewImageColumn2.Width = 75;
            // 
            // FrmLoanCalculation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(955, 512);
            this.Controls.Add(this.TpLoanCalculation);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLoanCalculation";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Loan Calculation";
            this.Activated += new System.EventHandler(this.FrmLoanCalculation_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLoanCalculation_FormClosing);
            this.Load += new System.EventHandler(this.FrmLoanCalculation_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLoanCalculation_KeyPress);
            this.TpLoanCalculation.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanCalculation)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlexLoanCal)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSLoanCalculation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl TpLoanCalculation;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.TextBox TxtPreparedBy;
        private System.Windows.Forms.Label LblPreparedBy;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.Label LblMonth;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label LblTotal;
        private System.Windows.Forms.TextBox TxtTotalLoan;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Button BtnProcess;
        private DataGridViewEx GrdLoanCalculation;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private DataGridViewEx GrdSLoanCalculation;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.ComboBox CmbSMonth;
        private System.Windows.Forms.Label LblSYear;
        private System.Windows.Forms.TextBox TxtSYear;
        private System.Windows.Forms.Label LblSMonth;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn1;
        private System.Windows.Forms.DataGridViewImageColumn dataGridViewImageColumn2;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.ComboBox CmbType;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtEmpName;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox TxtempCode;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label fgfd;
        private System.Windows.Forms.TextBox txtLoanNo;
        private System.Windows.Forms.ComboBox CmbEditType;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.Button Bprocess;
        private System.Windows.Forms.DataGridViewTextBoxColumn Month;
        private System.Windows.Forms.DataGridViewTextBoxColumn Year;
        private System.Windows.Forms.DataGridViewTextBoxColumn Type;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmpName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DataGridViewTextBoxColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanRequestNo;
        private CalendarColumn LoanRequestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName;
        private TNumEditDataGridViewColumn LoanAmount;
        private TNumEditDataGridViewColumn Balance;
        private TNumEditDataGridViewColumn EMI;
        private TNumEditDataGridViewColumn CurrentMonthPay;
        private TNumEditDataGridViewColumn CurrentBalance;
        private System.Windows.Forms.DataGridViewTextBoxColumn Remarks;
        private C1.Win.C1FlexGrid.C1FlexGrid FlexLoanCal;
    }
}