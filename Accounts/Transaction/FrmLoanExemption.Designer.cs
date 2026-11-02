namespace SWOT_MFG
{
    partial class FrmLoanExemption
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLoanExemption));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.TpLoanSplitUp = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.Edit = new System.Windows.Forms.TabPage();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSHelp = new System.Windows.Forms.Label();
            this.LblSEmployeeName = new System.Windows.Forms.Label();
            this.TxtSEmployeeName = new System.Windows.Forms.TextBox();
            this.TxtSEmployeeCode = new System.Windows.Forms.TextBox();
            this.GrdLoanExemption = new SWOT_MFG.DataGridViewEx();
            this.LoanRequestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LoanRequestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ALoanAmount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.BalanceAmount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.ExemptionAmount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Remarks = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdSLoanExemption = new SWOT_MFG.DataGridViewEx();
            this.EmployeeCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.SLoanRequestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.TpLoanSplitUp.SuspendLayout();
            this.Add.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanExemption)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSLoanExemption)).BeginInit();
            this.SuspendLayout();
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeCode.Location = new System.Drawing.Point(4, 22);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(112, 18);
            this.LblEmployeeCode.TabIndex = 27;
            this.LblEmployeeCode.Text = "Employee Code :";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(506, 22);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(117, 18);
            this.LblEmployeeName.TabIndex = 28;
            this.LblEmployeeName.Text = "Employee Name :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(123, 19);
            this.TxtEmployeeCode.MaxLength = 100;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.Size = new System.Drawing.Size(125, 26);
            this.TxtEmployeeCode.TabIndex = 0;
            this.TxtEmployeeCode.Tag = "S Employee Code";
            this.TxtEmployeeCode.DoubleClick += new System.EventHandler(this.TxtEmployeeCode_DoubleClick);
            this.TxtEmployeeCode.Enter += new System.EventHandler(this.TxtEmployeeCode_Enter);
            this.TxtEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtEmployeeCode_KeyDown);
            this.TxtEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEmployeeCode_KeyPress);
            this.TxtEmployeeCode.Leave += new System.EventHandler(this.TxtEmployeeCode_Leave);
            // 
            // TxtEmployeeName
            // 
            this.TxtEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(629, 20);
            this.TxtEmployeeName.MaxLength = 100;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.ReadOnly = true;
            this.TxtEmployeeName.Size = new System.Drawing.Size(200, 26);
            this.TxtEmployeeName.TabIndex = 1;
            this.TxtEmployeeName.Tag = "S Employee Name";
            // 
            // TpLoanSplitUp
            // 
            this.TpLoanSplitUp.Controls.Add(this.Add);
            this.TpLoanSplitUp.Controls.Add(this.Edit);
            this.TpLoanSplitUp.Location = new System.Drawing.Point(0, 3);
            this.TpLoanSplitUp.Name = "TpLoanSplitUp";
            this.TpLoanSplitUp.SelectedIndex = 0;
            this.TpLoanSplitUp.Size = new System.Drawing.Size(882, 468);
            this.TpLoanSplitUp.TabIndex = 0;
            this.TpLoanSplitUp.SelectedIndexChanged += new System.EventHandler(this.TpLoanSplitUp_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.LblDeleteRow);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblHelp);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.TxtEmployeeName);
            this.Add.Controls.Add(this.LblEmployeeName);
            this.Add.Controls.Add(this.TxtEmployeeCode);
            this.Add.Controls.Add(this.GrdLoanExemption);
            this.Add.Controls.Add(this.LblEmployeeCode);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(874, 437);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(706, 57);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(156, 18);
            this.LblDeleteRow.TabIndex = 46;
            this.LblDeleteRow.Text = "Press F2 For Delete Row";
            this.LblDeleteRow.Visible = false;
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(337, 389);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 5;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = true;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(742, 412);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(126, 18);
            this.LblMandatory.TabIndex = 41;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(437, 389);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 6;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(836, 25);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 38;
            this.LblS2.Text = "*";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(279, 25);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(113, 18);
            this.LblHelp.TabIndex = 37;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(254, 25);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(15, 18);
            this.LblS1.TabIndex = 33;
            this.LblS1.Text = "*";
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.GrdSLoanExemption);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblSHelp);
            this.Edit.Controls.Add(this.LblSEmployeeName);
            this.Edit.Controls.Add(this.TxtSEmployeeName);
            this.Edit.Controls.Add(this.TxtSEmployeeCode);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(874, 437);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(700, 22);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 1;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // LblSHelp
            // 
            this.LblSHelp.AutoSize = true;
            this.LblSHelp.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp.Location = new System.Drawing.Point(394, 30);
            this.LblSHelp.Name = "LblSHelp";
            this.LblSHelp.Size = new System.Drawing.Size(113, 18);
            this.LblSHelp.TabIndex = 38;
            this.LblSHelp.Text = "Press F1 For Help";
            this.LblSHelp.Visible = false;
            // 
            // LblSEmployeeName
            // 
            this.LblSEmployeeName.AutoSize = true;
            this.LblSEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSEmployeeName.Location = new System.Drawing.Point(64, 28);
            this.LblSEmployeeName.Name = "LblSEmployeeName";
            this.LblSEmployeeName.Size = new System.Drawing.Size(117, 18);
            this.LblSEmployeeName.TabIndex = 32;
            this.LblSEmployeeName.Text = "Employee Name :";
            // 
            // TxtSEmployeeName
            // 
            this.TxtSEmployeeName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEmployeeName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEmployeeName.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSEmployeeName.Location = new System.Drawing.Point(187, 26);
            this.TxtSEmployeeName.MaxLength = 100;
            this.TxtSEmployeeName.Name = "TxtSEmployeeName";
            this.TxtSEmployeeName.ReadOnly = true;
            this.TxtSEmployeeName.Size = new System.Drawing.Size(200, 26);
            this.TxtSEmployeeName.TabIndex = 0;
            this.TxtSEmployeeName.Tag = "";
            this.TxtSEmployeeName.TextChanged += new System.EventHandler(this.TxtSEmployeeName_TextChanged);
            this.TxtSEmployeeName.DoubleClick += new System.EventHandler(this.TxtSEmployeeName_DoubleClick);
            this.TxtSEmployeeName.Enter += new System.EventHandler(this.TxtSEmployeeName_Enter);
            this.TxtSEmployeeName.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEmployeeName_KeyDown);
            this.TxtSEmployeeName.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEmployeeName_KeyPress);
            this.TxtSEmployeeName.Leave += new System.EventHandler(this.TxtSEmployeeName_Leave);
            // 
            // TxtSEmployeeCode
            // 
            this.TxtSEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSEmployeeCode.Location = new System.Drawing.Point(187, 26);
            this.TxtSEmployeeCode.MaxLength = 100;
            this.TxtSEmployeeCode.Name = "TxtSEmployeeCode";
            this.TxtSEmployeeCode.ReadOnly = true;
            this.TxtSEmployeeCode.Size = new System.Drawing.Size(125, 26);
            this.TxtSEmployeeCode.TabIndex = 33;
            this.TxtSEmployeeCode.Tag = "";
            this.TxtSEmployeeCode.TextChanged += new System.EventHandler(this.TxtSEmployeeCode_TextChanged);
            // 
            // GrdLoanExemption
            // 
            this.GrdLoanExemption.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLoanExemption.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdLoanExemption.ColumnHeadersHeight = 40;
            this.GrdLoanExemption.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLoanExemption.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.LoanRequestNo,
            this.LoanRequestDate,
            this.ALoanAmount,
            this.BalanceAmount,
            this.ExemptionAmount,
            this.Remarks});
            this.GrdLoanExemption.GridColor = System.Drawing.Color.Black;
            this.GrdLoanExemption.Location = new System.Drawing.Point(9, 78);
            this.GrdLoanExemption.Name = "GrdLoanExemption";
            this.GrdLoanExemption.RowHeadersWidth = 70;
            this.GrdLoanExemption.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLoanExemption.Size = new System.Drawing.Size(855, 299);
            this.GrdLoanExemption.TabIndex = 2;
            this.GrdLoanExemption.Tag = "SSNNNO";
            this.GrdLoanExemption.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLoanExemption_CellEnter);
            this.GrdLoanExemption.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLoanExemption_RowsAdded);
            this.GrdLoanExemption.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdLoanExemption_RowsRemoved);
            this.GrdLoanExemption.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdLoanExemption_KeyDown);
            // 
            // LoanRequestNo
            // 
            this.LoanRequestNo.HeaderText = "Loan Request No";
            this.LoanRequestNo.Name = "LoanRequestNo";
            this.LoanRequestNo.ReadOnly = true;
            this.LoanRequestNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanRequestNo.Width = 200;
            // 
            // LoanRequestDate
            // 
            this.LoanRequestDate.HeaderText = "Loan Request Date";
            this.LoanRequestDate.Name = "LoanRequestDate";
            this.LoanRequestDate.ReadOnly = true;
            this.LoanRequestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanRequestDate.Width = 125;
            // 
            // ALoanAmount
            // 
            this.ALoanAmount.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.ALoanAmount.DefaultCellStyle = dataGridViewCellStyle2;
            this.ALoanAmount.HeaderText = "Loan Amount";
            this.ALoanAmount.Name = "ALoanAmount";
            this.ALoanAmount.ReadOnly = true;
            this.ALoanAmount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ALoanAmount.Width = 150;
            // 
            // BalanceAmount
            // 
            this.BalanceAmount.DecimalLength = 2;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.BalanceAmount.DefaultCellStyle = dataGridViewCellStyle3;
            this.BalanceAmount.HeaderText = "Balance Amount";
            this.BalanceAmount.Name = "BalanceAmount";
            this.BalanceAmount.ReadOnly = true;
            this.BalanceAmount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.BalanceAmount.Width = 150;
            // 
            // ExemptionAmount
            // 
            this.ExemptionAmount.AllowNegative = false;
            this.ExemptionAmount.DecimalLength = 2;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.ExemptionAmount.DefaultCellStyle = dataGridViewCellStyle4;
            this.ExemptionAmount.HeaderText = "Exemption Amount";
            this.ExemptionAmount.MaxInputLength = 15;
            this.ExemptionAmount.Name = "ExemptionAmount";
            this.ExemptionAmount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ExemptionAmount.Width = 150;
            // 
            // Remarks
            // 
            this.Remarks.HeaderText = "Remarks";
            this.Remarks.MaxInputLength = 150;
            this.Remarks.Name = "Remarks";
            this.Remarks.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Remarks.Width = 200;
            // 
            // GrdSLoanExemption
            // 
            this.GrdSLoanExemption.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSLoanExemption.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdSLoanExemption.ColumnHeadersHeight = 40;
            this.GrdSLoanExemption.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSLoanExemption.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.EmployeeCode,
            this.EmployeeName,
            this.SLoanRequestNo,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSLoanExemption.GridColor = System.Drawing.Color.Black;
            this.GrdSLoanExemption.Location = new System.Drawing.Point(48, 70);
            this.GrdSLoanExemption.Name = "GrdSLoanExemption";
            this.GrdSLoanExemption.RowHeadersWidth = 70;
            this.GrdSLoanExemption.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSLoanExemption.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSLoanExemption.Size = new System.Drawing.Size(779, 362);
            this.GrdSLoanExemption.TabIndex = 2;
            this.GrdSLoanExemption.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSLoanExemption_CellContentClick);
            this.GrdSLoanExemption.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSLoanExemption_RowsAdded);
            this.GrdSLoanExemption.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSLoanExemption_RowsRemoved);
            // 
            // EmployeeCode
            // 
            this.EmployeeCode.HeaderText = "Employee Code";
            this.EmployeeCode.Name = "EmployeeCode";
            this.EmployeeCode.ReadOnly = true;
            this.EmployeeCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeCode.Width = 150;
            // 
            // EmployeeName
            // 
            this.EmployeeName.HeaderText = "Employee Name";
            this.EmployeeName.Name = "EmployeeName";
            this.EmployeeName.ReadOnly = true;
            this.EmployeeName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeName.Width = 300;
            // 
            // SLoanRequestNo
            // 
            this.SLoanRequestNo.HeaderText = "Loan Request No";
            this.SLoanRequestNo.Name = "SLoanRequestNo";
            this.SLoanRequestNo.ReadOnly = true;
            this.SLoanRequestNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.SLoanRequestNo.Width = 150;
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
            // FrmLoanExemption
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(878, 466);
            this.Controls.Add(this.TpLoanSplitUp);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLoanExemption";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Loan Exemption";
            this.Activated += new System.EventHandler(this.FrmLoanExemption_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLoanSplitUp_FormClosing);
            this.Load += new System.EventHandler(this.FrmLoanSplitUp_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLoanSplitUp_KeyPress);
            this.TpLoanSplitUp.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanExemption)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSLoanExemption)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private DataGridViewEx GrdLoanExemption;
        private System.Windows.Forms.TabControl TpLoanSplitUp;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.TextBox TxtSEmployeeName;
        private System.Windows.Forms.Label LblSEmployeeName;
        private System.Windows.Forms.TextBox TxtSEmployeeCode;
        private System.Windows.Forms.Label LblSHelp;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdSLoanExemption;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName;
        private System.Windows.Forms.DataGridViewTextBoxColumn SLoanRequestNo;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanRequestNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanRequestDate;
        private TNumEditDataGridViewColumn ALoanAmount;
        private TNumEditDataGridViewColumn BalanceAmount;
        private TNumEditDataGridViewColumn ExemptionAmount;
        private System.Windows.Forms.DataGridViewTextBoxColumn Remarks;
    }
}