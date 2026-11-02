namespace SWOT_MFG
{
    partial class FrmLoanSplitUp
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLoanSplitUp));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            this.LblEmployeeCode = new System.Windows.Forms.Label();
            this.LblEmployeeName = new System.Windows.Forms.Label();
            this.TxtEmployeeCode = new System.Windows.Forms.TextBox();
            this.TxtEmployeeName = new System.Windows.Forms.TextBox();
            this.TpLoanSplitUp = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.LblEffectiveDate = new System.Windows.Forms.Label();
            this.TxtEffectiveDate = new System.Windows.Forms.TextBox();
            this.LblDate = new System.Windows.Forms.Label();
            this.LblS6 = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.TxtEMI = new System.Windows.Forms.TextBox();
            this.LblEMI = new System.Windows.Forms.Label();
            this.TxtTotal = new System.Windows.Forms.TextBox();
            this.LblTotal = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.LblS2 = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.GrdLoanSplitUp = new SWOT_MFG.DataGridViewEx();
            this.GrpPayment = new System.Windows.Forms.GroupBox();
            this.BtnOk = new System.Windows.Forms.Button();
            this.BtnCancel2 = new System.Windows.Forms.Button();
            this.RdBtnCashPay = new System.Windows.Forms.RadioButton();
            this.RdBtnBankPay = new System.Windows.Forms.RadioButton();
            this.Edit = new System.Windows.Forms.TabPage();
            this.FlxSLoanSplitUp = new C1.Win.C1FlexGrid.C1FlexGrid();
            this.GrdSLoanSplitUp = new SWOT_MFG.DataGridViewEx();
            this.EmployeeCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.SLoanRequestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LoanAmount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.LblSHelp = new System.Windows.Forms.Label();
            this.LblSEmployeeName = new System.Windows.Forms.Label();
            this.TxtSEmployeeCode = new System.Windows.Forms.TextBox();
            this.LoanRequestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LoanRequestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LoanDescription = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Amount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.EMI = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.VoucherNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Voucher = new System.Windows.Forms.DataGridViewButtonColumn();
            this.TpLoanSplitUp.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanSplitUp)).BeginInit();
            this.GrpPayment.SuspendLayout();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSLoanSplitUp)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSLoanSplitUp)).BeginInit();
            this.SuspendLayout();
            // 
            // LblEmployeeCode
            // 
            this.LblEmployeeCode.AutoSize = true;
            this.LblEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmployeeCode.Location = new System.Drawing.Point(10, 13);
            this.LblEmployeeCode.Name = "LblEmployeeCode";
            this.LblEmployeeCode.Size = new System.Drawing.Size(100, 15);
            this.LblEmployeeCode.TabIndex = 27;
            this.LblEmployeeCode.Text = "Employee Code :";
            // 
            // LblEmployeeName
            // 
            this.LblEmployeeName.AutoSize = true;
            this.LblEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmployeeName.Location = new System.Drawing.Point(537, 14);
            this.LblEmployeeName.Name = "LblEmployeeName";
            this.LblEmployeeName.Size = new System.Drawing.Size(105, 15);
            this.LblEmployeeName.TabIndex = 28;
            this.LblEmployeeName.Text = "Employee Name :";
            // 
            // TxtEmployeeCode
            // 
            this.TxtEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEmployeeCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEmployeeCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeCode.Location = new System.Drawing.Point(114, 13);
            this.TxtEmployeeCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmployeeCode.MaxLength = 100;
            this.TxtEmployeeCode.Name = "TxtEmployeeCode";
            this.TxtEmployeeCode.Size = new System.Drawing.Size(110, 21);
            this.TxtEmployeeCode.TabIndex = 0;
            this.TxtEmployeeCode.Tag = "S Employee Code";
            this.TxtEmployeeCode.TextChanged += new System.EventHandler(this.TxtEmployeeCode_TextChanged);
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
            this.TxtEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEmployeeName.Location = new System.Drawing.Point(646, 14);
            this.TxtEmployeeName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEmployeeName.MaxLength = 100;
            this.TxtEmployeeName.Name = "TxtEmployeeName";
            this.TxtEmployeeName.Size = new System.Drawing.Size(175, 21);
            this.TxtEmployeeName.TabIndex = 1;
            this.TxtEmployeeName.Tag = "S Employee Name";
            // 
            // TpLoanSplitUp
            // 
            this.TpLoanSplitUp.Controls.Add(this.Add);
            this.TpLoanSplitUp.Controls.Add(this.Edit);
            this.TpLoanSplitUp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TpLoanSplitUp.Location = new System.Drawing.Point(0, 2);
            this.TpLoanSplitUp.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TpLoanSplitUp.Name = "TpLoanSplitUp";
            this.TpLoanSplitUp.SelectedIndex = 0;
            this.TpLoanSplitUp.Size = new System.Drawing.Size(859, 535);
            this.TpLoanSplitUp.TabIndex = 0;
            this.TpLoanSplitUp.SelectedIndexChanged += new System.EventHandler(this.TpLoanSplitUp_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.DTP5);
            this.Add.Controls.Add(this.LblEffectiveDate);
            this.Add.Controls.Add(this.TxtEffectiveDate);
            this.Add.Controls.Add(this.LblDate);
            this.Add.Controls.Add(this.LblS6);
            this.Add.Controls.Add(this.LblDeleteRow);
            this.Add.Controls.Add(this.TxtEMI);
            this.Add.Controls.Add(this.LblEMI);
            this.Add.Controls.Add(this.TxtTotal);
            this.Add.Controls.Add(this.LblTotal);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.LblS2);
            this.Add.Controls.Add(this.LblHelp);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.TxtEmployeeName);
            this.Add.Controls.Add(this.LblEmployeeName);
            this.Add.Controls.Add(this.TxtEmployeeCode);
            this.Add.Controls.Add(this.GrdLoanSplitUp);
            this.Add.Controls.Add(this.LblEmployeeCode);
            this.Add.Controls.Add(this.GrpPayment);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(851, 507);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(474, 16);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(18, 21);
            this.DTP5.TabIndex = 57;
            this.DTP5.ValueChanged += new System.EventHandler(this.DTP5_ValueChanged);
            // 
            // LblEffectiveDate
            // 
            this.LblEffectiveDate.AutoSize = true;
            this.LblEffectiveDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEffectiveDate.Location = new System.Drawing.Point(291, 19);
            this.LblEffectiveDate.Name = "LblEffectiveDate";
            this.LblEffectiveDate.Size = new System.Drawing.Size(87, 15);
            this.LblEffectiveDate.TabIndex = 60;
            this.LblEffectiveDate.Text = "Effective Date :";
            // 
            // TxtEffectiveDate
            // 
            this.TxtEffectiveDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEffectiveDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEffectiveDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEffectiveDate.Location = new System.Drawing.Point(382, 16);
            this.TxtEffectiveDate.MaxLength = 10;
            this.TxtEffectiveDate.Name = "TxtEffectiveDate";
            this.TxtEffectiveDate.Size = new System.Drawing.Size(110, 21);
            this.TxtEffectiveDate.TabIndex = 56;
            this.TxtEffectiveDate.Tag = "D Date Of Birth";
            this.TxtEffectiveDate.Enter += new System.EventHandler(this.TxtEffectiveDate_Enter);
            this.TxtEffectiveDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtEffectiveDate_KeyPress);
            this.TxtEffectiveDate.Leave += new System.EventHandler(this.TxtEffectiveDate_Leave);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.Color.Blue;
            this.LblDate.Location = new System.Drawing.Point(386, 40);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(77, 15);
            this.LblDate.TabIndex = 58;
            this.LblDate.Text = "(dd/MM/yyyy)";
            this.LblDate.Visible = false;
            // 
            // LblS6
            // 
            this.LblS6.AutoSize = true;
            this.LblS6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS6.ForeColor = System.Drawing.Color.Blue;
            this.LblS6.Location = new System.Drawing.Point(445, 21);
            this.LblS6.Name = "LblS6";
            this.LblS6.Size = new System.Drawing.Size(12, 15);
            this.LblS6.TabIndex = 59;
            this.LblS6.Text = "*";
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(690, 45);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(143, 15);
            this.LblDeleteRow.TabIndex = 46;
            this.LblDeleteRow.Text = "Press F2 For Delete Row";
            this.LblDeleteRow.Visible = false;
            // 
            // TxtEMI
            // 
            this.TxtEMI.BackColor = System.Drawing.SystemColors.Window;
            this.TxtEMI.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtEMI.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtEMI.Location = new System.Drawing.Point(567, 440);
            this.TxtEMI.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtEMI.MaxLength = 100;
            this.TxtEMI.Name = "TxtEMI";
            this.TxtEMI.ReadOnly = true;
            this.TxtEMI.Size = new System.Drawing.Size(110, 21);
            this.TxtEMI.TabIndex = 3;
            this.TxtEMI.Tag = "";
            // 
            // LblEMI
            // 
            this.LblEMI.AutoSize = true;
            this.LblEMI.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEMI.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEMI.Location = new System.Drawing.Point(530, 440);
            this.LblEMI.Name = "LblEMI";
            this.LblEMI.Size = new System.Drawing.Size(35, 15);
            this.LblEMI.TabIndex = 44;
            this.LblEMI.Text = "EMI :";
            // 
            // TxtTotal
            // 
            this.TxtTotal.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTotal.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotal.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotal.Location = new System.Drawing.Point(725, 440);
            this.TxtTotal.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTotal.MaxLength = 100;
            this.TxtTotal.Name = "TxtTotal";
            this.TxtTotal.ReadOnly = true;
            this.TxtTotal.Size = new System.Drawing.Size(110, 21);
            this.TxtTotal.TabIndex = 4;
            this.TxtTotal.Tag = "";
            // 
            // LblTotal
            // 
            this.LblTotal.AutoSize = true;
            this.LblTotal.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTotal.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTotal.Location = new System.Drawing.Point(681, 440);
            this.LblTotal.Name = "LblTotal";
            this.LblTotal.Size = new System.Drawing.Size(40, 15);
            this.LblTotal.TabIndex = 42;
            this.LblTotal.Text = "Total :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(327, 466);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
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
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(727, 486);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 41;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(427, 466);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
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
            this.LblS2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(824, 16);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(12, 15);
            this.LblS2.TabIndex = 38;
            this.LblS2.Text = "*";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(115, 39);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 37;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(227, 15);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 33;
            this.LblS1.Text = "*";
            // 
            // GrdLoanSplitUp
            // 
            this.GrdLoanSplitUp.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLoanSplitUp.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdLoanSplitUp.ColumnHeadersHeight = 40;
            this.GrdLoanSplitUp.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLoanSplitUp.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.LoanRequestNo,
            this.LoanRequestDate,
            this.LoanDescription,
            this.Amount,
            this.EMI,
            this.VoucherNo,
            this.Voucher});
            this.GrdLoanSplitUp.GridColor = System.Drawing.Color.Black;
            this.GrdLoanSplitUp.Location = new System.Drawing.Point(30, 65);
            this.GrdLoanSplitUp.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdLoanSplitUp.Name = "GrdLoanSplitUp";
            this.GrdLoanSplitUp.RowHeadersWidth = 70;
            this.GrdLoanSplitUp.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLoanSplitUp.Size = new System.Drawing.Size(794, 366);
            this.GrdLoanSplitUp.TabIndex = 2;
            this.GrdLoanSplitUp.Tag = "";
            this.GrdLoanSplitUp.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLoanSplitUp_CellContentClick);
            this.GrdLoanSplitUp.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLoanSplitUp_CellEnter);
            this.GrdLoanSplitUp.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdLoanSplitUp_CellLeave);
            this.GrdLoanSplitUp.RowPrePaint += new System.Windows.Forms.DataGridViewRowPrePaintEventHandler(this.GrdLoanSplitUp_RowPrePaint);
            this.GrdLoanSplitUp.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLoanSplitUp_RowsAdded);
            this.GrdLoanSplitUp.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdLoanSplitUp_KeyDown);
            // 
            // GrpPayment
            // 
            this.GrpPayment.Controls.Add(this.BtnOk);
            this.GrpPayment.Controls.Add(this.BtnCancel2);
            this.GrpPayment.Controls.Add(this.RdBtnCashPay);
            this.GrpPayment.Controls.Add(this.RdBtnBankPay);
            this.GrpPayment.Location = new System.Drawing.Point(166, 65);
            this.GrpPayment.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpPayment.Name = "GrpPayment";
            this.GrpPayment.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpPayment.Size = new System.Drawing.Size(496, 212);
            this.GrpPayment.TabIndex = 47;
            this.GrpPayment.TabStop = false;
            this.GrpPayment.Text = "Payment Type";
            this.GrpPayment.Visible = false;
            // 
            // BtnOk
            // 
            this.BtnOk.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnOk.BackgroundImage")));
            this.BtnOk.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnOk.ForeColor = System.Drawing.Color.White;
            this.BtnOk.Location = new System.Drawing.Point(160, 122);
            this.BtnOk.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnOk.Name = "BtnOk";
            this.BtnOk.Size = new System.Drawing.Size(88, 28);
            this.BtnOk.TabIndex = 7;
            this.BtnOk.Text = "&Ok";
            this.BtnOk.UseVisualStyleBackColor = true;
            this.BtnOk.Click += new System.EventHandler(this.BtnOk_Click);
            // 
            // BtnCancel2
            // 
            this.BtnCancel2.BackColor = System.Drawing.Color.White;
            this.BtnCancel2.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel2.BackgroundImage")));
            this.BtnCancel2.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel2.ForeColor = System.Drawing.Color.White;
            this.BtnCancel2.Location = new System.Drawing.Point(248, 122);
            this.BtnCancel2.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel2.Name = "BtnCancel2";
            this.BtnCancel2.Size = new System.Drawing.Size(88, 28);
            this.BtnCancel2.TabIndex = 8;
            this.BtnCancel2.Text = "&Cancel";
            this.BtnCancel2.UseVisualStyleBackColor = false;
            this.BtnCancel2.Click += new System.EventHandler(this.BtnCancel2_Click);
            // 
            // RdBtnCashPay
            // 
            this.RdBtnCashPay.AutoSize = true;
            this.RdBtnCashPay.Location = new System.Drawing.Point(287, 54);
            this.RdBtnCashPay.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.RdBtnCashPay.Name = "RdBtnCashPay";
            this.RdBtnCashPay.Size = new System.Drawing.Size(104, 19);
            this.RdBtnCashPay.TabIndex = 1;
            this.RdBtnCashPay.Text = "Cash Payment";
            this.RdBtnCashPay.UseVisualStyleBackColor = true;
            // 
            // RdBtnBankPay
            // 
            this.RdBtnBankPay.AutoSize = true;
            this.RdBtnBankPay.Checked = true;
            this.RdBtnBankPay.Location = new System.Drawing.Point(109, 54);
            this.RdBtnBankPay.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.RdBtnBankPay.Name = "RdBtnBankPay";
            this.RdBtnBankPay.Size = new System.Drawing.Size(104, 19);
            this.RdBtnBankPay.TabIndex = 0;
            this.RdBtnBankPay.TabStop = true;
            this.RdBtnBankPay.Text = "Bank Payment";
            this.RdBtnBankPay.UseVisualStyleBackColor = true;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.FlxSLoanSplitUp);
            this.Edit.Controls.Add(this.GrdSLoanSplitUp);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.LblSHelp);
            this.Edit.Controls.Add(this.LblSEmployeeName);
            this.Edit.Controls.Add(this.TxtSEmployeeCode);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(851, 507);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // FlxSLoanSplitUp
            // 
            this.FlxSLoanSplitUp.AllowDragging = C1.Win.C1FlexGrid.AllowDraggingEnum.None;
            this.FlxSLoanSplitUp.AllowEditing = false;
            this.FlxSLoanSplitUp.AllowFiltering = true;
            this.FlxSLoanSplitUp.AllowSorting = C1.Win.C1FlexGrid.AllowSortingEnum.MultiColumn;
            this.FlxSLoanSplitUp.ColumnInfo = resources.GetString("FlxSLoanSplitUp.ColumnInfo");
            this.FlxSLoanSplitUp.Font = new System.Drawing.Font("Microsoft Sans Serif", 8.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FlxSLoanSplitUp.HighLight = C1.Win.C1FlexGrid.HighLightEnum.Never;
            this.FlxSLoanSplitUp.IgnoreDiacritics = true;
            this.FlxSLoanSplitUp.KeyActionEnter = C1.Win.C1FlexGrid.KeyActionEnum.None;
            this.FlxSLoanSplitUp.KeyActionTab = C1.Win.C1FlexGrid.KeyActionEnum.MoveAcrossOut;
            this.FlxSLoanSplitUp.Location = new System.Drawing.Point(25, 65);
            this.FlxSLoanSplitUp.Name = "FlxSLoanSplitUp";
            this.FlxSLoanSplitUp.Rows.Count = 2;
            this.FlxSLoanSplitUp.Rows.DefaultSize = 20;
            this.FlxSLoanSplitUp.Size = new System.Drawing.Size(796, 401);
            this.FlxSLoanSplitUp.SubtotalPosition = C1.Win.C1FlexGrid.SubtotalPositionEnum.BelowData;
            this.FlxSLoanSplitUp.TabIndex = 94;
            this.FlxSLoanSplitUp.Tag = "";
            this.FlxSLoanSplitUp.MouseClick += new System.Windows.Forms.MouseEventHandler(this.FlxSLoanSplitUp_MouseClick);
            // 
            // GrdSLoanSplitUp
            // 
            this.GrdSLoanSplitUp.BackgroundColor = System.Drawing.Color.White;
            this.GrdSLoanSplitUp.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle5.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle5.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle5.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle5.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle5.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSLoanSplitUp.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle5;
            this.GrdSLoanSplitUp.ColumnHeadersHeight = 40;
            this.GrdSLoanSplitUp.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSLoanSplitUp.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.EmployeeCode,
            this.EmployeeName,
            this.SLoanRequestNo,
            this.LoanAmount,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSLoanSplitUp.GridColor = System.Drawing.Color.Black;
            this.GrdSLoanSplitUp.Location = new System.Drawing.Point(25, 65);
            this.GrdSLoanSplitUp.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSLoanSplitUp.Name = "GrdSLoanSplitUp";
            this.GrdSLoanSplitUp.RowHeadersWidth = 70;
            this.GrdSLoanSplitUp.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSLoanSplitUp.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSLoanSplitUp.Size = new System.Drawing.Size(783, 108);
            this.GrdSLoanSplitUp.TabIndex = 2;
            this.GrdSLoanSplitUp.Visible = false;
            this.GrdSLoanSplitUp.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSLoanSplitUp_CellContentClick);
            this.GrdSLoanSplitUp.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSLoanSplitUp_RowsAdded);
            this.GrdSLoanSplitUp.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSLoanSplitUp_RowsRemoved);
            // 
            // EmployeeCode
            // 
            this.EmployeeCode.HeaderText = "Employee Code";
            this.EmployeeCode.Name = "EmployeeCode";
            this.EmployeeCode.ReadOnly = true;
            this.EmployeeCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeCode.Width = 120;
            // 
            // EmployeeName
            // 
            this.EmployeeName.HeaderText = "Employee Name";
            this.EmployeeName.Name = "EmployeeName";
            this.EmployeeName.ReadOnly = true;
            this.EmployeeName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeName.Width = 200;
            // 
            // SLoanRequestNo
            // 
            this.SLoanRequestNo.HeaderText = "Loan Request No";
            this.SLoanRequestNo.Name = "SLoanRequestNo";
            this.SLoanRequestNo.ReadOnly = true;
            this.SLoanRequestNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.SLoanRequestNo.Width = 150;
            // 
            // LoanAmount
            // 
            this.LoanAmount.DecimalLength = 2;
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle6.Format = "F2";
            this.LoanAmount.DefaultCellStyle = dataGridViewCellStyle6;
            this.LoanAmount.HeaderText = "Loan Amount";
            this.LoanAmount.Name = "LoanAmount";
            this.LoanAmount.ReadOnly = true;
            this.LoanAmount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanAmount.Width = 125;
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
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(627, 9);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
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
            this.LblSHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblSHelp.Location = new System.Drawing.Point(277, 18);
            this.LblSHelp.Name = "LblSHelp";
            this.LblSHelp.Size = new System.Drawing.Size(105, 15);
            this.LblSHelp.TabIndex = 38;
            this.LblSHelp.Text = "Press F1 For Help";
            this.LblSHelp.Visible = false;
            // 
            // LblSEmployeeName
            // 
            this.LblSEmployeeName.AutoSize = true;
            this.LblSEmployeeName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSEmployeeName.Location = new System.Drawing.Point(61, 16);
            this.LblSEmployeeName.Name = "LblSEmployeeName";
            this.LblSEmployeeName.Size = new System.Drawing.Size(100, 15);
            this.LblSEmployeeName.TabIndex = 32;
            this.LblSEmployeeName.Text = "Employee Code :";
            this.LblSEmployeeName.Visible = false;
            // 
            // TxtSEmployeeCode
            // 
            this.TxtSEmployeeCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSEmployeeCode.Location = new System.Drawing.Point(164, 16);
            this.TxtSEmployeeCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSEmployeeCode.MaxLength = 100;
            this.TxtSEmployeeCode.Name = "TxtSEmployeeCode";
            this.TxtSEmployeeCode.ReadOnly = true;
            this.TxtSEmployeeCode.Size = new System.Drawing.Size(110, 21);
            this.TxtSEmployeeCode.TabIndex = 33;
            this.TxtSEmployeeCode.Tag = "";
            this.TxtSEmployeeCode.Visible = false;
            this.TxtSEmployeeCode.TextChanged += new System.EventHandler(this.TxtSEmployeeCode_TextChanged);
            this.TxtSEmployeeCode.DoubleClick += new System.EventHandler(this.TxtSEmployeeName_DoubleClick);
            this.TxtSEmployeeCode.Enter += new System.EventHandler(this.TxtSEmployeeName_Enter);
            this.TxtSEmployeeCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSEmployeeName_KeyDown);
            this.TxtSEmployeeCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSEmployeeName_KeyPress);
            this.TxtSEmployeeCode.Leave += new System.EventHandler(this.TxtSEmployeeName_Leave);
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
            this.LoanRequestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanRequestDate.Width = 125;
            // 
            // LoanDescription
            // 
            this.LoanDescription.HeaderText = "Loan Description";
            this.LoanDescription.Name = "LoanDescription";
            this.LoanDescription.ReadOnly = true;
            this.LoanDescription.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LoanDescription.Width = 200;
            // 
            // Amount
            // 
            this.Amount.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.Amount.DefaultCellStyle = dataGridViewCellStyle2;
            this.Amount.HeaderText = "Amount";
            this.Amount.Name = "Amount";
            this.Amount.ReadOnly = true;
            this.Amount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Amount.Width = 125;
            // 
            // EMI
            // 
            this.EMI.DecimalLength = 2;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.EMI.DefaultCellStyle = dataGridViewCellStyle3;
            this.EMI.HeaderText = "EMI";
            this.EMI.Name = "EMI";
            this.EMI.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EMI.Width = 125;
            // 
            // VoucherNo
            // 
            this.VoucherNo.HeaderText = "Voucher No";
            this.VoucherNo.Name = "VoucherNo";
            this.VoucherNo.ReadOnly = true;
            this.VoucherNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.VoucherNo.Visible = false;
            this.VoucherNo.Width = 150;
            // 
            // Voucher
            // 
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle4.NullValue = "Click";
            this.Voucher.DefaultCellStyle = dataGridViewCellStyle4;
            this.Voucher.HeaderText = "Voucher";
            this.Voucher.Name = "Voucher";
            this.Voucher.Text = "Click";
            this.Voucher.Visible = false;
            this.Voucher.Width = 150;
            // 
            // FrmLoanSplitUp
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(857, 532);
            this.Controls.Add(this.TpLoanSplitUp);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLoanSplitUp";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Loan SplitUp";
            this.Activated += new System.EventHandler(this.FrmLoanSplitUp_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLoanSplitUp_FormClosing);
            this.Load += new System.EventHandler(this.FrmLoanSplitUp_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLoanSplitUp_KeyPress);
            this.TpLoanSplitUp.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLoanSplitUp)).EndInit();
            this.GrpPayment.ResumeLayout(false);
            this.GrpPayment.PerformLayout();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.FlxSLoanSplitUp)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSLoanSplitUp)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.Label LblEmployeeCode;
        private System.Windows.Forms.Label LblEmployeeName;
        private System.Windows.Forms.TextBox TxtEmployeeCode;
        private System.Windows.Forms.TextBox TxtEmployeeName;
        private DataGridViewEx GrdLoanSplitUp;
        private System.Windows.Forms.TabControl TpLoanSplitUp;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Label LblHelp;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Label LblSEmployeeName;
        private System.Windows.Forms.TextBox TxtSEmployeeCode;
        private System.Windows.Forms.Label LblSHelp;
        private System.Windows.Forms.Button BtnShowAll;
        private DataGridViewEx GrdSLoanSplitUp;
        private System.Windows.Forms.TextBox TxtEMI;
        private System.Windows.Forms.Label LblEMI;
        private System.Windows.Forms.TextBox TxtTotal;
        private System.Windows.Forms.Label LblTotal;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.GroupBox GrpPayment;
        private System.Windows.Forms.RadioButton RdBtnCashPay;
        private System.Windows.Forms.RadioButton RdBtnBankPay;
        private System.Windows.Forms.Button BtnOk;
        private System.Windows.Forms.Button BtnCancel2;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName;
        private System.Windows.Forms.DataGridViewTextBoxColumn SLoanRequestNo;
        private TNumEditDataGridViewColumn LoanAmount;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.Label LblEffectiveDate;
        private System.Windows.Forms.TextBox TxtEffectiveDate;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.Label LblS6;
        private C1.Win.C1FlexGrid.C1FlexGrid FlxSLoanSplitUp;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanRequestNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanRequestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn LoanDescription;
        private TNumEditDataGridViewColumn Amount;
        private TNumEditDataGridViewColumn EMI;
        private System.Windows.Forms.DataGridViewTextBoxColumn VoucherNo;
        private System.Windows.Forms.DataGridViewButtonColumn Voucher;
    }
}