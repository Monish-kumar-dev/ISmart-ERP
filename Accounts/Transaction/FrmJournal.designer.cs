namespace SWOT_MFG
{
    partial class FrmJournal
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmJournal));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            this.TxtVoucherNo = new System.Windows.Forms.TextBox();
            this.LblVocherNo = new System.Windows.Forms.Label();
            this.TxtVoucherDate = new System.Windows.Forms.TextBox();
            this.LblVocherDate = new System.Windows.Forms.Label();
            this.TbJournal = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtCancelReason = new System.Windows.Forms.TextBox();
            this.LblReason = new System.Windows.Forms.Label();
            this.ChkCancel = new System.Windows.Forms.CheckBox();
            this.label1 = new System.Windows.Forms.Label();
            this.txtDiffrence = new System.Windows.Forms.TextBox();
            this.txtCreditTotal = new System.Windows.Forms.TextBox();
            this.txtDebitTotal = new System.Windows.Forms.TextBox();
            this.txtCodeGen = new System.Windows.Forms.TextBox();
            this.LblGrdF1Help = new System.Windows.Forms.Label();
            this.TxtNarration = new System.Windows.Forms.TextBox();
            this.LblNarration = new System.Windows.Forms.Label();
            this.GrdJournal = new SWOT_MFG.DataGridViewEx();
            this.ByTo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AccountCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AccountName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Debit = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Credit = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column1 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.label6 = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.lblrow = new System.Windows.Forms.Label();
            this.LblRowInsert = new System.Windows.Forms.Label();
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.TxtAccountYear = new System.Windows.Forms.TextBox();
            this.Edit = new System.Windows.Forms.TabPage();
            this.LblSDate = new System.Windows.Forms.Label();
            this.DTP4 = new System.Windows.Forms.DateTimePicker();
            this.DTP3 = new System.Windows.Forms.DateTimePicker();
            this.TxtTo = new System.Windows.Forms.TextBox();
            this.TxtFrom = new System.Windows.Forms.TextBox();
            this.LblTo = new System.Windows.Forms.Label();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblSVoucherNo = new System.Windows.Forms.Label();
            this.LblEditF1 = new System.Windows.Forms.Label();
            this.TxtSVoucherNo = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrdSJournal = new SWOT_MFG.DataGridViewEx();
            this.LeaveRequestNio = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveRequestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Amount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.LeaveRquestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveRquestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveFrom = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveTo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TbJournal.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdJournal)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSJournal)).BeginInit();
            this.SuspendLayout();
            // 
            // TxtVoucherNo
            // 
            this.TxtVoucherNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtVoucherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVoucherNo.Location = new System.Drawing.Point(218, 11);
            this.TxtVoucherNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtVoucherNo.MaxLength = 50;
            this.TxtVoucherNo.Name = "TxtVoucherNo";
            this.TxtVoucherNo.ReadOnly = true;
            this.TxtVoucherNo.Size = new System.Drawing.Size(66, 21);
            this.TxtVoucherNo.TabIndex = 0;
            this.TxtVoucherNo.Tag = "";
            // 
            // LblVocherNo
            // 
            this.LblVocherNo.AutoSize = true;
            this.LblVocherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblVocherNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblVocherNo.Location = new System.Drawing.Point(76, 12);
            this.LblVocherNo.Name = "LblVocherNo";
            this.LblVocherNo.Size = new System.Drawing.Size(77, 15);
            this.LblVocherNo.TabIndex = 17;
            this.LblVocherNo.Text = "Voucher No :";
            // 
            // TxtVoucherDate
            // 
            this.TxtVoucherDate.BackColor = System.Drawing.SystemColors.Window;
            this.TxtVoucherDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVoucherDate.Location = new System.Drawing.Point(586, 14);
            this.TxtVoucherDate.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtVoucherDate.MaxLength = 100;
            this.TxtVoucherDate.Name = "TxtVoucherDate";
            this.TxtVoucherDate.ReadOnly = true;
            this.TxtVoucherDate.Size = new System.Drawing.Size(88, 21);
            this.TxtVoucherDate.TabIndex = 2;
            this.TxtVoucherDate.Tag = "";
            this.TxtVoucherDate.Validated += new System.EventHandler(this.TxtVoucherDate_Validated);
            // 
            // LblVocherDate
            // 
            this.LblVocherDate.AutoSize = true;
            this.LblVocherDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblVocherDate.Location = new System.Drawing.Point(494, 17);
            this.LblVocherDate.Name = "LblVocherDate";
            this.LblVocherDate.Size = new System.Drawing.Size(87, 15);
            this.LblVocherDate.TabIndex = 18;
            this.LblVocherDate.Text = "Voucher Date :";
            // 
            // TbJournal
            // 
            this.TbJournal.Controls.Add(this.Add);
            this.TbJournal.Controls.Add(this.Edit);
            this.TbJournal.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TbJournal.Location = new System.Drawing.Point(-4, -3);
            this.TbJournal.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TbJournal.Name = "TbJournal";
            this.TbJournal.SelectedIndex = 0;
            this.TbJournal.Size = new System.Drawing.Size(727, 430);
            this.TbJournal.TabIndex = 0;
            this.TbJournal.SelectedIndexChanged += new System.EventHandler(this.TbJournal_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.TxtCancelReason);
            this.Add.Controls.Add(this.LblReason);
            this.Add.Controls.Add(this.ChkCancel);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.txtDiffrence);
            this.Add.Controls.Add(this.txtCreditTotal);
            this.Add.Controls.Add(this.txtDebitTotal);
            this.Add.Controls.Add(this.txtCodeGen);
            this.Add.Controls.Add(this.LblGrdF1Help);
            this.Add.Controls.Add(this.TxtNarration);
            this.Add.Controls.Add(this.LblNarration);
            this.Add.Controls.Add(this.GrdJournal);
            this.Add.Controls.Add(this.label6);
            this.Add.Controls.Add(this.LblS1);
            this.Add.Controls.Add(this.lblrow);
            this.Add.Controls.Add(this.LblRowInsert);
            this.Add.Controls.Add(this.DTP1);
            this.Add.Controls.Add(this.LblMandatory);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.TxtAccountYear);
            this.Add.Controls.Add(this.LblVocherNo);
            this.Add.Controls.Add(this.LblVocherDate);
            this.Add.Controls.Add(this.TxtVoucherNo);
            this.Add.Controls.Add(this.TxtVoucherDate);
            this.Add.Location = new System.Drawing.Point(4, 24);
            this.Add.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Add.Size = new System.Drawing.Size(719, 402);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // TxtCancelReason
            // 
            this.TxtCancelReason.BackColor = System.Drawing.SystemColors.Window;
            this.TxtCancelReason.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtCancelReason.Location = new System.Drawing.Point(156, 41);
            this.TxtCancelReason.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtCancelReason.MaxLength = 200;
            this.TxtCancelReason.Name = "TxtCancelReason";
            this.TxtCancelReason.Size = new System.Drawing.Size(276, 21);
            this.TxtCancelReason.TabIndex = 113;
            this.TxtCancelReason.Tag = "";
            // 
            // LblReason
            // 
            this.LblReason.AutoSize = true;
            this.LblReason.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblReason.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblReason.Location = new System.Drawing.Point(97, 41);
            this.LblReason.Name = "LblReason";
            this.LblReason.Size = new System.Drawing.Size(56, 15);
            this.LblReason.TabIndex = 114;
            this.LblReason.Text = "Reason :";
            // 
            // ChkCancel
            // 
            this.ChkCancel.AutoSize = true;
            this.ChkCancel.CheckAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.ChkCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkCancel.Location = new System.Drawing.Point(28, 42);
            this.ChkCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.ChkCancel.Name = "ChkCancel";
            this.ChkCancel.Size = new System.Drawing.Size(64, 19);
            this.ChkCancel.TabIndex = 112;
            this.ChkCancel.Text = "Cancel";
            this.ChkCancel.UseVisualStyleBackColor = true;
            this.ChkCancel.CheckedChanged += new System.EventHandler(this.ChkCancel_CheckedChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.SystemColors.ControlText;
            this.label1.Location = new System.Drawing.Point(399, 294);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(40, 15);
            this.label1.TabIndex = 97;
            this.label1.Text = "Total :";
            // 
            // txtDiffrence
            // 
            this.txtDiffrence.BackColor = System.Drawing.Color.White;
            this.txtDiffrence.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtDiffrence.Location = new System.Drawing.Point(616, 294);
            this.txtDiffrence.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtDiffrence.Name = "txtDiffrence";
            this.txtDiffrence.ReadOnly = true;
            this.txtDiffrence.Size = new System.Drawing.Size(86, 21);
            this.txtDiffrence.TabIndex = 96;
            this.txtDiffrence.Tag = "S Vocher No";
            // 
            // txtCreditTotal
            // 
            this.txtCreditTotal.BackColor = System.Drawing.Color.White;
            this.txtCreditTotal.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCreditTotal.Location = new System.Drawing.Point(529, 294);
            this.txtCreditTotal.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtCreditTotal.Name = "txtCreditTotal";
            this.txtCreditTotal.ReadOnly = true;
            this.txtCreditTotal.Size = new System.Drawing.Size(86, 21);
            this.txtCreditTotal.TabIndex = 95;
            this.txtCreditTotal.Tag = "S Vocher No";
            // 
            // txtDebitTotal
            // 
            this.txtDebitTotal.BackColor = System.Drawing.Color.White;
            this.txtDebitTotal.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtDebitTotal.Location = new System.Drawing.Point(442, 294);
            this.txtDebitTotal.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtDebitTotal.Name = "txtDebitTotal";
            this.txtDebitTotal.ReadOnly = true;
            this.txtDebitTotal.Size = new System.Drawing.Size(86, 21);
            this.txtDebitTotal.TabIndex = 94;
            this.txtDebitTotal.Tag = "S Vocher No";
            // 
            // txtCodeGen
            // 
            this.txtCodeGen.BackColor = System.Drawing.Color.White;
            this.txtCodeGen.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCodeGen.Location = new System.Drawing.Point(156, 11);
            this.txtCodeGen.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.txtCodeGen.Name = "txtCodeGen";
            this.txtCodeGen.ReadOnly = true;
            this.txtCodeGen.Size = new System.Drawing.Size(63, 21);
            this.txtCodeGen.TabIndex = 93;
            this.txtCodeGen.Tag = "S Vocher No";
            // 
            // LblGrdF1Help
            // 
            this.LblGrdF1Help.AutoSize = true;
            this.LblGrdF1Help.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblGrdF1Help.ForeColor = System.Drawing.Color.Blue;
            this.LblGrdF1Help.Location = new System.Drawing.Point(28, 70);
            this.LblGrdF1Help.Name = "LblGrdF1Help";
            this.LblGrdF1Help.Size = new System.Drawing.Size(105, 15);
            this.LblGrdF1Help.TabIndex = 88;
            this.LblGrdF1Help.Text = "Press F1 For Help";
            this.LblGrdF1Help.Visible = false;
            // 
            // TxtNarration
            // 
            this.TxtNarration.BackColor = System.Drawing.Color.White;
            this.TxtNarration.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtNarration.Location = new System.Drawing.Point(156, 326);
            this.TxtNarration.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtNarration.Name = "TxtNarration";
            this.TxtNarration.Size = new System.Drawing.Size(546, 21);
            this.TxtNarration.TabIndex = 5;
            // 
            // LblNarration
            // 
            this.LblNarration.AutoSize = true;
            this.LblNarration.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblNarration.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblNarration.Location = new System.Drawing.Point(89, 326);
            this.LblNarration.Name = "LblNarration";
            this.LblNarration.Size = new System.Drawing.Size(64, 15);
            this.LblNarration.TabIndex = 81;
            this.LblNarration.Text = "Narration :";
            // 
            // GrdJournal
            // 
            this.GrdJournal.BackgroundColor = System.Drawing.Color.White;
            this.GrdJournal.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdJournal.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdJournal.ColumnHeadersHeight = 40;
            this.GrdJournal.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdJournal.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.ByTo,
            this.AccountCode,
            this.AccountName,
            this.Debit,
            this.Credit,
            this.Column1});
            this.GrdJournal.GridColor = System.Drawing.Color.Black;
            this.GrdJournal.Location = new System.Drawing.Point(13, 88);
            this.GrdJournal.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdJournal.Name = "GrdJournal";
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle7.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle7.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle7.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle7.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle7.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle7.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdJournal.RowHeadersDefaultCellStyle = dataGridViewCellStyle7;
            this.GrdJournal.RowHeadersVisible = false;
            this.GrdJournal.RowHeadersWidth = 50;
            this.GrdJournal.Size = new System.Drawing.Size(693, 197);
            this.GrdJournal.TabIndex = 4;
            this.GrdJournal.Tag = "SSSSSS";
            this.GrdJournal.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdJournal_CellEnter);
            this.GrdJournal.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdJournal_CellLeave);
            this.GrdJournal.CellValidating += new System.Windows.Forms.DataGridViewCellValidatingEventHandler(this.GrdJournal_CellValidating);
            this.GrdJournal.CellValueChanged += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdJournal_CellValueChanged);
            this.GrdJournal.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdJournal_RowsAdded);
            this.GrdJournal.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdJournal_KeyDown);
            this.GrdJournal.Validated += new System.EventHandler(this.GrdJournal_Validated);
            // 
            // ByTo
            // 
            dataGridViewCellStyle2.Format = "F2";
            this.ByTo.DefaultCellStyle = dataGridViewCellStyle2;
            this.ByTo.Frozen = true;
            this.ByTo.HeaderText = "By/To";
            this.ByTo.Name = "ByTo";
            this.ByTo.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.ByTo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ByTo.Width = 80;
            // 
            // AccountCode
            // 
            this.AccountCode.Frozen = true;
            this.AccountCode.HeaderText = "Account Code";
            this.AccountCode.Name = "AccountCode";
            this.AccountCode.ReadOnly = true;
            this.AccountCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // AccountName
            // 
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle3.Format = "F2";
            this.AccountName.DefaultCellStyle = dataGridViewCellStyle3;
            this.AccountName.Frozen = true;
            this.AccountName.HeaderText = "Account Name";
            this.AccountName.Name = "AccountName";
            this.AccountName.ReadOnly = true;
            this.AccountName.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.AccountName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.AccountName.Width = 300;
            // 
            // Debit
            // 
            this.Debit.AllowNegative = false;
            this.Debit.DecimalLength = 2;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.Debit.DefaultCellStyle = dataGridViewCellStyle4;
            this.Debit.Frozen = true;
            this.Debit.HeaderText = "Debit";
            this.Debit.MaxInputLength = 11;
            this.Debit.Name = "Debit";
            this.Debit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Debit.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Credit
            // 
            this.Credit.DecimalLength = 2;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle5.Format = "F2";
            this.Credit.DefaultCellStyle = dataGridViewCellStyle5;
            this.Credit.Frozen = true;
            this.Credit.HeaderText = "Credit";
            this.Credit.Name = "Credit";
            this.Credit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // Column1
            // 
            this.Column1.DecimalLength = 2;
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle6.Format = "F2";
            this.Column1.DefaultCellStyle = dataGridViewCellStyle6;
            this.Column1.HeaderText = "Cost Center";
            this.Column1.Name = "Column1";
            this.Column1.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column1.Visible = false;
            // 
            // label6
            // 
            this.label6.AutoSize = true;
            this.label6.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label6.ForeColor = System.Drawing.Color.Blue;
            this.label6.Location = new System.Drawing.Point(677, 15);
            this.label6.Name = "label6";
            this.label6.Size = new System.Drawing.Size(12, 15);
            this.label6.TabIndex = 79;
            this.label6.Text = "*";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(287, 12);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 77;
            this.LblS1.Text = "*";
            // 
            // lblrow
            // 
            this.lblrow.AutoSize = true;
            this.lblrow.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lblrow.ForeColor = System.Drawing.Color.Blue;
            this.lblrow.Location = new System.Drawing.Point(499, 70);
            this.lblrow.Name = "lblrow";
            this.lblrow.Size = new System.Drawing.Size(139, 15);
            this.lblrow.TabIndex = 76;
            this.lblrow.Text = "Press F2 To Delete Row";
            this.lblrow.Visible = false;
            // 
            // LblRowInsert
            // 
            this.LblRowInsert.AutoSize = true;
            this.LblRowInsert.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblRowInsert.ForeColor = System.Drawing.Color.Blue;
            this.LblRowInsert.Location = new System.Drawing.Point(263, 70);
            this.LblRowInsert.Name = "LblRowInsert";
            this.LblRowInsert.Size = new System.Drawing.Size(133, 15);
            this.LblRowInsert.TabIndex = 75;
            this.LblRowInsert.Text = "Press F3 To Insert Row";
            this.LblRowInsert.Visible = false;
            // 
            // DTP1
            // 
            this.DTP1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Location = new System.Drawing.Point(655, 14);
            this.DTP1.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(18, 21);
            this.DTP1.TabIndex = 3;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            this.DTP1.Leave += new System.EventHandler(this.DTP1_Leave);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(583, 379);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 42;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(259, 360);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 6;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(359, 360);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 7;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // TxtAccountYear
            // 
            this.TxtAccountYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtAccountYear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAccountYear.Location = new System.Drawing.Point(285, 11);
            this.TxtAccountYear.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtAccountYear.MaxLength = 50;
            this.TxtAccountYear.Name = "TxtAccountYear";
            this.TxtAccountYear.ReadOnly = true;
            this.TxtAccountYear.Size = new System.Drawing.Size(62, 21);
            this.TxtAccountYear.TabIndex = 1;
            this.TxtAccountYear.Tag = "";
            this.TxtAccountYear.Visible = false;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.LblSDate);
            this.Edit.Controls.Add(this.DTP4);
            this.Edit.Controls.Add(this.DTP3);
            this.Edit.Controls.Add(this.TxtTo);
            this.Edit.Controls.Add(this.TxtFrom);
            this.Edit.Controls.Add(this.LblTo);
            this.Edit.Controls.Add(this.LblFrom);
            this.Edit.Controls.Add(this.LblSVoucherNo);
            this.Edit.Controls.Add(this.LblEditF1);
            this.Edit.Controls.Add(this.TxtSVoucherNo);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Controls.Add(this.GrdSJournal);
            this.Edit.Location = new System.Drawing.Point(4, 24);
            this.Edit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.Edit.Size = new System.Drawing.Size(719, 402);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // LblSDate
            // 
            this.LblSDate.AutoSize = true;
            this.LblSDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSDate.ForeColor = System.Drawing.Color.Blue;
            this.LblSDate.Location = new System.Drawing.Point(229, 14);
            this.LblSDate.Name = "LblSDate";
            this.LblSDate.Size = new System.Drawing.Size(77, 15);
            this.LblSDate.TabIndex = 72;
            this.LblSDate.Text = "(dd/MM/yyyy)";
            this.LblSDate.Visible = false;
            // 
            // DTP4
            // 
            this.DTP4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP4.Location = new System.Drawing.Point(589, 12);
            this.DTP4.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP4.Name = "DTP4";
            this.DTP4.Size = new System.Drawing.Size(18, 21);
            this.DTP4.TabIndex = 71;
            this.DTP4.ValueChanged += new System.EventHandler(this.DTP4_ValueChanged);
            this.DTP4.Validated += new System.EventHandler(this.DTP4_Validated);
            // 
            // DTP3
            // 
            this.DTP3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP3.Location = new System.Drawing.Point(205, 12);
            this.DTP3.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.DTP3.Name = "DTP3";
            this.DTP3.Size = new System.Drawing.Size(18, 21);
            this.DTP3.TabIndex = 70;
            this.DTP3.ValueChanged += new System.EventHandler(this.DTP3_ValueChanged);
            this.DTP3.Validated += new System.EventHandler(this.DTP3_Validated);
            // 
            // TxtTo
            // 
            this.TxtTo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTo.Location = new System.Drawing.Point(519, 12);
            this.TxtTo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtTo.MaxLength = 100;
            this.TxtTo.Name = "TxtTo";
            this.TxtTo.Size = new System.Drawing.Size(88, 21);
            this.TxtTo.TabIndex = 69;
            this.TxtTo.Tag = "";
            this.TxtTo.TextChanged += new System.EventHandler(this.TxtTo_TextChanged);
            this.TxtTo.Enter += new System.EventHandler(this.TxtTo_Enter);
            this.TxtTo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtTo_KeyPress);
            this.TxtTo.Leave += new System.EventHandler(this.TxtTo_Leave);
            // 
            // TxtFrom
            // 
            this.TxtFrom.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFrom.Location = new System.Drawing.Point(136, 12);
            this.TxtFrom.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFrom.MaxLength = 100;
            this.TxtFrom.Name = "TxtFrom";
            this.TxtFrom.Size = new System.Drawing.Size(88, 21);
            this.TxtFrom.TabIndex = 68;
            this.TxtFrom.Tag = "";
            this.TxtFrom.TextChanged += new System.EventHandler(this.TxtFrom_TextChanged);
            this.TxtFrom.Enter += new System.EventHandler(this.TxtFrom_Enter);
            this.TxtFrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtFrom_KeyPress);
            this.TxtFrom.Leave += new System.EventHandler(this.TxtFrom_Leave);
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblTo.Location = new System.Drawing.Point(489, 13);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(27, 15);
            this.LblTo.TabIndex = 67;
            this.LblTo.Text = "To :";
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblFrom.Location = new System.Drawing.Point(91, 12);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(42, 15);
            this.LblFrom.TabIndex = 66;
            this.LblFrom.Text = "From :";
            // 
            // LblSVoucherNo
            // 
            this.LblSVoucherNo.AutoSize = true;
            this.LblSVoucherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSVoucherNo.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblSVoucherNo.Location = new System.Drawing.Point(56, 43);
            this.LblSVoucherNo.Name = "LblSVoucherNo";
            this.LblSVoucherNo.Size = new System.Drawing.Size(77, 15);
            this.LblSVoucherNo.TabIndex = 56;
            this.LblSVoucherNo.Text = "Voucher No :";
            // 
            // LblEditF1
            // 
            this.LblEditF1.AutoSize = true;
            this.LblEditF1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEditF1.ForeColor = System.Drawing.Color.Blue;
            this.LblEditF1.Location = new System.Drawing.Point(250, 45);
            this.LblEditF1.Name = "LblEditF1";
            this.LblEditF1.Size = new System.Drawing.Size(105, 15);
            this.LblEditF1.TabIndex = 55;
            this.LblEditF1.Text = "Press F1 For Help";
            this.LblEditF1.Visible = false;
            // 
            // TxtSVoucherNo
            // 
            this.TxtSVoucherNo.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSVoucherNo.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSVoucherNo.Location = new System.Drawing.Point(136, 43);
            this.TxtSVoucherNo.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSVoucherNo.MaxLength = 100;
            this.TxtSVoucherNo.Name = "TxtSVoucherNo";
            this.TxtSVoucherNo.ReadOnly = true;
            this.TxtSVoucherNo.Size = new System.Drawing.Size(110, 21);
            this.TxtSVoucherNo.TabIndex = 53;
            this.TxtSVoucherNo.Tag = "";
            this.TxtSVoucherNo.TextChanged += new System.EventHandler(this.TxtSVoucherNo_TextChanged);
            this.TxtSVoucherNo.DoubleClick += new System.EventHandler(this.TxtSVoucherNo_DoubleClick);
            this.TxtSVoucherNo.Enter += new System.EventHandler(this.TxtSVoucherNo_Enter);
            this.TxtSVoucherNo.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSVoucherNo_KeyDown);
            this.TxtSVoucherNo.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSVoucherNo_KeyPress);
            this.TxtSVoucherNo.Leave += new System.EventHandler(this.TxtSVoucherNo_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(549, 42);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 3;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // GrdSJournal
            // 
            this.GrdSJournal.BackgroundColor = System.Drawing.Color.White;
            this.GrdSJournal.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle8.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle8.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle8.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle8.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle8.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle8.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSJournal.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle8;
            this.GrdSJournal.ColumnHeadersHeight = 40;
            this.GrdSJournal.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSJournal.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.LeaveRequestNio,
            this.LeaveRequestDate,
            this.Amount,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSJournal.GridColor = System.Drawing.Color.Black;
            this.GrdSJournal.Location = new System.Drawing.Point(35, 81);
            this.GrdSJournal.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdSJournal.Name = "GrdSJournal";
            this.GrdSJournal.RowHeadersWidth = 70;
            this.GrdSJournal.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSJournal.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSJournal.Size = new System.Drawing.Size(649, 293);
            this.GrdSJournal.TabIndex = 0;
            this.GrdSJournal.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSJournal_CellContentClick);
            this.GrdSJournal.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSJournal_RowsAdded);
            this.GrdSJournal.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSJournal_RowsRemoved);
            // 
            // LeaveRequestNio
            // 
            this.LeaveRequestNio.HeaderText = "Voucher No";
            this.LeaveRequestNio.Name = "LeaveRequestNio";
            this.LeaveRequestNio.ReadOnly = true;
            this.LeaveRequestNio.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveRequestNio.Width = 160;
            // 
            // LeaveRequestDate
            // 
            this.LeaveRequestDate.HeaderText = "Voucher Date";
            this.LeaveRequestDate.Name = "LeaveRequestDate";
            this.LeaveRequestDate.ReadOnly = true;
            this.LeaveRequestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveRequestDate.Width = 150;
            // 
            // Amount
            // 
            this.Amount.DecimalLength = 2;
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle9.Format = "F2";
            this.Amount.DefaultCellStyle = dataGridViewCellStyle9;
            this.Amount.HeaderText = "Amount";
            this.Amount.Name = "Amount";
            this.Amount.ReadOnly = true;
            this.Amount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Amount.Width = 125;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Width = 60;
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Width = 60;
            // 
            // LeaveRquestNo
            // 
            this.LeaveRquestNo.HeaderText = "Leave Rquest No";
            this.LeaveRquestNo.Name = "LeaveRquestNo";
            this.LeaveRquestNo.ReadOnly = true;
            this.LeaveRquestNo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveRquestNo.Width = 125;
            // 
            // LeaveRquestDate
            // 
            this.LeaveRquestDate.HeaderText = "Leave Rquest Date";
            this.LeaveRquestDate.Name = "LeaveRquestDate";
            this.LeaveRquestDate.ReadOnly = true;
            this.LeaveRquestDate.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveRquestDate.Width = 125;
            // 
            // LeaveType
            // 
            this.LeaveType.HeaderText = "Leave Type";
            this.LeaveType.Name = "LeaveType";
            this.LeaveType.ReadOnly = true;
            this.LeaveType.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.LeaveType.Width = 150;
            // 
            // LeaveFrom
            // 
            this.LeaveFrom.HeaderText = "Leave From";
            this.LeaveFrom.Name = "LeaveFrom";
            this.LeaveFrom.ReadOnly = true;
            this.LeaveFrom.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // LeaveTo
            // 
            this.LeaveTo.HeaderText = "LeaveTo";
            this.LeaveTo.Name = "LeaveTo";
            this.LeaveTo.ReadOnly = true;
            this.LeaveTo.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // FrmJournal
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(721, 426);
            this.Controls.Add(this.TbJournal);
            this.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4, 3, 4, 3);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmJournal";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Journal";
            this.Activated += new System.EventHandler(this.FrmJournal_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmJournal_FormClosing);
            this.Load += new System.EventHandler(this.FrmJournal_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmJournal_KeyPress);
            this.TbJournal.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdJournal)).EndInit();
            this.Edit.ResumeLayout(false);
            this.Edit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSJournal)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TextBox TxtVoucherNo;
        private System.Windows.Forms.Label LblVocherNo;
        private System.Windows.Forms.TextBox TxtVoucherDate;
        private System.Windows.Forms.Label LblVocherDate;
        private System.Windows.Forms.TabControl TbJournal;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TextBox TxtAccountYear;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Button BtnCancel;
        private DataGridViewEx GrdSJournal;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRquestNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRquestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveType;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveFrom;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveTo;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.TextBox TxtSVoucherNo;
        private System.Windows.Forms.Label LblEditF1;
        private System.Windows.Forms.Label LblSVoucherNo;
        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblRowInsert;
        private System.Windows.Forms.Label lblrow;
        private System.Windows.Forms.Label label6;
        private System.Windows.Forms.Label LblS1;
        private DataGridViewEx GrdJournal;
        private System.Windows.Forms.TextBox TxtNarration;
        private System.Windows.Forms.Label LblNarration;
        private System.Windows.Forms.Label LblSDate;
        private System.Windows.Forms.DateTimePicker DTP4;
        private System.Windows.Forms.DateTimePicker DTP3;
        private System.Windows.Forms.TextBox TxtTo;
        private System.Windows.Forms.TextBox TxtFrom;
        private System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Label LblFrom;
        private System.Windows.Forms.Label LblGrdF1Help;
        private System.Windows.Forms.TextBox txtCodeGen;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox txtDiffrence;
        private System.Windows.Forms.TextBox txtCreditTotal;
        private System.Windows.Forms.TextBox txtDebitTotal;
        private System.Windows.Forms.DataGridViewTextBoxColumn ByTo;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountName;
        private TNumEditDataGridViewColumn Debit;
        private TNumEditDataGridViewColumn Credit;
        private TNumEditDataGridViewColumn Column1;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRequestNio;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRequestDate;
        private TNumEditDataGridViewColumn Amount;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.TextBox TxtCancelReason;
        private System.Windows.Forms.Label LblReason;
        private System.Windows.Forms.CheckBox ChkCancel;
    }
}