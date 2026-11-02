namespace SWOT_MFG
{
    partial class FrmDepreciation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmDepreciation));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle13 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle4 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle5 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle6 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle7 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle8 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle11 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle12 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle14 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle15 = new System.Windows.Forms.DataGridViewCellStyle();
            this.txtYear = new System.Windows.Forms.TextBox();
            this.LblAccountYear = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.TblCtrlDepreciation = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.TxtVocherDate = new System.Windows.Forms.TextBox();
            this.txtAccYear = new System.Windows.Forms.TextBox();
            this.TxtVocherNo = new System.Windows.Forms.TextBox();
            this.LblVocherDate = new System.Windows.Forms.Label();
            this.LblVocherNo = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GrdDepreciation = new SWOT_MFG.DataGridViewEx();
            this.AccountCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AccountName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.OpeningWDV = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.AdditionBefor30SEP = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.AdditionAfter30SEP = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Deletion = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Total = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.RatePercetage = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.DepreciationForTheYear = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.ClosingWDV = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.ClosingOpenBal = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.ClosingBefore30SEPBal = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.ClosingAfter30SEPBal = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.TxtPercentage = new System.Windows.Forms.TextBox();
            this.TxtDeletion = new System.Windows.Forms.TextBox();
            this.TxtAddionAfter30SEP = new System.Windows.Forms.TextBox();
            this.TxtAddionBefore30SEP = new System.Windows.Forms.TextBox();
            this.TxtTotalOpeningWDV = new System.Windows.Forms.TextBox();
            this.TxtClosingWDV = new System.Windows.Forms.TextBox();
            this.TxtTotalDepForTheYear = new System.Windows.Forms.TextBox();
            this.TxtTotTotal = new System.Windows.Forms.TextBox();
            this.txtFrom = new System.Windows.Forms.TextBox();
            this.txtTo = new System.Windows.Forms.TextBox();
            this.txtCodeGen = new System.Windows.Forms.TextBox();
            this.DTP5 = new System.Windows.Forms.DateTimePicker();
            this.Edit = new System.Windows.Forms.TabPage();
            this.GrdSDepreciation = new SWOT_MFG.DataGridViewEx();
            this.VoucherNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.VoucherDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Month = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.AccountYear = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.TblCtrlDepreciation.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdDepreciation)).BeginInit();
            this.Edit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdSDepreciation)).BeginInit();
            this.SuspendLayout();
            // 
            // txtYear
            // 
            this.txtYear.BackColor = System.Drawing.Color.White;
            this.txtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtYear.Location = new System.Drawing.Point(311, 14);
            this.txtYear.MaxLength = 4;
            this.txtYear.Name = "txtYear";
            this.txtYear.Size = new System.Drawing.Size(81, 26);
            this.txtYear.TabIndex = 0;
            this.txtYear.Tag = "N Year";
            this.txtYear.TextChanged += new System.EventHandler(this.TxtAccountYear_TextChanged);
            this.txtYear.Validated += new System.EventHandler(this.TxtAccountYear_Validated);
            // 
            // LblAccountYear
            // 
            this.LblAccountYear.AutoSize = true;
            this.LblAccountYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblAccountYear.Location = new System.Drawing.Point(262, 18);
            this.LblAccountYear.Name = "LblAccountYear";
            this.LblAccountYear.Size = new System.Drawing.Size(44, 18);
            this.LblAccountYear.TabIndex = 5;
            this.LblAccountYear.Text = " Year :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(403, 9);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 1;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // TblCtrlDepreciation
            // 
            this.TblCtrlDepreciation.Controls.Add(this.Add);
            this.TblCtrlDepreciation.Controls.Add(this.Edit);
            this.TblCtrlDepreciation.Location = new System.Drawing.Point(12, 3);
            this.TblCtrlDepreciation.Name = "TblCtrlDepreciation";
            this.TblCtrlDepreciation.SelectedIndex = 0;
            this.TblCtrlDepreciation.Size = new System.Drawing.Size(1057, 525);
            this.TblCtrlDepreciation.TabIndex = 0;
            this.TblCtrlDepreciation.SelectedIndexChanged += new System.EventHandler(this.TblCtrlDepreciation_SelectedIndexChanged);
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Add.Controls.Add(this.TxtVocherDate);
            this.Add.Controls.Add(this.txtAccYear);
            this.Add.Controls.Add(this.TxtVocherNo);
            this.Add.Controls.Add(this.LblVocherDate);
            this.Add.Controls.Add(this.LblVocherNo);
            this.Add.Controls.Add(this.CmbMonth);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.BtnCancel);
            this.Add.Controls.Add(this.BtnSubmit);
            this.Add.Controls.Add(this.LblAccountYear);
            this.Add.Controls.Add(this.txtYear);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.GrdDepreciation);
            this.Add.Controls.Add(this.TxtPercentage);
            this.Add.Controls.Add(this.TxtDeletion);
            this.Add.Controls.Add(this.TxtAddionAfter30SEP);
            this.Add.Controls.Add(this.TxtAddionBefore30SEP);
            this.Add.Controls.Add(this.TxtTotalOpeningWDV);
            this.Add.Controls.Add(this.TxtClosingWDV);
            this.Add.Controls.Add(this.TxtTotalDepForTheYear);
            this.Add.Controls.Add(this.TxtTotTotal);
            this.Add.Controls.Add(this.txtFrom);
            this.Add.Controls.Add(this.txtTo);
            this.Add.Controls.Add(this.txtCodeGen);
            this.Add.Controls.Add(this.DTP5);
            this.Add.Location = new System.Drawing.Point(4, 27);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(1049, 494);
            this.Add.TabIndex = 0;
            this.Add.Text = "Add";
            // 
            // TxtVocherDate
            // 
            this.TxtVocherDate.BackColor = System.Drawing.Color.White;
            this.TxtVocherDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVocherDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVocherDate.Location = new System.Drawing.Point(939, 6);
            this.TxtVocherDate.Name = "TxtVocherDate";
            this.TxtVocherDate.ReadOnly = true;
            this.TxtVocherDate.Size = new System.Drawing.Size(104, 26);
            this.TxtVocherDate.TabIndex = 109;
            // 
            // txtAccYear
            // 
            this.txtAccYear.BackColor = System.Drawing.Color.White;
            this.txtAccYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtAccYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtAccYear.Location = new System.Drawing.Point(745, 10);
            this.txtAccYear.Name = "txtAccYear";
            this.txtAccYear.ReadOnly = true;
            this.txtAccYear.Size = new System.Drawing.Size(92, 26);
            this.txtAccYear.TabIndex = 108;
            this.txtAccYear.Tag = "S Account Year";
            // 
            // TxtVocherNo
            // 
            this.TxtVocherNo.BackColor = System.Drawing.Color.White;
            this.TxtVocherNo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtVocherNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtVocherNo.Location = new System.Drawing.Point(684, 10);
            this.TxtVocherNo.Name = "TxtVocherNo";
            this.TxtVocherNo.ReadOnly = true;
            this.TxtVocherNo.Size = new System.Drawing.Size(61, 26);
            this.TxtVocherNo.TabIndex = 105;
            this.TxtVocherNo.Tag = "S Vocher No";
            // 
            // LblVocherDate
            // 
            this.LblVocherDate.AutoSize = true;
            this.LblVocherDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblVocherDate.Location = new System.Drawing.Point(834, 10);
            this.LblVocherDate.Name = "LblVocherDate";
            this.LblVocherDate.Size = new System.Drawing.Size(98, 18);
            this.LblVocherDate.TabIndex = 107;
            this.LblVocherDate.Text = "Voucher Date :";
            // 
            // LblVocherNo
            // 
            this.LblVocherNo.AutoSize = true;
            this.LblVocherNo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblVocherNo.Location = new System.Drawing.Point(522, 14);
            this.LblVocherNo.Name = "LblVocherNo";
            this.LblVocherNo.Size = new System.Drawing.Size(87, 18);
            this.LblVocherNo.TabIndex = 106;
            this.LblVocherNo.Text = "Voucher No :";
            // 
            // CmbMonth
            // 
            this.CmbMonth.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbMonth.FormattingEnabled = true;
            this.CmbMonth.Items.AddRange(new object[] {
            "JAN",
            "FEB",
            "MAR",
            "APR",
            "MAY",
            "JUN",
            "JUL",
            "AUG",
            "SEP",
            "OCT",
            "NOV",
            "DEC"});
            this.CmbMonth.Location = new System.Drawing.Point(67, 14);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(125, 26);
            this.CmbMonth.TabIndex = 103;
            this.CmbMonth.Tag = "S Month";
            this.CmbMonth.SelectedIndexChanged += new System.EventHandler(this.CmbMonth_SelectedIndexChanged);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(4, 18);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(59, 18);
            this.label1.TabIndex = 13;
            this.label1.Text = " Month :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(524, 454);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 4;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(424, 454);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 3;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // GrdDepreciation
            // 
            this.GrdDepreciation.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDepreciation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdDepreciation.ColumnHeadersHeight = 55;
            this.GrdDepreciation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdDepreciation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.AccountCode,
            this.AccountName,
            this.OpeningWDV,
            this.AdditionBefor30SEP,
            this.AdditionAfter30SEP,
            this.Deletion,
            this.Total,
            this.RatePercetage,
            this.DepreciationForTheYear,
            this.ClosingWDV,
            this.ClosingOpenBal,
            this.ClosingBefore30SEPBal,
            this.ClosingAfter30SEPBal});
            this.GrdDepreciation.GridColor = System.Drawing.Color.Black;
            this.GrdDepreciation.Location = new System.Drawing.Point(3, 48);
            this.GrdDepreciation.Name = "GrdDepreciation";
            dataGridViewCellStyle13.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle13.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle13.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle13.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle13.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle13.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle13.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDepreciation.RowHeadersDefaultCellStyle = dataGridViewCellStyle13;
            this.GrdDepreciation.RowHeadersWidth = 70;
            this.GrdDepreciation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdDepreciation.Size = new System.Drawing.Size(1043, 394);
            this.GrdDepreciation.TabIndex = 2;
            this.GrdDepreciation.Tag = "";
            this.GrdDepreciation.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdDepreciation_CellEnter);
            this.GrdDepreciation.CellValidated += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdDepreciation_CellValidated);
            this.GrdDepreciation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdDepreciation_RowsAdded);
            this.GrdDepreciation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdDepreciation_RowsRemoved);
            this.GrdDepreciation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdDepreciation_KeyDown);
            // 
            // AccountCode
            // 
            this.AccountCode.Frozen = true;
            this.AccountCode.HeaderText = "Account Code";
            this.AccountCode.Name = "AccountCode";
            this.AccountCode.ReadOnly = true;
            this.AccountCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.AccountCode.Visible = false;
            // 
            // AccountName
            // 
            this.AccountName.Frozen = true;
            this.AccountName.HeaderText = "Particulars";
            this.AccountName.Name = "AccountName";
            this.AccountName.ReadOnly = true;
            this.AccountName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.AccountName.Width = 175;
            // 
            // OpeningWDV
            // 
            this.OpeningWDV.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.OpeningWDV.DefaultCellStyle = dataGridViewCellStyle2;
            this.OpeningWDV.HeaderText = "Opening W.D.V As On";
            this.OpeningWDV.Name = "OpeningWDV";
            this.OpeningWDV.ReadOnly = true;
            this.OpeningWDV.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // AdditionBefor30SEP
            // 
            this.AdditionBefor30SEP.DecimalLength = 2;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.AdditionBefor30SEP.DefaultCellStyle = dataGridViewCellStyle3;
            this.AdditionBefor30SEP.HeaderText = "Addition Befor 30 SEP";
            this.AdditionBefor30SEP.Name = "AdditionBefor30SEP";
            this.AdditionBefor30SEP.ReadOnly = true;
            this.AdditionBefor30SEP.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // AdditionAfter30SEP
            // 
            this.AdditionAfter30SEP.DecimalLength = 2;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.AdditionAfter30SEP.DefaultCellStyle = dataGridViewCellStyle4;
            this.AdditionAfter30SEP.HeaderText = "Addition After 30 SEP";
            this.AdditionAfter30SEP.Name = "AdditionAfter30SEP";
            this.AdditionAfter30SEP.ReadOnly = true;
            this.AdditionAfter30SEP.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Deletion
            // 
            this.Deletion.DecimalLength = 2;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle5.Format = "F2";
            this.Deletion.DefaultCellStyle = dataGridViewCellStyle5;
            this.Deletion.HeaderText = "Deletion";
            this.Deletion.Name = "Deletion";
            this.Deletion.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Total
            // 
            this.Total.DecimalLength = 2;
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle6.Format = "F2";
            this.Total.DefaultCellStyle = dataGridViewCellStyle6;
            this.Total.HeaderText = "Total";
            this.Total.Name = "Total";
            this.Total.ReadOnly = true;
            this.Total.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // RatePercetage
            // 
            this.RatePercetage.DecimalLength = 2;
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle7.Format = "F2";
            this.RatePercetage.DefaultCellStyle = dataGridViewCellStyle7;
            this.RatePercetage.HeaderText = "Rate (%)";
            this.RatePercetage.MaxInputLength = 5;
            this.RatePercetage.Name = "RatePercetage";
            this.RatePercetage.ReadOnly = true;
            this.RatePercetage.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.RatePercetage.Width = 75;
            // 
            // DepreciationForTheYear
            // 
            this.DepreciationForTheYear.DecimalLength = 2;
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle8.Format = "F2";
            this.DepreciationForTheYear.DefaultCellStyle = dataGridViewCellStyle8;
            this.DepreciationForTheYear.HeaderText = "Depreciation For The Month";
            this.DepreciationForTheYear.Name = "DepreciationForTheYear";
            this.DepreciationForTheYear.ReadOnly = true;
            this.DepreciationForTheYear.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // ClosingWDV
            // 
            this.ClosingWDV.DecimalLength = 2;
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle9.Format = "F2";
            this.ClosingWDV.DefaultCellStyle = dataGridViewCellStyle9;
            this.ClosingWDV.HeaderText = "Closing W.D.V As On";
            this.ClosingWDV.Name = "ClosingWDV";
            this.ClosingWDV.ReadOnly = true;
            this.ClosingWDV.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // ClosingOpenBal
            // 
            this.ClosingOpenBal.DecimalLength = 2;
            dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle10.Format = "F2";
            this.ClosingOpenBal.DefaultCellStyle = dataGridViewCellStyle10;
            this.ClosingOpenBal.HeaderText = "ClosingOpenBal";
            this.ClosingOpenBal.Name = "ClosingOpenBal";
            this.ClosingOpenBal.ReadOnly = true;
            this.ClosingOpenBal.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ClosingOpenBal.Visible = false;
            // 
            // ClosingBefore30SEPBal
            // 
            this.ClosingBefore30SEPBal.DecimalLength = 2;
            dataGridViewCellStyle11.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle11.Format = "F2";
            this.ClosingBefore30SEPBal.DefaultCellStyle = dataGridViewCellStyle11;
            this.ClosingBefore30SEPBal.HeaderText = "ClosingBefore30SEPBal";
            this.ClosingBefore30SEPBal.Name = "ClosingBefore30SEPBal";
            this.ClosingBefore30SEPBal.ReadOnly = true;
            this.ClosingBefore30SEPBal.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ClosingBefore30SEPBal.Visible = false;
            // 
            // ClosingAfter30SEPBal
            // 
            this.ClosingAfter30SEPBal.DecimalLength = 2;
            dataGridViewCellStyle12.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle12.Format = "F2";
            this.ClosingAfter30SEPBal.DefaultCellStyle = dataGridViewCellStyle12;
            this.ClosingAfter30SEPBal.HeaderText = "ClosingAfter30SEPBal";
            this.ClosingAfter30SEPBal.Name = "ClosingAfter30SEPBal";
            this.ClosingAfter30SEPBal.ReadOnly = true;
            this.ClosingAfter30SEPBal.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ClosingAfter30SEPBal.Visible = false;
            // 
            // TxtPercentage
            // 
            this.TxtPercentage.BackColor = System.Drawing.Color.White;
            this.TxtPercentage.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtPercentage.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtPercentage.Location = new System.Drawing.Point(476, 289);
            this.TxtPercentage.Name = "TxtPercentage";
            this.TxtPercentage.ReadOnly = true;
            this.TxtPercentage.Size = new System.Drawing.Size(129, 26);
            this.TxtPercentage.TabIndex = 104;
            this.TxtPercentage.Tag = "";
            this.TxtPercentage.Visible = false;
            // 
            // TxtDeletion
            // 
            this.TxtDeletion.BackColor = System.Drawing.Color.White;
            this.TxtDeletion.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDeletion.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDeletion.Location = new System.Drawing.Point(736, 204);
            this.TxtDeletion.Name = "TxtDeletion";
            this.TxtDeletion.ReadOnly = true;
            this.TxtDeletion.Size = new System.Drawing.Size(129, 26);
            this.TxtDeletion.TabIndex = 9;
            this.TxtDeletion.Tag = "";
            this.TxtDeletion.Visible = false;
            // 
            // TxtAddionAfter30SEP
            // 
            this.TxtAddionAfter30SEP.BackColor = System.Drawing.Color.White;
            this.TxtAddionAfter30SEP.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAddionAfter30SEP.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAddionAfter30SEP.Location = new System.Drawing.Point(601, 198);
            this.TxtAddionAfter30SEP.Name = "TxtAddionAfter30SEP";
            this.TxtAddionAfter30SEP.ReadOnly = true;
            this.TxtAddionAfter30SEP.Size = new System.Drawing.Size(129, 26);
            this.TxtAddionAfter30SEP.TabIndex = 8;
            this.TxtAddionAfter30SEP.Tag = "";
            this.TxtAddionAfter30SEP.Visible = false;
            // 
            // TxtAddionBefore30SEP
            // 
            this.TxtAddionBefore30SEP.BackColor = System.Drawing.Color.White;
            this.TxtAddionBefore30SEP.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtAddionBefore30SEP.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtAddionBefore30SEP.Location = new System.Drawing.Point(457, 201);
            this.TxtAddionBefore30SEP.Name = "TxtAddionBefore30SEP";
            this.TxtAddionBefore30SEP.ReadOnly = true;
            this.TxtAddionBefore30SEP.Size = new System.Drawing.Size(129, 26);
            this.TxtAddionBefore30SEP.TabIndex = 7;
            this.TxtAddionBefore30SEP.Tag = "";
            this.TxtAddionBefore30SEP.Visible = false;
            // 
            // TxtTotalOpeningWDV
            // 
            this.TxtTotalOpeningWDV.BackColor = System.Drawing.Color.White;
            this.TxtTotalOpeningWDV.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotalOpeningWDV.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotalOpeningWDV.Location = new System.Drawing.Point(322, 204);
            this.TxtTotalOpeningWDV.Name = "TxtTotalOpeningWDV";
            this.TxtTotalOpeningWDV.ReadOnly = true;
            this.TxtTotalOpeningWDV.Size = new System.Drawing.Size(129, 26);
            this.TxtTotalOpeningWDV.TabIndex = 6;
            this.TxtTotalOpeningWDV.Tag = "";
            this.TxtTotalOpeningWDV.Visible = false;
            // 
            // TxtClosingWDV
            // 
            this.TxtClosingWDV.BackColor = System.Drawing.Color.White;
            this.TxtClosingWDV.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtClosingWDV.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtClosingWDV.Location = new System.Drawing.Point(795, 138);
            this.TxtClosingWDV.Name = "TxtClosingWDV";
            this.TxtClosingWDV.ReadOnly = true;
            this.TxtClosingWDV.Size = new System.Drawing.Size(129, 26);
            this.TxtClosingWDV.TabIndex = 11;
            this.TxtClosingWDV.Tag = "";
            this.TxtClosingWDV.Visible = false;
            // 
            // TxtTotalDepForTheYear
            // 
            this.TxtTotalDepForTheYear.BackColor = System.Drawing.Color.White;
            this.TxtTotalDepForTheYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotalDepForTheYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotalDepForTheYear.Location = new System.Drawing.Point(660, 132);
            this.TxtTotalDepForTheYear.Name = "TxtTotalDepForTheYear";
            this.TxtTotalDepForTheYear.ReadOnly = true;
            this.TxtTotalDepForTheYear.Size = new System.Drawing.Size(129, 26);
            this.TxtTotalDepForTheYear.TabIndex = 10;
            this.TxtTotalDepForTheYear.Tag = "";
            this.TxtTotalDepForTheYear.Visible = false;
            // 
            // TxtTotTotal
            // 
            this.TxtTotTotal.BackColor = System.Drawing.Color.White;
            this.TxtTotTotal.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtTotTotal.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtTotTotal.Location = new System.Drawing.Point(460, 234);
            this.TxtTotTotal.Name = "TxtTotTotal";
            this.TxtTotTotal.ReadOnly = true;
            this.TxtTotTotal.Size = new System.Drawing.Size(129, 26);
            this.TxtTotTotal.TabIndex = 12;
            this.TxtTotTotal.Tag = "";
            this.TxtTotTotal.Visible = false;
            // 
            // txtFrom
            // 
            this.txtFrom.BackColor = System.Drawing.Color.White;
            this.txtFrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtFrom.Location = new System.Drawing.Point(403, 138);
            this.txtFrom.Name = "txtFrom";
            this.txtFrom.ReadOnly = true;
            this.txtFrom.Size = new System.Drawing.Size(88, 26);
            this.txtFrom.TabIndex = 15;
            this.txtFrom.Tag = "";
            this.txtFrom.Visible = false;
            // 
            // txtTo
            // 
            this.txtTo.BackColor = System.Drawing.Color.White;
            this.txtTo.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtTo.Location = new System.Drawing.Point(530, 138);
            this.txtTo.Name = "txtTo";
            this.txtTo.ReadOnly = true;
            this.txtTo.Size = new System.Drawing.Size(94, 26);
            this.txtTo.TabIndex = 16;
            this.txtTo.Tag = "";
            this.txtTo.Visible = false;
            // 
            // txtCodeGen
            // 
            this.txtCodeGen.BackColor = System.Drawing.Color.White;
            this.txtCodeGen.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtCodeGen.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtCodeGen.Location = new System.Drawing.Point(612, 10);
            this.txtCodeGen.Name = "txtCodeGen";
            this.txtCodeGen.ReadOnly = true;
            this.txtCodeGen.Size = new System.Drawing.Size(72, 26);
            this.txtCodeGen.TabIndex = 111;
            this.txtCodeGen.Tag = "";
            // 
            // DTP5
            // 
            this.DTP5.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP5.Location = new System.Drawing.Point(980, 70);
            this.DTP5.Name = "DTP5";
            this.DTP5.Size = new System.Drawing.Size(20, 26);
            this.DTP5.TabIndex = 110;
            this.DTP5.Visible = false;
            // 
            // Edit
            // 
            this.Edit.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.Edit.Controls.Add(this.GrdSDepreciation);
            this.Edit.Controls.Add(this.BtnShowAll);
            this.Edit.Location = new System.Drawing.Point(4, 27);
            this.Edit.Name = "Edit";
            this.Edit.Padding = new System.Windows.Forms.Padding(3);
            this.Edit.Size = new System.Drawing.Size(1049, 494);
            this.Edit.TabIndex = 1;
            this.Edit.Text = "Edit";
            // 
            // GrdSDepreciation
            // 
            this.GrdSDepreciation.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle14.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle14.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle14.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle14.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle14.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle14.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle14.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSDepreciation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle14;
            this.GrdSDepreciation.ColumnHeadersHeight = 40;
            this.GrdSDepreciation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdSDepreciation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.VoucherNo,
            this.VoucherDate,
            this.Month,
            this.AccountYear,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdSDepreciation.GridColor = System.Drawing.Color.Black;
            this.GrdSDepreciation.Location = new System.Drawing.Point(97, 58);
            this.GrdSDepreciation.Name = "GrdSDepreciation";
            dataGridViewCellStyle15.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle15.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle15.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle15.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle15.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle15.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle15.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdSDepreciation.RowHeadersDefaultCellStyle = dataGridViewCellStyle15;
            this.GrdSDepreciation.RowHeadersWidth = 70;
            this.GrdSDepreciation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdSDepreciation.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdSDepreciation.Size = new System.Drawing.Size(854, 433);
            this.GrdSDepreciation.TabIndex = 8;
            this.GrdSDepreciation.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdSDepreciation_CellContentClick);
            this.GrdSDepreciation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdSDepreciation_RowsAdded);
            this.GrdSDepreciation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdSDepreciation_RowsRemoved);
            // 
            // VoucherNo
            // 
            this.VoucherNo.HeaderText = "Voucher No";
            this.VoucherNo.Name = "VoucherNo";
            // 
            // VoucherDate
            // 
            this.VoucherDate.HeaderText = "Voucher Date";
            this.VoucherDate.Name = "VoucherDate";
            // 
            // Month
            // 
            this.Month.HeaderText = "Month";
            this.Month.Name = "Month";
            this.Month.ReadOnly = true;
            this.Month.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Month.Width = 150;
            // 
            // AccountYear
            // 
            this.AccountYear.HeaderText = "Year";
            this.AccountYear.Name = "AccountYear";
            this.AccountYear.ReadOnly = true;
            this.AccountYear.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.AccountYear.Width = 150;
            // 
            // GrdEdit
            // 
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            // 
            // GrdDelete
            // 
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(97, 18);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 7;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmDepreciation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1069, 528);
            this.Controls.Add(this.TblCtrlDepreciation);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmDepreciation";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Depreciation";
            this.Activated += new System.EventHandler(this.FrmDepreciation_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmDepreciation_FormClosing);
            this.Load += new System.EventHandler(this.FrmDepreciation_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmDepreciation_KeyPress);
            this.TblCtrlDepreciation.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdDepreciation)).EndInit();
            this.Edit.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.GrdSDepreciation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TextBox txtYear;
        private System.Windows.Forms.Label LblAccountYear;
        private System.Windows.Forms.Button BtnProcess;
        private DataGridViewEx GrdDepreciation;
        private System.Windows.Forms.TabControl TblCtrlDepreciation;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.TabPage Edit;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private DataGridViewEx GrdSDepreciation;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.TextBox TxtDeletion;
        private System.Windows.Forms.TextBox TxtAddionAfter30SEP;
        private System.Windows.Forms.TextBox TxtAddionBefore30SEP;
        private System.Windows.Forms.TextBox TxtTotalOpeningWDV;
        private System.Windows.Forms.TextBox TxtClosingWDV;
        private System.Windows.Forms.TextBox TxtTotalDepForTheYear;
        private System.Windows.Forms.TextBox TxtTotTotal;
        private System.Windows.Forms.TextBox txtTo;
        private System.Windows.Forms.TextBox txtFrom;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.TextBox TxtPercentage;
        private System.Windows.Forms.TextBox txtCodeGen;
        private System.Windows.Forms.DateTimePicker DTP5;
        private System.Windows.Forms.TextBox TxtVocherDate;
        private System.Windows.Forms.TextBox txtAccYear;
        private System.Windows.Forms.TextBox TxtVocherNo;
        private System.Windows.Forms.Label LblVocherDate;
        private System.Windows.Forms.Label LblVocherNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn VoucherNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn VoucherDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn Month;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountYear;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountName;
        private TNumEditDataGridViewColumn OpeningWDV;
        private TNumEditDataGridViewColumn AdditionBefor30SEP;
        private TNumEditDataGridViewColumn AdditionAfter30SEP;
        private TNumEditDataGridViewColumn Deletion;
        private TNumEditDataGridViewColumn Total;
        private TNumEditDataGridViewColumn RatePercetage;
        private TNumEditDataGridViewColumn DepreciationForTheYear;
        private TNumEditDataGridViewColumn ClosingWDV;
        private TNumEditDataGridViewColumn ClosingOpenBal;
        private TNumEditDataGridViewColumn ClosingBefore30SEPBal;
        private TNumEditDataGridViewColumn ClosingAfter30SEPBal;
    }
}