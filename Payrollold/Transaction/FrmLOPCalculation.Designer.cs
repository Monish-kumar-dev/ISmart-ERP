namespace SWOT_MFG
{
    partial class FrmLOPCalculation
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmLOPCalculation));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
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
            this.GrpBox = new System.Windows.Forms.GroupBox();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.GrdLOPCalculation = new SWOT_MFG.DataGridViewEx();
            this.EmployeeCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.EmployeeName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.TotalDays = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.NoofHloidays = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.WorkedDays = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.PrevAbsentDays = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.AbsentDays = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.PaidHolidays = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.LeaveLOPAmount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.LateCount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.LateCountLOPAmount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Less8Hrs = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Less8HrsLOPAmount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbCategory = new System.Windows.Forms.ComboBox();
            this.LblCategory = new System.Windows.Forms.Label();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.LblS4 = new System.Windows.Forms.Label();
            this.LblS3 = new System.Windows.Forms.Label();
            this.LblYear = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.TxtYear = new System.Windows.Forms.TextBox();
            this.LblMonth = new System.Windows.Forms.Label();
            this.GrpBox.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLOPCalculation)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpBox
            // 
            this.GrpBox.Controls.Add(this.BtnExport);
            this.GrpBox.Controls.Add(this.BtnCancel);
            this.GrpBox.Controls.Add(this.progressBar1);
            this.GrpBox.Controls.Add(this.GrdLOPCalculation);
            this.GrpBox.Controls.Add(this.label1);
            this.GrpBox.Controls.Add(this.CmbCategory);
            this.GrpBox.Controls.Add(this.LblCategory);
            this.GrpBox.Controls.Add(this.BtnProcess);
            this.GrpBox.Controls.Add(this.LblS4);
            this.GrpBox.Controls.Add(this.LblS3);
            this.GrpBox.Controls.Add(this.LblYear);
            this.GrpBox.Controls.Add(this.CmbMonth);
            this.GrpBox.Controls.Add(this.TxtYear);
            this.GrpBox.Controls.Add(this.LblMonth);
            this.GrpBox.Location = new System.Drawing.Point(4, 2);
            this.GrpBox.Name = "GrpBox";
            this.GrpBox.Size = new System.Drawing.Size(901, 569);
            this.GrpBox.TabIndex = 0;
            this.GrpBox.TabStop = false;
            // 
            // BtnExport
            // 
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(432, 522);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(137, 34);
            this.BtnExport.TabIndex = 7;
            this.BtnExport.Text = "&Export to Excel";
            this.BtnExport.UseVisualStyleBackColor = true;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(339, 522);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 84;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // progressBar1
            // 
            this.progressBar1.Location = new System.Drawing.Point(736, 537);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(150, 26);
            this.progressBar1.TabIndex = 83;
            this.progressBar1.Visible = false;
            // 
            // GrdLOPCalculation
            // 
            this.GrdLOPCalculation.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdLOPCalculation.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdLOPCalculation.ColumnHeadersHeight = 40;
            this.GrdLOPCalculation.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdLOPCalculation.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.EmployeeCode,
            this.EmployeeName,
            this.TotalDays,
            this.NoofHloidays,
            this.WorkedDays,
            this.PrevAbsentDays,
            this.AbsentDays,
            this.PaidHolidays,
            this.LeaveLOPAmount,
            this.LateCount,
            this.LateCountLOPAmount,
            this.Less8Hrs,
            this.Less8HrsLOPAmount});
            this.GrdLOPCalculation.GridColor = System.Drawing.Color.Black;
            this.GrdLOPCalculation.Location = new System.Drawing.Point(14, 88);
            this.GrdLOPCalculation.Name = "GrdLOPCalculation";
            this.GrdLOPCalculation.RowHeadersWidth = 70;
            this.GrdLOPCalculation.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdLOPCalculation.Size = new System.Drawing.Size(872, 428);
            this.GrdLOPCalculation.TabIndex = 82;
            this.GrdLOPCalculation.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdLOPCalculation_RowsAdded);
            this.GrdLOPCalculation.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdLOPCalculation_RowsRemoved);
            this.GrdLOPCalculation.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdLOPCalculation_KeyDown);
            // 
            // EmployeeCode
            // 
            this.EmployeeCode.Frozen = true;
            this.EmployeeCode.HeaderText = "Employee Code";
            this.EmployeeCode.Name = "EmployeeCode";
            this.EmployeeCode.ReadOnly = true;
            this.EmployeeCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeCode.Width = 75;
            // 
            // EmployeeName
            // 
            this.EmployeeName.Frozen = true;
            this.EmployeeName.HeaderText = "Employee Name";
            this.EmployeeName.Name = "EmployeeName";
            this.EmployeeName.ReadOnly = true;
            this.EmployeeName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EmployeeName.Width = 200;
            // 
            // TotalDays
            // 
            this.TotalDays.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.TotalDays.DefaultCellStyle = dataGridViewCellStyle2;
            this.TotalDays.HeaderText = "Total Days";
            this.TotalDays.Name = "TotalDays";
            this.TotalDays.ReadOnly = true;
            this.TotalDays.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // NoofHloidays
            // 
            this.NoofHloidays.DecimalLength = 2;
            dataGridViewCellStyle3.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle3.Format = "F2";
            this.NoofHloidays.DefaultCellStyle = dataGridViewCellStyle3;
            this.NoofHloidays.HeaderText = "No. of Hloidays";
            this.NoofHloidays.Name = "NoofHloidays";
            this.NoofHloidays.ReadOnly = true;
            this.NoofHloidays.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.NoofHloidays.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // WorkedDays
            // 
            this.WorkedDays.DecimalLength = 2;
            dataGridViewCellStyle4.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle4.Format = "F2";
            this.WorkedDays.DefaultCellStyle = dataGridViewCellStyle4;
            this.WorkedDays.HeaderText = "Worked Days";
            this.WorkedDays.Name = "WorkedDays";
            this.WorkedDays.ReadOnly = true;
            this.WorkedDays.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // PrevAbsentDays
            // 
            this.PrevAbsentDays.DecimalLength = 2;
            dataGridViewCellStyle5.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle5.Format = "F2";
            this.PrevAbsentDays.DefaultCellStyle = dataGridViewCellStyle5;
            this.PrevAbsentDays.HeaderText = "Prev. Absent Days";
            this.PrevAbsentDays.Name = "PrevAbsentDays";
            this.PrevAbsentDays.ReadOnly = true;
            this.PrevAbsentDays.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // AbsentDays
            // 
            this.AbsentDays.DecimalLength = 2;
            dataGridViewCellStyle6.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle6.Format = "F2";
            this.AbsentDays.DefaultCellStyle = dataGridViewCellStyle6;
            this.AbsentDays.HeaderText = "Absent Days";
            this.AbsentDays.Name = "AbsentDays";
            this.AbsentDays.ReadOnly = true;
            this.AbsentDays.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // PaidHolidays
            // 
            this.PaidHolidays.DecimalLength = 2;
            dataGridViewCellStyle7.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle7.Format = "F2";
            this.PaidHolidays.DefaultCellStyle = dataGridViewCellStyle7;
            this.PaidHolidays.HeaderText = "Paid Holidays";
            this.PaidHolidays.Name = "PaidHolidays";
            this.PaidHolidays.ReadOnly = true;
            this.PaidHolidays.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // LeaveLOPAmount
            // 
            this.LeaveLOPAmount.DecimalLength = 2;
            dataGridViewCellStyle8.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle8.Format = "F2";
            this.LeaveLOPAmount.DefaultCellStyle = dataGridViewCellStyle8;
            this.LeaveLOPAmount.HeaderText = "Leave LOP Amount";
            this.LeaveLOPAmount.Name = "LeaveLOPAmount";
            this.LeaveLOPAmount.ReadOnly = true;
            this.LeaveLOPAmount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // LateCount
            // 
            this.LateCount.DecimalLength = 2;
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle9.Format = "F2";
            this.LateCount.DefaultCellStyle = dataGridViewCellStyle9;
            this.LateCount.HeaderText = "Late Count";
            this.LateCount.Name = "LateCount";
            this.LateCount.ReadOnly = true;
            this.LateCount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // LateCountLOPAmount
            // 
            this.LateCountLOPAmount.DecimalLength = 2;
            dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle10.Format = "F2";
            this.LateCountLOPAmount.DefaultCellStyle = dataGridViewCellStyle10;
            this.LateCountLOPAmount.HeaderText = "Late Count LOP Amount";
            this.LateCountLOPAmount.Name = "LateCountLOPAmount";
            this.LateCountLOPAmount.ReadOnly = true;
            this.LateCountLOPAmount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Less8Hrs
            // 
            dataGridViewCellStyle11.Format = "F0";
            this.Less8Hrs.DefaultCellStyle = dataGridViewCellStyle11;
            this.Less8Hrs.HeaderText = "< 8 Hours Mins.";
            this.Less8Hrs.Name = "Less8Hrs";
            this.Less8Hrs.ReadOnly = true;
            this.Less8Hrs.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Less8Hrs.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Less8HrsLOPAmount
            // 
            this.Less8HrsLOPAmount.DecimalLength = 2;
            dataGridViewCellStyle12.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle12.Format = "F2";
            this.Less8HrsLOPAmount.DefaultCellStyle = dataGridViewCellStyle12;
            this.Less8HrsLOPAmount.HeaderText = "< 8 Hours LOP Amount";
            this.Less8HrsLOPAmount.Name = "Less8HrsLOPAmount";
            this.Less8HrsLOPAmount.ReadOnly = true;
            this.Less8HrsLOPAmount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(222, 40);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(15, 18);
            this.label1.TabIndex = 81;
            this.label1.Text = "*";
            // 
            // CmbCategory
            // 
            this.CmbCategory.BackColor = System.Drawing.SystemColors.Window;
            this.CmbCategory.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbCategory.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbCategory.FormattingEnabled = true;
            this.CmbCategory.Items.AddRange(new object[] {
            "Employee",
            "Consultant"});
            this.CmbCategory.Location = new System.Drawing.Point(95, 37);
            this.CmbCategory.Name = "CmbCategory";
            this.CmbCategory.Size = new System.Drawing.Size(121, 26);
            this.CmbCategory.TabIndex = 80;
            this.CmbCategory.Tag = "S Category";
            // 
            // LblCategory
            // 
            this.LblCategory.AutoSize = true;
            this.LblCategory.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblCategory.Location = new System.Drawing.Point(19, 40);
            this.LblCategory.Name = "LblCategory";
            this.LblCategory.Size = new System.Drawing.Size(70, 18);
            this.LblCategory.TabIndex = 79;
            this.LblCategory.Text = "Category :";
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(754, 32);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 74;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // LblS4
            // 
            this.LblS4.AutoSize = true;
            this.LblS4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS4.ForeColor = System.Drawing.Color.Blue;
            this.LblS4.Location = new System.Drawing.Point(671, 40);
            this.LblS4.Name = "LblS4";
            this.LblS4.Size = new System.Drawing.Size(15, 18);
            this.LblS4.TabIndex = 78;
            this.LblS4.Text = "*";
            // 
            // LblS3
            // 
            this.LblS3.AutoSize = true;
            this.LblS3.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS3.ForeColor = System.Drawing.Color.Blue;
            this.LblS3.Location = new System.Drawing.Point(483, 39);
            this.LblS3.Name = "LblS3";
            this.LblS3.Size = new System.Drawing.Size(15, 18);
            this.LblS3.TabIndex = 77;
            this.LblS3.Text = "*";
            // 
            // LblYear
            // 
            this.LblYear.AutoSize = true;
            this.LblYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblYear.Location = new System.Drawing.Point(517, 39);
            this.LblYear.Name = "LblYear";
            this.LblYear.Size = new System.Drawing.Size(41, 18);
            this.LblYear.TabIndex = 76;
            this.LblYear.Text = "Year :";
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
            this.CmbMonth.Location = new System.Drawing.Point(352, 36);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(125, 26);
            this.CmbMonth.TabIndex = 72;
            this.CmbMonth.Tag = "S Month";
            // 
            // TxtYear
            // 
            this.TxtYear.BackColor = System.Drawing.SystemColors.Window;
            this.TxtYear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtYear.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtYear.Location = new System.Drawing.Point(565, 37);
            this.TxtYear.MaxLength = 4;
            this.TxtYear.Name = "TxtYear";
            this.TxtYear.Size = new System.Drawing.Size(100, 26);
            this.TxtYear.TabIndex = 73;
            this.TxtYear.Tag = "N Year";
            this.TxtYear.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtYear_KeyPress);
            this.TxtYear.Validated += new System.EventHandler(this.TxtYear_Validated);
            // 
            // LblMonth
            // 
            this.LblMonth.AutoSize = true;
            this.LblMonth.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMonth.Location = new System.Drawing.Point(294, 39);
            this.LblMonth.Name = "LblMonth";
            this.LblMonth.Size = new System.Drawing.Size(56, 18);
            this.LblMonth.TabIndex = 75;
            this.LblMonth.Text = "Month :";
            // 
            // FrmLOPCalculation
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(910, 579);
            this.Controls.Add(this.GrpBox);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmLOPCalculation";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "LOP Calaculation";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmLOPCalculation_FormClosing);
            this.Load += new System.EventHandler(this.FrmLOPCalculation_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmLOPCalculation_KeyPress);
            this.GrpBox.ResumeLayout(false);
            this.GrpBox.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdLOPCalculation)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpBox;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.ComboBox CmbCategory;
        private System.Windows.Forms.Label LblCategory;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.Label LblS4;
        private System.Windows.Forms.Label LblS3;
        private System.Windows.Forms.Label LblYear;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.TextBox TxtYear;
        private System.Windows.Forms.Label LblMonth;
        private DataGridViewEx GrdLOPCalculation;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn EmployeeName;
        private TNumEditDataGridViewColumn TotalDays;
        private TNumEditDataGridViewColumn NoofHloidays;
        private TNumEditDataGridViewColumn WorkedDays;
        private TNumEditDataGridViewColumn PrevAbsentDays;
        private TNumEditDataGridViewColumn AbsentDays;
        private TNumEditDataGridViewColumn PaidHolidays;
        private TNumEditDataGridViewColumn LeaveLOPAmount;
        private TNumEditDataGridViewColumn LateCount;
        private TNumEditDataGridViewColumn LateCountLOPAmount;
        private System.Windows.Forms.DataGridViewTextBoxColumn Less8Hrs;
        private TNumEditDataGridViewColumn Less8HrsLOPAmount;
    }
}