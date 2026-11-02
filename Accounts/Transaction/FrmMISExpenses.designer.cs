namespace SWOT_MFG
{
    partial class FrmMISExpenses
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmMISExpenses));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle9 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle12 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle10 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle11 = new System.Windows.Forms.DataGridViewCellStyle();
            this.DTPTo = new System.Windows.Forms.DateTimePicker();
            this.DTPFrom = new System.Windows.Forms.DateTimePicker();
            this.txtdtto = new System.Windows.Forms.TextBox();
            this.txtdtfrom = new System.Windows.Forms.TextBox();
            this.LblFrom = new System.Windows.Forms.Label();
            this.LblTo = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnPrint = new System.Windows.Forms.Button();
            this.label4 = new System.Windows.Forms.Label();
            this.txtAccCategory = new System.Windows.Forms.TextBox();
            this.label1 = new System.Windows.Forms.Label();
            this.ChkAll = new System.Windows.Forms.CheckBox();
            this.progressBar1 = new System.Windows.Forms.ProgressBar();
            this.CmbAccCategory = new System.Windows.Forms.ComboBox();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.GrdAccount = new SWOT_MFG.DataGridViewEx();
            this.AccountCode = new System.Windows.Forms.DataGridViewLinkColumn();
            this.AccountName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Amount = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.LeaveRquestNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveRquestDate = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveType = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveFrom = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LeaveTo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ChkOpen = new System.Windows.Forms.CheckBox();
            ((System.ComponentModel.ISupportInitialize)(this.GrdAccount)).BeginInit();
            this.SuspendLayout();
            // 
            // DTPTo
            // 
            this.DTPTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTPTo.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPTo.Location = new System.Drawing.Point(635, 21);
            this.DTPTo.Margin = new System.Windows.Forms.Padding(4);
            this.DTPTo.Name = "DTPTo";
            this.DTPTo.Size = new System.Drawing.Size(23, 26);
            this.DTPTo.TabIndex = 14;
            this.DTPTo.ValueChanged += new System.EventHandler(this.DTPTo_ValueChanged);
            this.DTPTo.Validated += new System.EventHandler(this.DTPTo_Validated);
            // 
            // DTPFrom
            // 
            this.DTPFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTPFrom.Format = System.Windows.Forms.DateTimePickerFormat.Short;
            this.DTPFrom.Location = new System.Drawing.Point(255, 21);
            this.DTPFrom.Margin = new System.Windows.Forms.Padding(4);
            this.DTPFrom.Name = "DTPFrom";
            this.DTPFrom.Size = new System.Drawing.Size(21, 26);
            this.DTPFrom.TabIndex = 12;
            this.DTPFrom.ValueChanged += new System.EventHandler(this.DTPFrom_ValueChanged);
            // 
            // txtdtto
            // 
            this.txtdtto.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtdtto.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtdtto.Location = new System.Drawing.Point(504, 21);
            this.txtdtto.Margin = new System.Windows.Forms.Padding(4);
            this.txtdtto.MaxLength = 10;
            this.txtdtto.Name = "txtdtto";
            this.txtdtto.Size = new System.Drawing.Size(133, 26);
            this.txtdtto.TabIndex = 13;
            this.txtdtto.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtdtto_KeyPress);
            this.txtdtto.Leave += new System.EventHandler(this.txtdtto_Leave);
            // 
            // txtdtfrom
            // 
            this.txtdtfrom.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtdtfrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtdtfrom.Location = new System.Drawing.Point(127, 21);
            this.txtdtfrom.Margin = new System.Windows.Forms.Padding(4);
            this.txtdtfrom.MaxLength = 10;
            this.txtdtfrom.Name = "txtdtfrom";
            this.txtdtfrom.Size = new System.Drawing.Size(133, 26);
            this.txtdtfrom.TabIndex = 11;
            this.txtdtfrom.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtdtfrom_KeyPress);
            this.txtdtfrom.Leave += new System.EventHandler(this.txtdtfrom_Leave);
            // 
            // LblFrom
            // 
            this.LblFrom.AutoSize = true;
            this.LblFrom.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFrom.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.LblFrom.Location = new System.Drawing.Point(60, 24);
            this.LblFrom.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblFrom.Name = "LblFrom";
            this.LblFrom.Size = new System.Drawing.Size(56, 18);
            this.LblFrom.TabIndex = 15;
            this.LblFrom.Text = "From    :";
            // 
            // LblTo
            // 
            this.LblTo.AutoSize = true;
            this.LblTo.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblTo.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.LblTo.Location = new System.Drawing.Point(457, 24);
            this.LblTo.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblTo.Name = "LblTo";
            this.LblTo.Size = new System.Drawing.Size(38, 18);
            this.LblTo.TabIndex = 16;
            this.LblTo.Text = "To    :";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(397, 594);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(4);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 20;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // BtnPrint
            // 
            this.BtnPrint.BackColor = System.Drawing.Color.White;
            this.BtnPrint.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnPrint.BackgroundImage")));
            this.BtnPrint.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnPrint.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnPrint.ForeColor = System.Drawing.Color.White;
            this.BtnPrint.Location = new System.Drawing.Point(297, 594);
            this.BtnPrint.Margin = new System.Windows.Forms.Padding(4);
            this.BtnPrint.Name = "BtnPrint";
            this.BtnPrint.Size = new System.Drawing.Size(100, 34);
            this.BtnPrint.TabIndex = 19;
            this.BtnPrint.Text = "&Print";
            this.BtnPrint.UseVisualStyleBackColor = false;
            this.BtnPrint.Click += new System.EventHandler(this.BtnPrint_Click);
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(2, 117);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(123, 18);
            this.label4.TabIndex = 52;
            this.label4.Text = "Account Category :";
            // 
            // txtAccCategory
            // 
            this.txtAccCategory.BackColor = System.Drawing.SystemColors.Window;
            this.txtAccCategory.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtAccCategory.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtAccCategory.Location = new System.Drawing.Point(137, 117);
            this.txtAccCategory.MaxLength = 100;
            this.txtAccCategory.Name = "txtAccCategory";
            this.txtAccCategory.Size = new System.Drawing.Size(206, 26);
            this.txtAccCategory.TabIndex = 51;
            this.txtAccCategory.Tag = "";
            this.txtAccCategory.DoubleClick += new System.EventHandler(this.txtAccCategory_DoubleClick);
            this.txtAccCategory.KeyDown += new System.Windows.Forms.KeyEventHandler(this.txtAccCategory_KeyDown);
            this.txtAccCategory.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.txtAccCategory_KeyPress);
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(349, 119);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(113, 18);
            this.label1.TabIndex = 81;
            this.label1.Text = "Press F1 For Help";
            // 
            // ChkAll
            // 
            this.ChkAll.AutoSize = true;
            this.ChkAll.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkAll.Location = new System.Drawing.Point(487, 74);
            this.ChkAll.Name = "ChkAll";
            this.ChkAll.Size = new System.Drawing.Size(105, 22);
            this.ChkAll.TabIndex = 87;
            this.ChkAll.Text = "All Expenses";
            this.ChkAll.UseVisualStyleBackColor = true;
            this.ChkAll.CheckedChanged += new System.EventHandler(this.ChkAll_CheckedChanged);
            this.ChkAll.Click += new System.EventHandler(this.ChkAll_Click);
            this.ChkAll.KeyDown += new System.Windows.Forms.KeyEventHandler(this.ChkAll_KeyDown);
            this.ChkAll.MouseClick += new System.Windows.Forms.MouseEventHandler(this.ChkAll_MouseClick);
            // 
            // progressBar1
            // 
            this.progressBar1.Location = new System.Drawing.Point(580, 117);
            this.progressBar1.Name = "progressBar1";
            this.progressBar1.Size = new System.Drawing.Size(206, 26);
            this.progressBar1.TabIndex = 88;
            this.progressBar1.Visible = false;
            // 
            // CmbAccCategory
            // 
            this.CmbAccCategory.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.CmbAccCategory.FormattingEnabled = true;
            this.CmbAccCategory.Items.AddRange(new object[] {
            "Day To Day Expenses",
            "Employess Expenses",
            "Project Releated Expenses"});
            this.CmbAccCategory.Location = new System.Drawing.Point(731, 272);
            this.CmbAccCategory.Name = "CmbAccCategory";
            this.CmbAccCategory.Size = new System.Drawing.Size(55, 26);
            this.CmbAccCategory.TabIndex = 89;
            this.CmbAccCategory.Tag = "S Paty Type";
            this.CmbAccCategory.Visible = false;
            this.CmbAccCategory.SelectedIndexChanged += new System.EventHandler(this.CmbAccCategory_SelectedIndexChanged);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(474, 111);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(100, 34);
            this.BtnProcess.TabIndex = 104;
            this.BtnProcess.Text = "P&rocess";
            this.BtnProcess.UseVisualStyleBackColor = true;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // GrdAccount
            // 
            this.GrdAccount.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle9.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle9.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle9.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle9.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle9.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle9.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle9.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdAccount.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle9;
            this.GrdAccount.ColumnHeadersHeight = 40;
            this.GrdAccount.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdAccount.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.AccountCode,
            this.AccountName,
            this.Amount});
            this.GrdAccount.GridColor = System.Drawing.Color.Black;
            this.GrdAccount.Location = new System.Drawing.Point(69, 152);
            this.GrdAccount.Name = "GrdAccount";
            dataGridViewCellStyle12.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle12.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle12.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle12.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle12.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle12.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle12.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdAccount.RowHeadersDefaultCellStyle = dataGridViewCellStyle12;
            this.GrdAccount.RowHeadersWidth = 75;
            this.GrdAccount.Size = new System.Drawing.Size(656, 429);
            this.GrdAccount.TabIndex = 5;
            this.GrdAccount.Tag = "";
            this.GrdAccount.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdAccount_CellContentClick);
            this.GrdAccount.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdAccount_RowsAdded);
            this.GrdAccount.DoubleClick += new System.EventHandler(this.GrdAccount_DoubleClick);
            // 
            // AccountCode
            // 
            this.AccountCode.Frozen = true;
            this.AccountCode.HeaderText = "Account Code";
            this.AccountCode.Name = "AccountCode";
            this.AccountCode.ReadOnly = true;
            this.AccountCode.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            // 
            // AccountName
            // 
            dataGridViewCellStyle10.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleLeft;
            dataGridViewCellStyle10.Format = "F2";
            this.AccountName.DefaultCellStyle = dataGridViewCellStyle10;
            this.AccountName.Frozen = true;
            this.AccountName.HeaderText = "Account Name";
            this.AccountName.Name = "AccountName";
            this.AccountName.ReadOnly = true;
            this.AccountName.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.AccountName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.AccountName.Width = 325;
            // 
            // Amount
            // 
            this.Amount.AllowNegative = false;
            this.Amount.DecimalLength = 2;
            dataGridViewCellStyle11.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle11.Format = "F2";
            this.Amount.DefaultCellStyle = dataGridViewCellStyle11;
            this.Amount.Frozen = true;
            this.Amount.HeaderText = "Amount";
            this.Amount.MaxInputLength = 11;
            this.Amount.Name = "Amount";
            this.Amount.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Amount.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Amount.Width = 150;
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
            // ChkOpen
            // 
            this.ChkOpen.AutoSize = true;
            this.ChkOpen.Checked = true;
            this.ChkOpen.CheckState = System.Windows.Forms.CheckState.Checked;
            this.ChkOpen.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.ChkOpen.Location = new System.Drawing.Point(297, 74);
            this.ChkOpen.Name = "ChkOpen";
            this.ChkOpen.Size = new System.Drawing.Size(164, 22);
            this.ChkOpen.TabIndex = 105;
            this.ChkOpen.Text = "With Opening Balance";
            this.ChkOpen.UseVisualStyleBackColor = true;
            this.ChkOpen.CheckedChanged += new System.EventHandler(this.ChkOpen_CheckedChanged);
            this.ChkOpen.MouseClick += new System.Windows.Forms.MouseEventHandler(this.ChkOpen_MouseClick);
            // 
            // FrmMISExpenses
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(794, 658);
            this.Controls.Add(this.ChkOpen);
            this.Controls.Add(this.BtnProcess);
            this.Controls.Add(this.CmbAccCategory);
            this.Controls.Add(this.progressBar1);
            this.Controls.Add(this.ChkAll);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.label4);
            this.Controls.Add(this.txtAccCategory);
            this.Controls.Add(this.BtnCancel);
            this.Controls.Add(this.BtnPrint);
            this.Controls.Add(this.LblTo);
            this.Controls.Add(this.DTPTo);
            this.Controls.Add(this.DTPFrom);
            this.Controls.Add(this.txtdtto);
            this.Controls.Add(this.txtdtfrom);
            this.Controls.Add(this.LblFrom);
            this.Controls.Add(this.GrdAccount);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmMISExpenses";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "MIS Analysis Of Expenses";
            this.Load += new System.EventHandler(this.FrmMISExpenses_Load);
            ((System.ComponentModel.ISupportInitialize)(this.GrdAccount)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRquestNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveRquestDate;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveType;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveFrom;
        private System.Windows.Forms.DataGridViewTextBoxColumn LeaveTo;
        private DataGridViewEx GrdAccount;
        internal System.Windows.Forms.DateTimePicker DTPTo;
        internal System.Windows.Forms.DateTimePicker DTPFrom;
        internal System.Windows.Forms.TextBox txtdtto;
        internal System.Windows.Forms.TextBox txtdtfrom;
        internal System.Windows.Forms.Label LblFrom;
        internal System.Windows.Forms.Label LblTo;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnPrint;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.TextBox txtAccCategory;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DataGridViewLinkColumn AccountCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn AccountName;
        private TNumEditDataGridViewColumn Amount;
        private System.Windows.Forms.CheckBox ChkAll;
        private System.Windows.Forms.ProgressBar progressBar1;
        private System.Windows.Forms.ComboBox CmbAccCategory;
        private System.Windows.Forms.Button BtnProcess;
        private System.Windows.Forms.CheckBox ChkOpen;
    }
}