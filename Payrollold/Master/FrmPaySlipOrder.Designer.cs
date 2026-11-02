namespace SWOT_MFG
{
    partial class FrmPaySlipOrder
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmPaySlipOrder));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.GrpBox = new System.Windows.Forms.GroupBox();
            this.LblInsertRow = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.GrdPaySlipOrder = new SWOT_MFG.DataGridViewEx();
            this.PayElement = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ElementName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Column1 = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.Column4 = new SWOT_MFG.TNumEditDataGridViewColumn();
            this.Column2 = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.Column3 = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.EarningDeduction = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ShortName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrpBox.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPaySlipOrder)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(617, 477);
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
            this.BtnSubmit.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(516, 477);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 3;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // GrpBox
            // 
            this.GrpBox.Controls.Add(this.LblInsertRow);
            this.GrpBox.Controls.Add(this.LblDeleteRow);
            this.GrpBox.Controls.Add(this.LblHelp1);
            this.GrpBox.Controls.Add(this.BtnCancel);
            this.GrpBox.Controls.Add(this.GrdPaySlipOrder);
            this.GrpBox.Controls.Add(this.BtnSubmit);
            this.GrpBox.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpBox.Location = new System.Drawing.Point(5, 3);
            this.GrpBox.Name = "GrpBox";
            this.GrpBox.Size = new System.Drawing.Size(1216, 517);
            this.GrpBox.TabIndex = 5;
            this.GrpBox.TabStop = false;
            // 
            // LblInsertRow
            // 
            this.LblInsertRow.AutoSize = true;
            this.LblInsertRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsertRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsertRow.Location = new System.Drawing.Point(297, 19);
            this.LblInsertRow.Name = "LblInsertRow";
            this.LblInsertRow.Size = new System.Drawing.Size(150, 18);
            this.LblInsertRow.TabIndex = 9;
            this.LblInsertRow.Text = "Press F3 For Insert Row";
            this.LblInsertRow.Visible = false;
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(581, 19);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(156, 18);
            this.LblDeleteRow.TabIndex = 10;
            this.LblDeleteRow.Text = "Press F2 For Delete Row";
            this.LblDeleteRow.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(82, 19);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(113, 18);
            this.LblHelp1.TabIndex = 8;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // GrdPaySlipOrder
            // 
            this.GrdPaySlipOrder.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdPaySlipOrder.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdPaySlipOrder.ColumnHeadersHeight = 40;
            this.GrdPaySlipOrder.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdPaySlipOrder.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.PayElement,
            this.ElementName,
            this.Column1,
            this.Column4,
            this.Column2,
            this.Column3,
            this.EarningDeduction,
            this.ShortName});
            this.GrdPaySlipOrder.GridColor = System.Drawing.Color.Black;
            this.GrdPaySlipOrder.Location = new System.Drawing.Point(10, 38);
            this.GrdPaySlipOrder.Name = "GrdPaySlipOrder";
            this.GrdPaySlipOrder.RowHeadersWidth = 70;
            this.GrdPaySlipOrder.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdPaySlipOrder.Size = new System.Drawing.Size(1196, 433);
            this.GrdPaySlipOrder.TabIndex = 0;
            this.GrdPaySlipOrder.Tag = "SSSOSSSO";
            this.GrdPaySlipOrder.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdPaySlipOrder_CellContentClick);
            this.GrdPaySlipOrder.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdPaySlipOrder_CellDoubleClick);
            this.GrdPaySlipOrder.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdPaySlipOrder_CellEnter);
            this.GrdPaySlipOrder.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdPaySlipOrder_CellLeave);
            this.GrdPaySlipOrder.CellValidated += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdPaySlipOrder_CellValidated);
            this.GrdPaySlipOrder.DataError += new System.Windows.Forms.DataGridViewDataErrorEventHandler(this.GrdPaySlipOrder_DataError);
            this.GrdPaySlipOrder.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdPaySlipOrder_RowsAdded);
            this.GrdPaySlipOrder.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdPaySlipOrder_RowsRemoved);
            this.GrdPaySlipOrder.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdPaySlipOrder_KeyDown);
            this.GrdPaySlipOrder.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdPaySlipOrder_KeyPress);
            this.GrdPaySlipOrder.Validated += new System.EventHandler(this.GrdPaySlipOrder_Validated);
            // 
            // PayElement
            // 
            this.PayElement.HeaderText = "Pay Element";
            this.PayElement.Name = "PayElement";
            this.PayElement.ReadOnly = true;
            this.PayElement.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.PayElement.Width = 200;
            // 
            // ElementName
            // 
            this.ElementName.HeaderText = "Element Name";
            this.ElementName.Name = "ElementName";
            this.ElementName.ReadOnly = true;
            this.ElementName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ElementName.Width = 250;
            // 
            // Column1
            // 
            this.Column1.HeaderText = "Amount/Percentage";
            this.Column1.Items.AddRange(new object[] {
            "Percentage",
            "Amount"});
            this.Column1.Name = "Column1";
            this.Column1.Width = 150;
            // 
            // Column4
            // 
            this.Column4.AllowNegative = false;
            this.Column4.DecimalLength = 2;
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleRight;
            dataGridViewCellStyle2.Format = "F2";
            this.Column4.DefaultCellStyle = dataGridViewCellStyle2;
            this.Column4.HeaderText = "Value";
            this.Column4.Name = "Column4";
            this.Column4.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.Column4.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            // 
            // Column2
            // 
            this.Column2.HeaderText = "Monthly/Daily";
            this.Column2.Items.AddRange(new object[] {
            "Monthly",
            "Daily",
            "Annualy"});
            this.Column2.Name = "Column2";
            this.Column2.Width = 150;
            // 
            // Column3
            // 
            this.Column3.HeaderText = "Total/Worked Days";
            this.Column3.Items.AddRange(new object[] {
            "Total days",
            "Worked days",
            "Present days"});
            this.Column3.Name = "Column3";
            this.Column3.Width = 150;
            // 
            // EarningDeduction
            // 
            this.EarningDeduction.HeaderText = "Earning / Deduction";
            this.EarningDeduction.Name = "EarningDeduction";
            this.EarningDeduction.ReadOnly = true;
            this.EarningDeduction.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.EarningDeduction.Width = 200;
            // 
            // ShortName
            // 
            this.ShortName.HeaderText = "Short Name";
            this.ShortName.Name = "ShortName";
            this.ShortName.ReadOnly = true;
            this.ShortName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ShortName.Visible = false;
            this.ShortName.Width = 150;
            // 
            // FrmPaySlipOrder
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(1227, 532);
            this.Controls.Add(this.GrpBox);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmPaySlipOrder";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Pay Slip Order";
            this.Activated += new System.EventHandler(this.FrmPaySlipOrder_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmPaySlipOrder_FormClosing);
            this.Load += new System.EventHandler(this.FrmPaySlipOrder_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmPaySlipOrder_KeyPress);
            this.GrpBox.ResumeLayout(false);
            this.GrpBox.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdPaySlipOrder)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private DataGridViewEx GrdPaySlipOrder;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox GrpBox;
        private System.Windows.Forms.Label LblInsertRow;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.DataGridViewTextBoxColumn PayElement;
        private System.Windows.Forms.DataGridViewTextBoxColumn ElementName;
        private System.Windows.Forms.DataGridViewComboBoxColumn Column1;
        private TNumEditDataGridViewColumn Column4;
        private System.Windows.Forms.DataGridViewComboBoxColumn Column2;
        private System.Windows.Forms.DataGridViewComboBoxColumn Column3;
        private System.Windows.Forms.DataGridViewTextBoxColumn EarningDeduction;
        private System.Windows.Forms.DataGridViewTextBoxColumn ShortName;
    }
}