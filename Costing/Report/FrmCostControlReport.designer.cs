namespace SWOT_MFG
{
    partial class FrmCostControlReport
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
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle2 = new System.Windows.Forms.DataGridViewCellStyle();
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle3 = new System.Windows.Forms.DataGridViewCellStyle();
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmCostControlReport));
            this.tabControl1 = new System.Windows.Forms.TabControl();
            this.Add = new System.Windows.Forms.TabPage();
            this.GrdCostControlRpt = new SWOT_MFG.DataGridViewEx();
            this.ProductNo = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ProductName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CustCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.CustName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.SuppliedQty = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.BtnExport = new System.Windows.Forms.Button();
            this.BtnProcess = new System.Windows.Forms.Button();
            this.dateTimePicker1 = new System.Windows.Forms.DateTimePicker();
            this.txtRevDate = new System.Windows.Forms.TextBox();
            this.label5 = new System.Windows.Forms.Label();
            this.Txtyear = new System.Windows.Forms.TextBox();
            this.CmbAllParticular = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.CmbPriceFix = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.CmbMonth = new System.Windows.Forms.ComboBox();
            this.tabControl1.SuspendLayout();
            this.Add.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostControlRpt)).BeginInit();
            this.SuspendLayout();
            // 
            // tabControl1
            // 
            this.tabControl1.Controls.Add(this.Add);
            this.tabControl1.Location = new System.Drawing.Point(4, 3);
            this.tabControl1.Name = "tabControl1";
            this.tabControl1.SelectedIndex = 0;
            this.tabControl1.Size = new System.Drawing.Size(901, 465);
            this.tabControl1.TabIndex = 0;
            // 
            // Add
            // 
            this.Add.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.Add.Controls.Add(this.GrdCostControlRpt);
            this.Add.Controls.Add(this.BtnExport);
            this.Add.Controls.Add(this.BtnProcess);
            this.Add.Controls.Add(this.dateTimePicker1);
            this.Add.Controls.Add(this.txtRevDate);
            this.Add.Controls.Add(this.label5);
            this.Add.Controls.Add(this.Txtyear);
            this.Add.Controls.Add(this.CmbAllParticular);
            this.Add.Controls.Add(this.label4);
            this.Add.Controls.Add(this.label3);
            this.Add.Controls.Add(this.CmbPriceFix);
            this.Add.Controls.Add(this.label2);
            this.Add.Controls.Add(this.label1);
            this.Add.Controls.Add(this.CmbMonth);
            this.Add.Location = new System.Drawing.Point(4, 22);
            this.Add.Name = "Add";
            this.Add.Padding = new System.Windows.Forms.Padding(3);
            this.Add.Size = new System.Drawing.Size(893, 439);
            this.Add.TabIndex = 0;
            this.Add.Text = "Cost Control Report";
            // 
            // GrdCostControlRpt
            // 
            this.GrdCostControlRpt.BackgroundColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdCostControlRpt.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdCostControlRpt.ColumnHeadersHeight = 40;
            this.GrdCostControlRpt.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdCostControlRpt.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.ProductNo,
            this.ProductName,
            this.CustCode,
            this.CustName,
            this.SuppliedQty});
            this.GrdCostControlRpt.GridColor = System.Drawing.Color.Black;
            this.GrdCostControlRpt.Location = new System.Drawing.Point(8, 136);
            this.GrdCostControlRpt.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.GrdCostControlRpt.Name = "GrdCostControlRpt";
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.False;
            this.GrdCostControlRpt.RowHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdCostControlRpt.RowHeadersWidth = 70;
            dataGridViewCellStyle3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrdCostControlRpt.RowsDefaultCellStyle = dataGridViewCellStyle3;
            this.GrdCostControlRpt.Size = new System.Drawing.Size(877, 297);
            this.GrdCostControlRpt.TabIndex = 59;
            this.GrdCostControlRpt.Tag = "";
            this.GrdCostControlRpt.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdCostControlRpt_RowsAdded);
            this.GrdCostControlRpt.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdCostControlRpt_RowsRemoved);
            // 
            // ProductNo
            // 
            this.ProductNo.HeaderText = "Product No";
            this.ProductNo.Name = "ProductNo";
            this.ProductNo.Width = 150;
            // 
            // ProductName
            // 
            this.ProductName.HeaderText = "Product Name";
            this.ProductName.Name = "ProductName";
            this.ProductName.Width = 200;
            // 
            // CustCode
            // 
            this.CustCode.HeaderText = "Customer Code";
            this.CustCode.Name = "CustCode";
            // 
            // CustName
            // 
            this.CustName.HeaderText = "Customer Name";
            this.CustName.Name = "CustName";
            this.CustName.Width = 200;
            // 
            // SuppliedQty
            // 
            this.SuppliedQty.HeaderText = "Supplied Qty";
            this.SuppliedQty.Name = "SuppliedQty";
            this.SuppliedQty.Width = 120;
            // 
            // BtnExport
            // 
            this.BtnExport.BackColor = System.Drawing.Color.White;
            this.BtnExport.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnExport.BackgroundImage")));
            this.BtnExport.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnExport.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnExport.ForeColor = System.Drawing.Color.White;
            this.BtnExport.Location = new System.Drawing.Point(752, 79);
            this.BtnExport.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnExport.Name = "BtnExport";
            this.BtnExport.Size = new System.Drawing.Size(98, 33);
            this.BtnExport.TabIndex = 58;
            this.BtnExport.Text = "&Export";
            this.BtnExport.UseVisualStyleBackColor = false;
            this.BtnExport.Click += new System.EventHandler(this.BtnExport_Click);
            // 
            // BtnProcess
            // 
            this.BtnProcess.BackColor = System.Drawing.Color.White;
            this.BtnProcess.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnProcess.BackgroundImage")));
            this.BtnProcess.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnProcess.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnProcess.ForeColor = System.Drawing.Color.White;
            this.BtnProcess.Location = new System.Drawing.Point(752, 29);
            this.BtnProcess.Margin = new System.Windows.Forms.Padding(5, 2, 5, 2);
            this.BtnProcess.Name = "BtnProcess";
            this.BtnProcess.Size = new System.Drawing.Size(98, 33);
            this.BtnProcess.TabIndex = 57;
            this.BtnProcess.Text = "&Process";
            this.BtnProcess.UseVisualStyleBackColor = false;
            this.BtnProcess.Click += new System.EventHandler(this.BtnProcess_Click);
            // 
            // dateTimePicker1
            // 
            this.dateTimePicker1.Location = new System.Drawing.Point(617, 71);
            this.dateTimePicker1.Name = "dateTimePicker1";
            this.dateTimePicker1.Size = new System.Drawing.Size(19, 20);
            this.dateTimePicker1.TabIndex = 56;
            this.dateTimePicker1.Visible = false;
            // 
            // txtRevDate
            // 
            this.txtRevDate.BackColor = System.Drawing.Color.White;
            this.txtRevDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txtRevDate.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txtRevDate.Location = new System.Drawing.Point(505, 71);
            this.txtRevDate.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.txtRevDate.MaxLength = 50;
            this.txtRevDate.Name = "txtRevDate";
            this.txtRevDate.Size = new System.Drawing.Size(114, 21);
            this.txtRevDate.TabIndex = 55;
            this.txtRevDate.Tag = "S  Prod.No / Part No";
            // 
            // label5
            // 
            this.label5.AutoSize = true;
            this.label5.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label5.Location = new System.Drawing.Point(433, 71);
            this.label5.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label5.Name = "label5";
            this.label5.Size = new System.Drawing.Size(63, 15);
            this.label5.TabIndex = 54;
            this.label5.Tag = "";
            this.label5.Text = "Rev Date :";
            // 
            // Txtyear
            // 
            this.Txtyear.BackColor = System.Drawing.Color.White;
            this.Txtyear.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.Txtyear.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Txtyear.Location = new System.Drawing.Point(505, 33);
            this.Txtyear.Margin = new System.Windows.Forms.Padding(5, 3, 5, 3);
            this.Txtyear.MaxLength = 50;
            this.Txtyear.Name = "Txtyear";
            this.Txtyear.Size = new System.Drawing.Size(114, 21);
            this.Txtyear.TabIndex = 53;
            this.Txtyear.Tag = "S  Prod.No / Part No";
            // 
            // CmbAllParticular
            // 
            this.CmbAllParticular.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbAllParticular.FormattingEnabled = true;
            this.CmbAllParticular.Items.AddRange(new object[] {
            "Others",
            "Genusure"});
            this.CmbAllParticular.Location = new System.Drawing.Point(152, 97);
            this.CmbAllParticular.Name = "CmbAllParticular";
            this.CmbAllParticular.Size = new System.Drawing.Size(153, 21);
            this.CmbAllParticular.TabIndex = 52;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label4.Location = new System.Drawing.Point(105, 97);
            this.label4.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(39, 15);
            this.label4.TabIndex = 51;
            this.label4.Tag = "";
            this.label4.Text = "Type :";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.Location = new System.Drawing.Point(397, 35);
            this.label3.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(93, 15);
            this.label3.TabIndex = 50;
            this.label3.Tag = "";
            this.label3.Text = "Schedule Year :";
            // 
            // CmbPriceFix
            // 
            this.CmbPriceFix.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CmbPriceFix.FormattingEnabled = true;
            this.CmbPriceFix.Items.AddRange(new object[] {
            "Customer"});
            this.CmbPriceFix.Location = new System.Drawing.Point(152, 65);
            this.CmbPriceFix.Name = "CmbPriceFix";
            this.CmbPriceFix.Size = new System.Drawing.Size(153, 21);
            this.CmbPriceFix.TabIndex = 49;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.Location = new System.Drawing.Point(69, 65);
            this.label2.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(76, 15);
            this.label2.TabIndex = 48;
            this.label2.Tag = "";
            this.label2.Text = "Price Fix By :";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label1.Location = new System.Drawing.Point(42, 32);
            this.label1.Margin = new System.Windows.Forms.Padding(5, 0, 5, 0);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(103, 15);
            this.label1.TabIndex = 47;
            this.label1.Tag = "";
            this.label1.Text = "Schedule Month :";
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
            this.CmbMonth.Location = new System.Drawing.Point(152, 29);
            this.CmbMonth.Name = "CmbMonth";
            this.CmbMonth.Size = new System.Drawing.Size(153, 21);
            this.CmbMonth.TabIndex = 46;
            // 
            // FrmCostControlReport
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(228)))), ((int)(((byte)(238)))), ((int)(((byte)(250)))));
            this.ClientSize = new System.Drawing.Size(909, 470);
            this.Controls.Add(this.tabControl1);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.Name = "FrmCostControlReport";
            this.Text = "Cost Controller First Level";
            this.Load += new System.EventHandler(this.FrmCostControlReport_Load);
            this.tabControl1.ResumeLayout(false);
            this.Add.ResumeLayout(false);
            this.Add.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdCostControlRpt)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.TabControl tabControl1;
        private System.Windows.Forms.TabPage Add;
        private System.Windows.Forms.ComboBox CmbMonth;
        private System.Windows.Forms.ComboBox CmbAllParticular;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox CmbPriceFix;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DateTimePicker dateTimePicker1;
        private System.Windows.Forms.TextBox txtRevDate;
        private System.Windows.Forms.Label label5;
        private System.Windows.Forms.TextBox Txtyear;
        private System.Windows.Forms.Button BtnExport;
        private System.Windows.Forms.Button BtnProcess;
        private DataGridViewEx GrdCostControlRpt;
        private System.Windows.Forms.DataGridViewTextBoxColumn ProductNo;
        private System.Windows.Forms.DataGridViewTextBoxColumn ProductName;
        private System.Windows.Forms.DataGridViewTextBoxColumn CustCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn CustName;
        private System.Windows.Forms.DataGridViewTextBoxColumn SuppliedQty;
    }
}