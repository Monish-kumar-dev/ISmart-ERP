namespace SWOT_MFG
{
    partial class FrmEmployeeInOut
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmEmployeeInOut));
            this.DTP1 = new System.Windows.Forms.DateTimePicker();
            this.LblDate = new System.Windows.Forms.Label();
            this.TxtDate = new System.Windows.Forms.TextBox();
            this.GrdINOUT = new SWOT_MFG.DataGridViewEx();
            this.IN = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.OUT = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.LblWorkedHrs = new System.Windows.Forms.Label();
            this.TxtWorkedHrs = new System.Windows.Forms.TextBox();
            this.LblFDate = new System.Windows.Forms.Label();
            ((System.ComponentModel.ISupportInitialize)(this.GrdINOUT)).BeginInit();
            this.SuspendLayout();
            // 
            // DTP1
            // 
            this.DTP1.CustomFormat = "dd/MMM/yyyy";
            this.DTP1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.DTP1.Format = System.Windows.Forms.DateTimePickerFormat.Custom;
            this.DTP1.Location = new System.Drawing.Point(223, 18);
            this.DTP1.Margin = new System.Windows.Forms.Padding(4);
            this.DTP1.Name = "DTP1";
            this.DTP1.Size = new System.Drawing.Size(20, 26);
            this.DTP1.TabIndex = 1;
            this.DTP1.ValueChanged += new System.EventHandler(this.DTP1_ValueChanged);
            // 
            // LblDate
            // 
            this.LblDate.AutoSize = true;
            this.LblDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDate.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblDate.Location = new System.Drawing.Point(96, 22);
            this.LblDate.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblDate.Name = "LblDate";
            this.LblDate.Size = new System.Drawing.Size(44, 18);
            this.LblDate.TabIndex = 4;
            this.LblDate.Text = "Date :";
            // 
            // TxtDate
            // 
            this.TxtDate.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtDate.Location = new System.Drawing.Point(144, 18);
            this.TxtDate.MaxLength = 10;
            this.TxtDate.Name = "TxtDate";
            this.TxtDate.Size = new System.Drawing.Size(100, 26);
            this.TxtDate.TabIndex = 0;
            this.TxtDate.TextChanged += new System.EventHandler(this.TxtDate_TextChanged);
            this.TxtDate.Enter += new System.EventHandler(this.TxtDate_Enter);
            this.TxtDate.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtDate_KeyPress);
            this.TxtDate.Leave += new System.EventHandler(this.TxtDate_Leave);
            // 
            // GrdINOUT
            // 
            this.GrdINOUT.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdINOUT.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdINOUT.ColumnHeadersHeight = 40;
            this.GrdINOUT.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdINOUT.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.IN,
            this.OUT});
            this.GrdINOUT.GridColor = System.Drawing.Color.Black;
            this.GrdINOUT.Location = new System.Drawing.Point(91, 60);
            this.GrdINOUT.Name = "GrdINOUT";
            dataGridViewCellStyle2.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle2.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            dataGridViewCellStyle2.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle2.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle2.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle2.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdINOUT.RowHeadersDefaultCellStyle = dataGridViewCellStyle2;
            this.GrdINOUT.RowHeadersWidth = 70;
            this.GrdINOUT.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdINOUT.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdINOUT.Size = new System.Drawing.Size(481, 427);
            this.GrdINOUT.TabIndex = 3;
            this.GrdINOUT.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdINOUT_RowsAdded);
            this.GrdINOUT.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdINOUT_RowsRemoved);
            this.GrdINOUT.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdINOUT_KeyDown);
            // 
            // IN
            // 
            this.IN.HeaderText = "IN";
            this.IN.Name = "IN";
            this.IN.ReadOnly = true;
            this.IN.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.IN.Width = 200;
            // 
            // OUT
            // 
            this.OUT.HeaderText = "OUT";
            this.OUT.Name = "OUT";
            this.OUT.ReadOnly = true;
            this.OUT.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.OUT.Width = 200;
            // 
            // LblWorkedHrs
            // 
            this.LblWorkedHrs.AutoSize = true;
            this.LblWorkedHrs.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblWorkedHrs.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblWorkedHrs.Location = new System.Drawing.Point(357, 22);
            this.LblWorkedHrs.Margin = new System.Windows.Forms.Padding(4, 0, 4, 0);
            this.LblWorkedHrs.Name = "LblWorkedHrs";
            this.LblWorkedHrs.Size = new System.Drawing.Size(90, 18);
            this.LblWorkedHrs.TabIndex = 6;
            this.LblWorkedHrs.Text = "Worked Hrs. :";
            // 
            // TxtWorkedHrs
            // 
            this.TxtWorkedHrs.BackColor = System.Drawing.Color.White;
            this.TxtWorkedHrs.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtWorkedHrs.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtWorkedHrs.Location = new System.Drawing.Point(448, 18);
            this.TxtWorkedHrs.Name = "TxtWorkedHrs";
            this.TxtWorkedHrs.ReadOnly = true;
            this.TxtWorkedHrs.Size = new System.Drawing.Size(123, 26);
            this.TxtWorkedHrs.TabIndex = 2;
            // 
            // LblFDate
            // 
            this.LblFDate.AutoSize = true;
            this.LblFDate.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblFDate.ForeColor = System.Drawing.Color.Blue;
            this.LblFDate.Location = new System.Drawing.Point(252, 22);
            this.LblFDate.Name = "LblFDate";
            this.LblFDate.Size = new System.Drawing.Size(98, 18);
            this.LblFDate.TabIndex = 5;
            this.LblFDate.Text = "(dd/MM/yyyy)";
            this.LblFDate.Visible = false;
            // 
            // FrmEmployeeInOut
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(662, 487);
            this.Controls.Add(this.LblFDate);
            this.Controls.Add(this.TxtWorkedHrs);
            this.Controls.Add(this.LblWorkedHrs);
            this.Controls.Add(this.GrdINOUT);
            this.Controls.Add(this.DTP1);
            this.Controls.Add(this.LblDate);
            this.Controls.Add(this.TxtDate);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmEmployeeInOut";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Employee In Out Details";
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmEmployeeInOut_FormClosing);
            this.Load += new System.EventHandler(this.FrmEmployeeInOut_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmEmployeeInOut_KeyPress);
            ((System.ComponentModel.ISupportInitialize)(this.GrdINOUT)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.DateTimePicker DTP1;
        private System.Windows.Forms.Label LblDate;
        private System.Windows.Forms.TextBox TxtDate;
        private DataGridViewEx GrdINOUT;
        private System.Windows.Forms.DataGridViewTextBoxColumn IN;
        private System.Windows.Forms.DataGridViewTextBoxColumn OUT;
        private System.Windows.Forms.Label LblWorkedHrs;
        private System.Windows.Forms.TextBox TxtWorkedHrs;
        private System.Windows.Forms.Label LblFDate;
    }
}