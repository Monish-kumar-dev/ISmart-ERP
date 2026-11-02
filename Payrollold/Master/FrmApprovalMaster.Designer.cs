namespace SWOT_MFG
{
    partial class FrmApprovalMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmApprovalMaster));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.LblInsertRow = new System.Windows.Forms.Label();
            this.LblDeleteRow = new System.Windows.Forms.Label();
            this.LblHelp1 = new System.Windows.Forms.Label();
            this.GrdApproval = new SWOT_MFG.DataGridViewEx();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Department = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.Activity = new System.Windows.Forms.DataGridViewComboBoxColumn();
            this.FirstLevelApprovalCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.FirstLevelApproval = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ScondLevelApprovalCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.SecondLevelApproval = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ThirdLevelApprovalCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.ThirdLevelApproval = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.groupBox1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdApproval)).BeginInit();
            this.SuspendLayout();
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(458, 397);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(101, 34);
            this.BtnCancel.TabIndex = 2;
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
            this.BtnSubmit.Location = new System.Drawing.Point(357, 397);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(101, 34);
            this.BtnSubmit.TabIndex = 1;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.LblInsertRow);
            this.groupBox1.Controls.Add(this.LblDeleteRow);
            this.groupBox1.Controls.Add(this.LblHelp1);
            this.groupBox1.Controls.Add(this.BtnCancel);
            this.groupBox1.Controls.Add(this.BtnSubmit);
            this.groupBox1.Controls.Add(this.GrdApproval);
            this.groupBox1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox1.Location = new System.Drawing.Point(8, 2);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(917, 442);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            // 
            // LblInsertRow
            // 
            this.LblInsertRow.AutoSize = true;
            this.LblInsertRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblInsertRow.ForeColor = System.Drawing.Color.Blue;
            this.LblInsertRow.Location = new System.Drawing.Point(455, 18);
            this.LblInsertRow.Name = "LblInsertRow";
            this.LblInsertRow.Size = new System.Drawing.Size(150, 18);
            this.LblInsertRow.TabIndex = 4;
            this.LblInsertRow.Text = "Press F3 For Insert Row";
            this.LblInsertRow.Visible = false;
            // 
            // LblDeleteRow
            // 
            this.LblDeleteRow.AutoSize = true;
            this.LblDeleteRow.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblDeleteRow.ForeColor = System.Drawing.Color.Blue;
            this.LblDeleteRow.Location = new System.Drawing.Point(739, 18);
            this.LblDeleteRow.Name = "LblDeleteRow";
            this.LblDeleteRow.Size = new System.Drawing.Size(156, 18);
            this.LblDeleteRow.TabIndex = 5;
            this.LblDeleteRow.Text = "Press F2 For Delete Row";
            this.LblDeleteRow.Visible = false;
            // 
            // LblHelp1
            // 
            this.LblHelp1.AutoSize = true;
            this.LblHelp1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp1.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp1.Location = new System.Drawing.Point(84, 19);
            this.LblHelp1.Name = "LblHelp1";
            this.LblHelp1.Size = new System.Drawing.Size(113, 18);
            this.LblHelp1.TabIndex = 3;
            this.LblHelp1.Text = "Press F1 For Help";
            this.LblHelp1.Visible = false;
            // 
            // GrdApproval
            // 
            this.GrdApproval.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdApproval.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdApproval.ColumnHeadersHeight = 40;
            this.GrdApproval.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdApproval.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.Department,
            this.Activity,
            this.FirstLevelApprovalCode,
            this.FirstLevelApproval,
            this.ScondLevelApprovalCode,
            this.SecondLevelApproval,
            this.ThirdLevelApprovalCode,
            this.ThirdLevelApproval});
            this.GrdApproval.GridColor = System.Drawing.Color.Black;
            this.GrdApproval.Location = new System.Drawing.Point(14, 37);
            this.GrdApproval.Name = "GrdApproval";
            this.GrdApproval.RowHeadersWidth = 70;
            this.GrdApproval.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdApproval.Size = new System.Drawing.Size(888, 336);
            this.GrdApproval.TabIndex = 0;
            this.GrdApproval.Tag = "OSSOSOOOO";
            this.GrdApproval.CellDoubleClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdApproval_CellDoubleClick);
            this.GrdApproval.CellEnter += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdApproval_CellEnter);
            this.GrdApproval.CellLeave += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdApproval_CellLeave);
            this.GrdApproval.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdApproval_RowsAdded);
            this.GrdApproval.KeyDown += new System.Windows.Forms.KeyEventHandler(this.GrdApproval_KeyDown);
            this.GrdApproval.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.GrdApproval_KeyPress);
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.HeaderText = "DepartmentCode";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentCode.Visible = false;
            // 
            // Department
            // 
            this.Department.HeaderText = "Department";
            this.Department.Name = "Department";
            this.Department.ReadOnly = true;
            this.Department.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.Department.Width = 175;
            // 
            // Activity
            // 
            this.Activity.DisplayStyleForCurrentCellOnly = true;
            this.Activity.HeaderText = "Activity";
            this.Activity.Items.AddRange(new object[] {
            "Daily Time Sheet",
            "Leave Request",
            "Loan Request",
            "Resignation Request",
            "OT Request",
            "Permission Request",
            "Salary Process",
            "Purchase Order",
            "Project Intialization"});
            this.Activity.Name = "Activity";
            this.Activity.Width = 175;
            // 
            // FirstLevelApprovalCode
            // 
            this.FirstLevelApprovalCode.HeaderText = "First Level Approval Code";
            this.FirstLevelApprovalCode.Name = "FirstLevelApprovalCode";
            this.FirstLevelApprovalCode.ReadOnly = true;
            this.FirstLevelApprovalCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.FirstLevelApprovalCode.Visible = false;
            // 
            // FirstLevelApproval
            // 
            this.FirstLevelApproval.HeaderText = "First Level Approval";
            this.FirstLevelApproval.Name = "FirstLevelApproval";
            this.FirstLevelApproval.ReadOnly = true;
            this.FirstLevelApproval.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.FirstLevelApproval.Width = 150;
            // 
            // ScondLevelApprovalCode
            // 
            this.ScondLevelApprovalCode.HeaderText = "Scond Level Approval Code";
            this.ScondLevelApprovalCode.Name = "ScondLevelApprovalCode";
            this.ScondLevelApprovalCode.ReadOnly = true;
            this.ScondLevelApprovalCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ScondLevelApprovalCode.Visible = false;
            // 
            // SecondLevelApproval
            // 
            this.SecondLevelApproval.HeaderText = "Second Level Approval";
            this.SecondLevelApproval.Name = "SecondLevelApproval";
            this.SecondLevelApproval.ReadOnly = true;
            this.SecondLevelApproval.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.SecondLevelApproval.Width = 150;
            // 
            // ThirdLevelApprovalCode
            // 
            this.ThirdLevelApprovalCode.HeaderText = "Third Level Approval Code";
            this.ThirdLevelApprovalCode.Name = "ThirdLevelApprovalCode";
            this.ThirdLevelApprovalCode.ReadOnly = true;
            this.ThirdLevelApprovalCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ThirdLevelApprovalCode.Visible = false;
            // 
            // ThirdLevelApproval
            // 
            this.ThirdLevelApproval.HeaderText = "Third Level Approval";
            this.ThirdLevelApproval.Name = "ThirdLevelApproval";
            this.ThirdLevelApproval.ReadOnly = true;
            this.ThirdLevelApproval.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.ThirdLevelApproval.Width = 150;
            // 
            // FrmApprovalMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 18F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(238)))), ((int)(((byte)(239)))));
            this.ClientSize = new System.Drawing.Size(932, 453);
            this.Controls.Add(this.groupBox1);
            this.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.FixedSingle;
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.Margin = new System.Windows.Forms.Padding(4);
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmApprovalMaster";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Approval Master";
            this.Activated += new System.EventHandler(this.FrmApprovalMaster_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmApprovalMaster_FormClosing);
            this.Load += new System.EventHandler(this.FrmApprovalMaster_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmApprovalMaster_KeyPress);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdApproval)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private DataGridViewEx GrdApproval;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Label LblInsertRow;
        private System.Windows.Forms.Label LblDeleteRow;
        private System.Windows.Forms.Label LblHelp1;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn Department;
        private System.Windows.Forms.DataGridViewComboBoxColumn Activity;
        private System.Windows.Forms.DataGridViewTextBoxColumn FirstLevelApprovalCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn FirstLevelApproval;
        private System.Windows.Forms.DataGridViewTextBoxColumn ScondLevelApprovalCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn SecondLevelApproval;
        private System.Windows.Forms.DataGridViewTextBoxColumn ThirdLevelApprovalCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn ThirdLevelApproval;
    }
}