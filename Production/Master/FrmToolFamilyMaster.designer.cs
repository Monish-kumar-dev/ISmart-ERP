namespace SWOT_MFG
{
    partial class FrmToolFamilyMaster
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
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(FrmToolFamilyMaster));
            System.Windows.Forms.DataGridViewCellStyle dataGridViewCellStyle1 = new System.Windows.Forms.DataGridViewCellStyle();
            this.GrpAdd = new System.Windows.Forms.GroupBox();
            this.LblEmpCode = new System.Windows.Forms.Label();
            this.BtnSubmit = new System.Windows.Forms.Button();
            this.LblMandatory = new System.Windows.Forms.Label();
            this.TxtFamilyCode = new System.Windows.Forms.TextBox();
            this.TxtFamilyName = new System.Windows.Forms.TextBox();
            this.LblEmpName = new System.Windows.Forms.Label();
            this.LblS1 = new System.Windows.Forms.Label();
            this.LblS2 = new System.Windows.Forms.Label();
            this.BtnCancel = new System.Windows.Forms.Button();
            this.GrpEdit = new System.Windows.Forms.GroupBox();
            this.LblSEmpCode = new System.Windows.Forms.Label();
            this.LblHelp = new System.Windows.Forms.Label();
            this.GrdEmpType = new SWOT_MFG.DataGridViewEx();
            this.DepartmentCode = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.DepartmentName = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.GrdEdit = new System.Windows.Forms.DataGridViewImageColumn();
            this.GrdDelete = new System.Windows.Forms.DataGridViewImageColumn();
            this.TxtSFamilyCode = new System.Windows.Forms.TextBox();
            this.BtnShowAll = new System.Windows.Forms.Button();
            this.GrpAdd.SuspendLayout();
            this.GrpEdit.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmpType)).BeginInit();
            this.SuspendLayout();
            // 
            // GrpAdd
            // 
            this.GrpAdd.Controls.Add(this.LblEmpCode);
            this.GrpAdd.Controls.Add(this.BtnSubmit);
            this.GrpAdd.Controls.Add(this.LblMandatory);
            this.GrpAdd.Controls.Add(this.TxtFamilyCode);
            this.GrpAdd.Controls.Add(this.TxtFamilyName);
            this.GrpAdd.Controls.Add(this.LblEmpName);
            this.GrpAdd.Controls.Add(this.LblS1);
            this.GrpAdd.Controls.Add(this.LblS2);
            this.GrpAdd.Controls.Add(this.BtnCancel);
            this.GrpAdd.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpAdd.Location = new System.Drawing.Point(2, 2);
            this.GrpAdd.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Name = "GrpAdd";
            this.GrpAdd.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpAdd.Size = new System.Drawing.Size(633, 111);
            this.GrpAdd.TabIndex = 10;
            this.GrpAdd.TabStop = false;
            this.GrpAdd.Text = "Add";
            // 
            // LblEmpCode
            // 
            this.LblEmpCode.AutoSize = true;
            this.LblEmpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmpCode.ForeColor = System.Drawing.SystemColors.ControlText;
            this.LblEmpCode.Location = new System.Drawing.Point(18, 26);
            this.LblEmpCode.Name = "LblEmpCode";
            this.LblEmpCode.Size = new System.Drawing.Size(81, 15);
            this.LblEmpCode.TabIndex = 4;
            this.LblEmpCode.Text = "Family Code :";
            // 
            // BtnSubmit
            // 
            this.BtnSubmit.BackColor = System.Drawing.Color.White;
            this.BtnSubmit.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnSubmit.BackgroundImage")));
            this.BtnSubmit.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnSubmit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnSubmit.ForeColor = System.Drawing.Color.White;
            this.BtnSubmit.Location = new System.Drawing.Point(218, 65);
            this.BtnSubmit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnSubmit.Name = "BtnSubmit";
            this.BtnSubmit.Size = new System.Drawing.Size(100, 34);
            this.BtnSubmit.TabIndex = 2;
            this.BtnSubmit.Text = "&Submit";
            this.BtnSubmit.UseVisualStyleBackColor = false;
            this.BtnSubmit.Click += new System.EventHandler(this.BtnSubmit_Click);
            // 
            // LblMandatory
            // 
            this.LblMandatory.AutoSize = true;
            this.LblMandatory.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblMandatory.ForeColor = System.Drawing.Color.Blue;
            this.LblMandatory.Location = new System.Drawing.Point(511, 84);
            this.LblMandatory.Name = "LblMandatory";
            this.LblMandatory.Size = new System.Drawing.Size(109, 15);
            this.LblMandatory.TabIndex = 8;
            this.LblMandatory.Text = "* Mandatory Fields";
            // 
            // TxtFamilyCode
            // 
            this.TxtFamilyCode.BackColor = System.Drawing.Color.LightGray;
            this.TxtFamilyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFamilyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFamilyCode.Location = new System.Drawing.Point(105, 24);
            this.TxtFamilyCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFamilyCode.MaxLength = 50;
            this.TxtFamilyCode.Name = "TxtFamilyCode";
            this.TxtFamilyCode.ReadOnly = true;
            this.TxtFamilyCode.Size = new System.Drawing.Size(106, 21);
            this.TxtFamilyCode.TabIndex = 0;
            this.TxtFamilyCode.Tag = "S Family Code";
            // 
            // TxtFamilyName
            // 
            this.TxtFamilyName.BackColor = System.Drawing.SystemColors.Window;
            this.TxtFamilyName.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtFamilyName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtFamilyName.Location = new System.Drawing.Point(386, 26);
            this.TxtFamilyName.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtFamilyName.MaxLength = 100;
            this.TxtFamilyName.Name = "TxtFamilyName";
            this.TxtFamilyName.Size = new System.Drawing.Size(186, 21);
            this.TxtFamilyName.TabIndex = 1;
            this.TxtFamilyName.Tag = "S Family Name";
            // 
            // LblEmpName
            // 
            this.LblEmpName.AutoSize = true;
            this.LblEmpName.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblEmpName.Location = new System.Drawing.Point(298, 27);
            this.LblEmpName.Name = "LblEmpName";
            this.LblEmpName.Size = new System.Drawing.Size(86, 15);
            this.LblEmpName.TabIndex = 6;
            this.LblEmpName.Text = "Family Name :";
            // 
            // LblS1
            // 
            this.LblS1.AutoSize = true;
            this.LblS1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS1.ForeColor = System.Drawing.Color.Blue;
            this.LblS1.Location = new System.Drawing.Point(217, 28);
            this.LblS1.Name = "LblS1";
            this.LblS1.Size = new System.Drawing.Size(12, 15);
            this.LblS1.TabIndex = 5;
            this.LblS1.Text = "*";
            // 
            // LblS2
            // 
            this.LblS2.AutoSize = true;
            this.LblS2.Font = new System.Drawing.Font("Calibri", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblS2.ForeColor = System.Drawing.Color.Blue;
            this.LblS2.Location = new System.Drawing.Point(579, 29);
            this.LblS2.Name = "LblS2";
            this.LblS2.Size = new System.Drawing.Size(15, 18);
            this.LblS2.TabIndex = 7;
            this.LblS2.Text = "*";
            // 
            // BtnCancel
            // 
            this.BtnCancel.BackColor = System.Drawing.Color.White;
            this.BtnCancel.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnCancel.BackgroundImage")));
            this.BtnCancel.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnCancel.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnCancel.ForeColor = System.Drawing.Color.White;
            this.BtnCancel.Location = new System.Drawing.Point(318, 65);
            this.BtnCancel.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnCancel.Name = "BtnCancel";
            this.BtnCancel.Size = new System.Drawing.Size(100, 34);
            this.BtnCancel.TabIndex = 3;
            this.BtnCancel.Text = "&Cancel";
            this.BtnCancel.UseVisualStyleBackColor = false;
            this.BtnCancel.Click += new System.EventHandler(this.BtnCancel_Click);
            // 
            // GrpEdit
            // 
            this.GrpEdit.Controls.Add(this.LblSEmpCode);
            this.GrpEdit.Controls.Add(this.LblHelp);
            this.GrpEdit.Controls.Add(this.GrdEmpType);
            this.GrpEdit.Controls.Add(this.TxtSFamilyCode);
            this.GrpEdit.Controls.Add(this.BtnShowAll);
            this.GrpEdit.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.GrpEdit.Location = new System.Drawing.Point(2, 116);
            this.GrpEdit.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Name = "GrpEdit";
            this.GrpEdit.Padding = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrpEdit.Size = new System.Drawing.Size(633, 269);
            this.GrpEdit.TabIndex = 11;
            this.GrpEdit.TabStop = false;
            this.GrpEdit.Text = "Edit";
            // 
            // LblSEmpCode
            // 
            this.LblSEmpCode.AutoSize = true;
            this.LblSEmpCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblSEmpCode.Location = new System.Drawing.Point(64, 23);
            this.LblSEmpCode.Name = "LblSEmpCode";
            this.LblSEmpCode.Size = new System.Drawing.Size(81, 15);
            this.LblSEmpCode.TabIndex = 3;
            this.LblSEmpCode.Text = "Family Code :";
            // 
            // LblHelp
            // 
            this.LblHelp.AutoSize = true;
            this.LblHelp.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.LblHelp.ForeColor = System.Drawing.Color.Blue;
            this.LblHelp.Location = new System.Drawing.Point(306, 25);
            this.LblHelp.Name = "LblHelp";
            this.LblHelp.Size = new System.Drawing.Size(105, 15);
            this.LblHelp.TabIndex = 4;
            this.LblHelp.Text = "Press F1 For Help";
            this.LblHelp.Visible = false;
            // 
            // GrdEmpType
            // 
            this.GrdEmpType.BackgroundColor = System.Drawing.Color.White;
            dataGridViewCellStyle1.Alignment = System.Windows.Forms.DataGridViewContentAlignment.MiddleCenter;
            dataGridViewCellStyle1.BackColor = System.Drawing.SystemColors.Control;
            dataGridViewCellStyle1.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            dataGridViewCellStyle1.ForeColor = System.Drawing.SystemColors.WindowText;
            dataGridViewCellStyle1.SelectionBackColor = System.Drawing.SystemColors.Highlight;
            dataGridViewCellStyle1.SelectionForeColor = System.Drawing.SystemColors.HighlightText;
            dataGridViewCellStyle1.WrapMode = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEmpType.ColumnHeadersDefaultCellStyle = dataGridViewCellStyle1;
            this.GrdEmpType.ColumnHeadersHeight = 40;
            this.GrdEmpType.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            this.GrdEmpType.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.DepartmentCode,
            this.DepartmentName,
            this.GrdEdit,
            this.GrdDelete});
            this.GrdEmpType.GridColor = System.Drawing.Color.Black;
            this.GrdEmpType.Location = new System.Drawing.Point(7, 53);
            this.GrdEmpType.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.GrdEmpType.Name = "GrdEmpType";
            this.GrdEmpType.RowHeadersWidth = 70;
            this.GrdEmpType.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.GrdEmpType.SelectionMode = System.Windows.Forms.DataGridViewSelectionMode.FullRowSelect;
            this.GrdEmpType.Size = new System.Drawing.Size(613, 209);
            this.GrdEmpType.TabIndex = 1;
            this.GrdEmpType.CellContentClick += new System.Windows.Forms.DataGridViewCellEventHandler(this.GrdEmpType_CellContentClick);
            this.GrdEmpType.RowsAdded += new System.Windows.Forms.DataGridViewRowsAddedEventHandler(this.GrdEmpType_RowsAdded);
            this.GrdEmpType.RowsRemoved += new System.Windows.Forms.DataGridViewRowsRemovedEventHandler(this.GrdEmpType_RowsRemoved);
            // 
            // DepartmentCode
            // 
            this.DepartmentCode.FillWeight = 118.3432F;
            this.DepartmentCode.HeaderText = "Family Code";
            this.DepartmentCode.Name = "DepartmentCode";
            this.DepartmentCode.ReadOnly = true;
            this.DepartmentCode.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentCode.Width = 150;
            // 
            // DepartmentName
            // 
            this.DepartmentName.FillWeight = 179.9384F;
            this.DepartmentName.HeaderText = "Family Name";
            this.DepartmentName.Name = "DepartmentName";
            this.DepartmentName.ReadOnly = true;
            this.DepartmentName.SortMode = System.Windows.Forms.DataGridViewColumnSortMode.NotSortable;
            this.DepartmentName.Width = 200;
            // 
            // GrdEdit
            // 
            this.GrdEdit.FillWeight = 44.44698F;
            this.GrdEdit.HeaderText = "Edit";
            this.GrdEdit.Image = ((System.Drawing.Image)(resources.GetObject("GrdEdit.Image")));
            this.GrdEdit.Name = "GrdEdit";
            this.GrdEdit.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdEdit.ToolTipText = "Edit";
            this.GrdEdit.Width = 80;
            // 
            // GrdDelete
            // 
            this.GrdDelete.FillWeight = 57.27144F;
            this.GrdDelete.HeaderText = "Delete";
            this.GrdDelete.Image = ((System.Drawing.Image)(resources.GetObject("GrdDelete.Image")));
            this.GrdDelete.Name = "GrdDelete";
            this.GrdDelete.Resizable = System.Windows.Forms.DataGridViewTriState.True;
            this.GrdDelete.ToolTipText = "Delete";
            this.GrdDelete.Width = 80;
            // 
            // TxtSFamilyCode
            // 
            this.TxtSFamilyCode.BackColor = System.Drawing.SystemColors.Window;
            this.TxtSFamilyCode.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.TxtSFamilyCode.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.TxtSFamilyCode.Location = new System.Drawing.Point(147, 21);
            this.TxtSFamilyCode.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.TxtSFamilyCode.MaxLength = 50;
            this.TxtSFamilyCode.Name = "TxtSFamilyCode";
            this.TxtSFamilyCode.Size = new System.Drawing.Size(154, 21);
            this.TxtSFamilyCode.TabIndex = 0;
            this.TxtSFamilyCode.Tag = "";
            this.TxtSFamilyCode.TextChanged += new System.EventHandler(this.TxtSFamilyCode_TextChanged);
            this.TxtSFamilyCode.DoubleClick += new System.EventHandler(this.TxtSFamilyCode_DoubleClick);
            this.TxtSFamilyCode.Enter += new System.EventHandler(this.TxtSFamilyCode_Enter);
            this.TxtSFamilyCode.KeyDown += new System.Windows.Forms.KeyEventHandler(this.TxtSFamilyCode_KeyDown);
            this.TxtSFamilyCode.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.TxtSFamilyCode_KeyPress);
            this.TxtSFamilyCode.Leave += new System.EventHandler(this.TxtSFamilyCode_Leave);
            // 
            // BtnShowAll
            // 
            this.BtnShowAll.BackColor = System.Drawing.Color.White;
            this.BtnShowAll.BackgroundImage = ((System.Drawing.Image)(resources.GetObject("BtnShowAll.BackgroundImage")));
            this.BtnShowAll.BackgroundImageLayout = System.Windows.Forms.ImageLayout.Stretch;
            this.BtnShowAll.Font = new System.Drawing.Font("Microsoft Sans Serif", 9F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnShowAll.ForeColor = System.Drawing.Color.White;
            this.BtnShowAll.Location = new System.Drawing.Point(508, 13);
            this.BtnShowAll.Margin = new System.Windows.Forms.Padding(3, 2, 3, 2);
            this.BtnShowAll.Name = "BtnShowAll";
            this.BtnShowAll.Size = new System.Drawing.Size(100, 34);
            this.BtnShowAll.TabIndex = 2;
            this.BtnShowAll.Text = "Show &All";
            this.BtnShowAll.UseVisualStyleBackColor = false;
            this.BtnShowAll.Click += new System.EventHandler(this.BtnShowAll_Click);
            // 
            // FrmToolFamilyMaster
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(641, 387);
            this.Controls.Add(this.GrpEdit);
            this.Controls.Add(this.GrpAdd);
            this.Icon = ((System.Drawing.Icon)(resources.GetObject("$this.Icon")));
            this.KeyPreview = true;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.Name = "FrmToolFamilyMaster";
            this.Tag = "Tool Family";
            this.Text = "Tool Family ";
            this.Activated += new System.EventHandler(this.FrmToolFamilyMaster_Activated);
            this.FormClosing += new System.Windows.Forms.FormClosingEventHandler(this.FrmToolFamilyMaster_FormClosing);
            this.Load += new System.EventHandler(this.FrmToolFamilyMaster_Load);
            this.KeyPress += new System.Windows.Forms.KeyPressEventHandler(this.FrmToolFamilyMaster_KeyPress);
            this.GrpAdd.ResumeLayout(false);
            this.GrpAdd.PerformLayout();
            this.GrpEdit.ResumeLayout(false);
            this.GrpEdit.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.GrdEmpType)).EndInit();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox GrpAdd;
        private System.Windows.Forms.Label LblEmpCode;
        private System.Windows.Forms.Button BtnSubmit;
        private System.Windows.Forms.Label LblMandatory;
        private System.Windows.Forms.TextBox TxtFamilyCode;
        private System.Windows.Forms.TextBox TxtFamilyName;
        private System.Windows.Forms.Label LblEmpName;
        private System.Windows.Forms.Label LblS1;
        private System.Windows.Forms.Label LblS2;
        private System.Windows.Forms.Button BtnCancel;
        private System.Windows.Forms.GroupBox GrpEdit;
        private System.Windows.Forms.Label LblSEmpCode;
        private System.Windows.Forms.Label LblHelp;
        private SWOT_MFG.DataGridViewEx GrdEmpType;
        private System.Windows.Forms.TextBox TxtSFamilyCode;
        private System.Windows.Forms.Button BtnShowAll;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentCode;
        private System.Windows.Forms.DataGridViewTextBoxColumn DepartmentName;
        private System.Windows.Forms.DataGridViewImageColumn GrdEdit;
        private System.Windows.Forms.DataGridViewImageColumn GrdDelete;
    }
}